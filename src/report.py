# -*- coding: utf-8 -*-
"""CLI 엔트리포인트 — 파싱 → 채점 → 검증 → 차트 → 서술 → HTML/PDF.

각 단계는 파일로 기록을 남긴다. 되짚을 수 있어야 하고, 중간에서 멈출 수 있어야
한다. 특히 서술(과금) 앞에는 검증 관문이 있다 — 데이터가 못 쓸 상태면 API를
부르지 않고 멈춘다.

  파싱   data/<업체>.json
  검증   data/_check/<업체>.md      ← 치명적 문제가 있으면 여기서 중단
  서술   narrative/<업체>.json
  렌더   out/<업체>.pdf · out/<업체>.html

사용:
  # 한 업체
  python -m src.report --name 업체49
  python -m src.report --name 업체49 --parse-only     # 파싱·채점·검증만(무료)
  python -m src.report --name 업체49 --api            # 서술을 API로 생성
  python -m src.report --name 업체49 --api --regen    # 기존 서술 무시하고 재생성

  # 들어온 것만 자동 처리 (조사 데이터가 순차적으로 도착하는 상황)
  python -m src.report --all --api                       # 신규·변경분만
  python -m src.report --all --api -j 4                  # 동시 4개
  python -m src.report --all --api --force               # 전부 다시
  python -m src.report --list                            # 처리 상태만 확인

--all 은 data/.runs.json 의 입력 지문과 대조해 이미 처리한 업체를 건너뛴다.
연구원이 문서를 수정해 다시 주면 지문이 바뀌므로 자동으로 다시 돈다.

한 업체가 실패해도 배치는 멈추지 않는다. 실패한 업체는 원장에 남지 않으므로
같은 명령을 다시 실행하면 그것들만 다시 돈다 — 성공한 것을 다시 사지 않는다.
"""
import argparse
import os
import sys
import threading
import time
import traceback

from .normalize import build_dataset, save_dataset, find_doc
from .score import compute
from .charts import build_all
from .narrative import get_narrative, generate, validate, regen_field
from .render import build_context, render
from .parse_roster import load_roster, find as roster_find, to_prompt_block as roster_block
from .parse_images import collect as collect_images
from .parse_market import find_report, parse as parse_market, to_prompt_block as market_block
from . import state
from . import verify
from . import relines
from . import api

# 차트와 렌더는 한 번에 하나씩만 돈다.
#
# matplotlib의 pyplot은 전역 상태(현재 figure)를 쓰므로 여러 스레드가 동시에
# plt.subplots()를 부르면 남의 그림에 그리게 된다. Chrome도 마찬가지로 한꺼번에
# 여러 개를 띄우면 임시 프로파일이 엉킨다.
#
# 병렬로 얻고 싶은 것은 그 둘이 아니라 API 대기 시간이다. 차트+렌더는 업체당
# 5초여서, 이 자물쇠 때문에 잃는 시간은 10개 기준 1분이 안 된다.
RENDER_LOCK = threading.Lock()

# 대기 중임을 알리는 주기(초). 서술 생성 한 건이 수 분이므로 이보다 짧으면
# 화면이 심박으로만 차고, 길면 멈춘 것처럼 보인다.
HEARTBEAT_SEC = 30


class _Tee(list):
    """로그를 모아 두면서 화면에도 바로 찍는다.

    순차 실행에서는 진행이 실시간으로 보여야 하고, 배치가 끝난 뒤
    out/_batch.log 에도 남아야 한다. 두 가지를 한 객체로 처리한다."""

    def append(self, msg):
        list.append(self, msg)
        print(msg, flush=True)


def _dur(sec):
    """82.4 → '1분 22초'. 진행 상황은 초 단위 소수점이 필요 없다."""
    sec = int(sec)
    return f"{sec // 60}분 {sec % 60}초" if sec >= 60 else f"{sec}초"


def _write_check(name, issues, data_dir):
    """검증 결과를 파일로 남긴다 — 단계마다 기록이 남아야 되짚을 수 있다."""
    d = os.path.join(data_dir, "_check")
    os.makedirs(d, exist_ok=True)
    path = os.path.join(d, f"{name}.md")
    with open(path, "w", encoding="utf-8") as f:
        f.write(verify.to_text(name, issues))
    return path


def _page_count(pdf_path):
    """만들어진 PDF의 쪽수. 못 읽으면 None."""
    try:
        from pypdf import PdfReader
        return len(PdfReader(pdf_path).pages)
    except Exception:
        return None


def run(docs_dir, name, out_dir="out", data_dir="data", narrative_dir="narrative",
        parse_only=False, use_api=False, regen=False, model=None, effort="high",
        roster=None, quiet=False, regen_field_key=None, sink=None,
        ignore_checks=False, docx=False):
    def log(msg):
        # 병렬로 돌 때는 화면에 바로 찍지 않고 sink에 모은다. 여러 업체의 진행
        # 로그가 한 줄씩 뒤섞이면 어느 업체의 ⚠ 인지 알 수 없게 된다.
        if sink is not None:
            sink.append(msg)
        elif not quiet:
            print(msg)

    log(f"[1/6] 문서 파싱: {name}")
    data = build_dataset(docs_dir, name)
    if data["survey"] is None:
        log("  ✗ 설문지를 찾지 못했습니다. --docs 경로와 파일명(업체명 포함)을 확인하세요.")
        return 1, None
    # 줄바꿈이 유실된 여정 칸을 되살린다. 되살리는 일은 AI만 할 수 있지만
    # (파일 안에 경계의 단서가 없다) 글자는 못 건드린다 — 넣은 줄바꿈을 도로
    # 빼서 원문과 대조한다. 자세한 것은 src/relines.py 머리말.
    n_fixed = relines.restore_journeys(data["journeys"], name=name,
                                       use_api=use_api, model=model, log=log)
    if n_fixed:
        log(f"  · 여정 {n_fixed}칸의 줄바꿈을 되살렸습니다")

    data_path = save_dataset(data, data_dir)
    ans = data["survey"]["part3_answers"]
    log(f"  · PART3 응답 {len(ans)}/102, 검수필요 {len(data['review'])}건 → {data_path}")
    for r in data["review"]:
        log(f"    ⚠ {r['where']}: {r['reason']}")
    for note in data.get("source_notes") or []:
        log(f"  · {note}")

    log("[2/6] 채점")
    score = compute(ans)
    a = score["areas"]
    log(f"  · Ⅰ {a['I']['avg']} / Ⅱ {a['II']['avg']} / Ⅲ {a['III']['avg']} "
        f"· 전체 {score['overall']['avg']} · Lv.{score['maturity']['level']} "
        f"{score['maturity']['name']}")

    # 상권 리포트는 서술(프롬프트)과 차트 양쪽에 쓰이므로 차트보다 먼저 읽는다.
    rec = roster_find(roster or {}, name)
    rblock = roster_block(rec)
    mpath = find_report(docs_dir, name)

    # ── 검증 ── 돈을 쓰기 전에 멈추는 관문.
    # 파싱이 성공했다는 것과 데이터가 쓸 만하다는 것은 다르다. 표는 읽혔는데
    # 102문항 중 30개만 판독됐거나 모든 답이 같은 값인 경우, 그대로 서술을
    # 사면 돈만 나가고 보고서는 못 쓴다. 50개 배치에서는 한 부씩 눈으로 볼 수
    # 없으므로 이상한 데이터가 API에 닿기 전에 걸러져야 한다.
    issues = verify.check(data, mpath)
    fatals = verify.fatal(issues)
    warns_v = [i for i in issues if i["level"] == verify.WARN]
    check_path = _write_check(name, issues, data_dir)
    log(f"[3/6] 검증 — 치명 {len(fatals)}건 · 경고 {len(warns_v)}건 → {check_path}")
    for i in issues[:12]:
        mark = "✗" if i["level"] == verify.FATAL else "⚠"
        log(f"    {mark} {i['where']}: {i['what']}")
    if len(issues) > 12:
        log(f"    … 그 밖 {len(issues) - 12}건은 {check_path} 참고")

    if fatals and not ignore_checks:
        log("  ✗ 치명적 문제가 있어 여기서 멈춥니다. 원본 문서를 확인하세요.")
        log("    (검증을 무시하고 진행하려면 --ignore-checks)")
        return 2, {"checks": issues, "check_path": check_path}

    if parse_only:
        log("  (--parse-only) 파싱·채점·검증까지만 수행했습니다.")
        return 0, {"checks": issues, "check_path": check_path, "parse_only": True}

    mblock, mfigs = "", {}
    if mpath:
        parsed = parse_market(mpath)
        if parsed:
            mblock = market_block(parsed)
            mfigs = parsed.get("figures") or {}
            log(f"  · 상권 리포트 반영: {mpath.split('/')[-1]} "
                f"({parsed['meta'].get('area','')} {parsed['meta'].get('industry','')})")

    log("[4/6] 차트 생성")
    with RENDER_LOCK:
        charts = build_all(score, data.get("journeys", []), mfigs)
    made = [k for k in ("age", "time") if charts["market"].get(k)]
    if mpath:
        log(f"  · 상권 대조 차트 {len(made)}종" + (f" ({', '.join(made)})" if made
            else " — 수치 추출 실패, 문장만 싣습니다"))

    log("[5/6] 서술 확보")
    usage = None
    # 문서에 붙어 온 화면 캡처(플레이스 페이지·메뉴판·리뷰 요약)를 함께 보낸다.
    # 설문에도 상권 리포트에도 없는 근거라, 있으면 서술의 구체성이 달라진다.
    imgs = collect_images(
        [find_doc(docs_dir, name, kw) for kw in ("설문지", "고객여정", "인터뷰")]
    ) if use_api else []
    if imgs:
        log(f"  · 문서 내 이미지 {len(imgs)}장 동봉")
    if rec and not mblock:
        from .parse_roster import _tenure
        log(f"  · 사업 환경 반영: {rec.get('sector')} · "
            f"업력 {_tenure(rec.get('months'), rec.get('founded')) or '미상'}"
            f" · {rec.get('region')}")

    narr, warns = get_narrative(name, data, score, narrative_dir)
    if use_api and regen_field_key:
        # 한 칸만 다시 받는다 — 검수 끝난 다른 지면을 건드리지 않는다.
        log(f"  · '{regen_field_key}' 만 재생성 중 …")
        narr, usage = regen_field(name, data, score, regen_field_key,
                                  rblock, mblock, narrative_dir, model, effort,
                                  images=imgs)
        log(f"    ✓ 완료 — in {usage.get('input_tokens')} / "
            f"out {usage.get('output_tokens')} 토큰")
        warns = []
    # 여정지도를 내지 않은 업체는 `journey_insights`가 비어 있는 것이 정상이다.
    # 그것을 누락으로 세면 --api 를 줄 때마다 서술을 다시 사게 된다.
    has_j = bool(data.get("journeys"))
    need = (not regen_field_key) and (
        regen or bool(validate(narr, has_journeys=has_j))
        or not narr.get("executive_summary"))
    if use_api and need:
        log(f"  · API 생성 중 (model={model or api.DEFAULT_MODEL}, effort={effort}) "
            "… 수 분 걸립니다")
        t0 = time.time()
        narr, usage = generate(name, data, score, rblock, mblock,
                               narrative_dir, model, effort, images=imgs)
        log(f"    ✓ 서술 생성 완료 — {_dur(time.time() - t0)} · "
            f"in {usage.get('input_tokens')} / "
            f"out {usage.get('output_tokens')} 토큰")
        warns = [f"서술 누락 키: {k}" for k in validate(narr, has_journeys=has_j)]
    elif use_api:
        log("  · 기존 서술 재사용 (재생성하려면 --regen)")
    for w in warns:
        log(f"    ⚠ {w}")

    log("[6/6] 렌더링")
    ctx = build_context(data, score, charts, narr)
    for w in ctx.get("font_warnings") or []:
        log(f"    ⚠ {w}")
    with RENDER_LOCK:
        html_path, pdf_path, engine = render(ctx, out_dir)
    log(f"  · HTML → {html_path}")
    pages = None
    if pdf_path:
        pages = _page_count(pdf_path)
        log(f"  · PDF  → {pdf_path}  ({pages}쪽, 엔진: {engine})")
    else:
        log("  · PDF 미생성 — Chrome/weasyprint 부재. HTML을 브라우저에서 인쇄하세요.")

    # Word 는 요청한 업체만 뽑는다. PDF 가 정본이고 이쪽은 조사자가 문구를
    # 고치기 위한 부본이다 — 같은 ctx 를 쓰므로 내용은 한 글자도 다르지 않다.
    docx_path = None
    if docx:
        from .render_docx import render as render_word
        with RENDER_LOCK:
            docx_path = render_word(ctx, out_dir)
        log(f"  · DOCX → {docx_path}  (꼬리말 쪽번호는 Word, 목차는 PDF 기준)")
    log("완료.")
    return 0, {"pdf": pdf_path, "docx": docx_path, "usage": usage, "pages": pages,
               "review": len(warns_v), "checks": issues, "check_path": check_path,
               "context": "market" if mblock else ("business" if rec else "none")}


def run_all(args, roster):
    """docs/ 를 훑어 신규·변경된 업체만 처리한다."""
    ledger = state.load(args.data)
    names = state.discover(args.docs, roster)
    if not names:
        print("처리할 업체를 찾지 못했습니다. docs/ 안에 설문지 docx가 있는지 확인하세요.")
        return 1

    todo, skip = [], []
    for n in names:
        fp = state.fingerprint(args.docs, n)
        (todo if (args.force or state.is_stale(ledger, n, fp)) else skip).append((n, fp))

    print(f"발견 {len(names)}개 · 처리 {len(todo)}개 · 건너뜀 {len(skip)}개")
    if skip and not args.force:
        print("  건너뜀: " + ", ".join(n for n, _ in skip))
    if not todo:
        print("새로 들어온 데이터가 없습니다.")
        return 0

    jobs = max(1, min(args.jobs, len(todo)))
    if jobs > 1:
        print(f"동시 {jobs}개로 처리합니다 — 대부분의 시간은 API 응답 대기입니다.")
    log_path = os.path.join(args.out, "_batch.log")

    # 진행 상황 — 병렬로 돌면 업체 하나가 끝날 때까지 몇 분씩 아무것도 찍히지
    # 않는다. 멈춘 것인지 도는 것인지 알 수 없으므로, 시작·완료를 알리고
    # 그 사이에는 심박을 찍는다.
    say = threading.Lock()
    inflight, started = {}, time.time()
    total, done = len(todo), [0]

    def out(msg):
        with say:
            print(msg, flush=True)

    def work(item):
        """업체 하나. 예외를 삼켜 배치가 멈추지 않게 한다."""
        n, fp = item
        t0 = time.time()
        with say:
            inflight[n] = t0
        if jobs > 1:
            out(f"▶ {n} 시작")
        # 병렬이면 모았다가 한 덩어리로, 순차면 실시간으로 찍는다.
        sink = [] if jobs > 1 else _Tee()
        sink.append(f"───── {n} " + "─" * 40)
        try:
            code, info = run(args.docs, n, args.out, args.data, args.narrative,
                             args.parse_only, args.api, args.regen,
                             args.model, args.effort, roster, sink=sink,
                             ignore_checks=args.ignore_checks, docx=args.docx)
            err = None
        except Exception as e:
            sink.append(traceback.format_exc())
            code, info, err = 1, None, f"{type(e).__name__}: {e}"
        el = time.time() - t0
        if info:
            info["elapsed"] = el
        with say:
            inflight.pop(n, None)
            done[0] += 1
            if jobs > 1:              # 그 업체의 로그를 통째로 — 뒤섞이지 않게
                print("\n".join(sink), flush=True)
            mark = "✔" if code == 0 else "✗"
            print(f"{mark} {n} — {_dur(el)}  [{done[0]}/{total}]\n", flush=True)
        return n, fp, code, info, err, sink

    def heartbeat(stop):
        """대기 중임을 주기적으로 알린다. 무엇을 몇 분째 기다리는지 밝힌다."""
        while not stop.wait(HEARTBEAT_SEC):
            with say:
                cur = sorted(inflight.items(), key=lambda kv: kv[1])
                if not cur:
                    continue
                who = " · ".join(f"{n} {_dur(time.time() - t)}" for n, t in cur)
                print(f"  … {done[0]}/{total} 완료 · 대기 중 {who} "
                      f"(총 {_dur(time.time() - started)})", flush=True)

    results = []
    stop = threading.Event()
    ticker = threading.Thread(target=heartbeat, args=(stop,), daemon=True)
    ticker.start()
    aborted = False
    try:
        if jobs > 1:
            from concurrent.futures import ThreadPoolExecutor, as_completed
            # 모든 업체를 미리 큐에 넣는다. 그래서 Ctrl+C 때 반드시
            # cancel_futures=True 로 큐를 비워야 한다 — 그러지 않으면 아직
            # 시작도 안 한 업체들이 계속 API를 부른다. 50개 배치에서 멈춘 줄
            # 알았는데 50개가 다 나가는 사고가 된다.
            ex = ThreadPoolExecutor(max_workers=jobs)
            futs = [ex.submit(work, it) for it in todo]
            try:
                # as_completed — 먼저 끝난 업체를 먼저 보여준다. ex.map은 순서를
                # 지키느라 2번이 끝나도 1번이 끝날 때까지 붙들고 있는다.
                for f in as_completed(futs):
                    results.append(f.result())
            except KeyboardInterrupt:
                aborted = True
                print("\n■ 중단 요청 — 아직 시작하지 않은 업체는 취소합니다.\n"
                      "  이미 API를 부른 업체는 응답을 받아 끝까지 갑니다"
                      " (그 돈은 이미 나갔으므로 결과라도 남긴다).", flush=True)
                ex.shutdown(wait=True, cancel_futures=True)
                results = [f.result() for f in futs
                           if f.done() and not f.cancelled()]
            else:
                ex.shutdown(wait=True)
        else:
            for i, item in enumerate(todo, 1):
                try:
                    print(f"\n[{i}/{total}]", flush=True)
                    results.append(work(item))
                except KeyboardInterrupt:
                    aborted = True
                    print("\n■ 중단 요청 — 여기서 멈춥니다.", flush=True)
                    break
    finally:
        stop.set()
    print(f"\n총 소요 {_dur(time.time() - started)}"
          + (f" · 중단됨 ({len(results)}/{total} 처리)" if aborted else ""))

    # 원장 기록은 한 스레드(여기)에서만 한다 — 동시에 쓰면 파일이 깨진다.
    # 성공한 업체만 남기므로, 실패분은 다음 --all 실행에서 자동으로 다시 돈다.
    ok, failed, blocked, checked = [], [], [], []
    for n, fp, code, info, err, _sink in results:
        if code == 2 and info:
            # 검증에서 멈춘 것은 '오류'가 아니다. 원본 문서를 고쳐야 한다.
            blocked.append((n, info))
            continue
        if code == 0 and info and info.get("parse_only"):
            # --parse-only 는 산출물을 만들지 않으므로 원장에 남기지 않는다.
            checked.append((n, info))
            continue
        if code == 0 and info:
            u = info.get("usage") or {}
            state.record(ledger, n, fp, pdf=info.get("pdf"),
                         context=info.get("context"),
                         pages=info.get("pages"), review=info.get("review"),
                         in_tokens=u.get("input_tokens"),
                         out_tokens=u.get("output_tokens"))
            ok.append((n, info))
        else:
            failed.append((n, err or "run()이 실패 코드를 반환했습니다"))
    state.save(ledger, args.data)

    with open(log_path, "w", encoding="utf-8") as f:
        for r in results:
            f.write("\n".join(r[5]) + "\n\n")

    _summary(ok, failed, blocked, checked, args, log_path)
    if aborted:
        rest = total - len(results)
        print(f"\n■ 중단됨 — 남은 {rest}개는 처리하지 않았습니다. 같은 명령을 "
              "다시 실행하면 이어서 돕니다.")
        print("  이미 받아 둔 서술은 narrative/ 에 있으므로 다시 과금되지 "
              "않습니다(--regen 을 붙이지 않는 한).")
    return 0 if not (failed or blocked or aborted) else 1


def _pad(s, width):
    """한글은 터미널에서 두 칸을 차지한다 — 글자 수로 맞추면 표가 어긋난다."""
    import unicodedata
    w = sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))
    return str(s) + " " * max(1, width - w)


def _summary(ok, failed, blocked, checked, args, log_path):
    """끝맺음 표 — 어디를 들여다봐야 하는지만 알려준다.

    50개를 돌리면 로그가 수천 줄이 된다. 성공했다는 사실보다 '검수 필요'와
    '쪽수가 튀는 업체'가 어느 것인지가 중요하다. 그 둘을 표 하나로 모은다."""
    print("\n" + "═" * 62)
    if checked:
        print(f"검증 완료: {len(checked)}개 — 산출물은 만들지 않았습니다 (--parse-only)")
        clean = [n for n, i in checked if not i.get("checks")]
        for n, i in checked:
            w = len(i.get("checks") or [])
            if w:
                print("  ⚠ " + _pad(n, 16) + f"경고 {w}건  {i.get('check_path','')}")
        if clean:
            print("  ✔ 문제 없음: " + ", ".join(clean))
    print(f"완료: 성공 {len(ok)} / 검증중단 {len(blocked)} / 실패 {len(failed)}")

    if blocked:
        print(f"\n검증에서 멈춘 {len(blocked)}건 — 데이터가 이 상태면 보고서를 만들 수 없습니다.")
        print("원본 문서를 고친 뒤 다시 실행하세요. API는 호출되지 않았습니다(과금 없음).")
        print("─" * 62)
        for n, i in blocked:
            for f in [x for x in i.get("checks", []) if x["level"] == "치명"][:3]:
                print("  ✗ " + _pad(n, 16) + f"{f['where']}: {f['what']}")
            print(f"    {i.get('check_path','')}")

    if ok:
        print("\n" + _pad("업체", 18) + "  쪽  검수  " + _pad("환경", 10)
              + _pad("소요", 10) + "토큰(in/out)")
        print("─" * 62)
        pages = [i.get("pages") for _n, i in ok if i.get("pages")]
        mid = sorted(pages)[len(pages) // 2] if pages else None
        starred = False
        # 검수 필요 건수가 많은 업체를 위로 — 먼저 봐야 할 것이 먼저 보이게 한다
        for n, i in sorted(ok, key=lambda x: -(x[1].get("review") or 0)):
            u = i.get("usage") or {}
            p = i.get("pages")
            # 다른 업체와 쪽수가 3쪽 이상 벌어지면 지면이 틀어졌을 수 있다
            odd = mid and p and abs(p - mid) >= 3
            starred = starred or odd
            rv = i.get("review") or 0
            print(_pad(n, 18) + f"{p or '-':>3}{'*' if odd else ' '} "
                  + _pad(f"⚠{rv}" if rv else "-", 6) + _pad(i.get("context", "-"), 10)
                  + _pad(_dur(i["elapsed"]) if i.get("elapsed") else "-", 10)
                  + f"{u.get('input_tokens','-')}/{u.get('output_tokens','-')}")
        if starred:
            print(f"  * = 중앙값 {mid}쪽에서 3쪽 이상 벌어짐 — 지면을 확인하세요")

    if failed:
        print(f"\n실패 {len(failed)}건 — 원장에 기록하지 않았으므로 "
              f"같은 명령을 다시 실행하면 이것들만 다시 돕니다.")
        print("─" * 62)
        for n, err in failed:
            print("  ✗ " + _pad(n, 16) + " ".join(str(err).split())[:90])
        one = "python3 -m src.report --name <업체>" + (" --api --regen" if args.api else "")
        print(f"\n  자세한 경위는 {log_path} 에 traceback으로 있습니다.")
        print(f"  하나만 다시: {one}")

    print(f"\n전체 로그: {log_path}   원장: {args.data}/{state.LEDGER}")


def cmd_list(args, roster):
    ledger = state.load(args.data)
    names = state.discover(args.docs, roster)
    print(f"{'업체':16} {'상태':10} {'환경':10} 산출물")
    print("─" * 72)
    for n in names:
        fp = state.fingerprint(args.docs, n)
        rec = ledger.get(n)
        if not rec:
            st = "미처리"
        elif rec.get("fingerprint") != fp:
            st = "변경됨"
        else:
            st = "완료"
        print(f"{n:16} {st:10} {(rec or {}).get('context','-'):10} "
              f"{(rec or {}).get('pdf','-')}")
    return 0


def main():
    ap = argparse.ArgumentParser(description="소상공인 브랜드 진단 보고서 생성")
    ap.add_argument("--docs", default="docs", help="원본 문서 폴더")
    ap.add_argument("--name", help="업체명 (파일명에 포함된 문자열)")
    ap.add_argument("--all", action="store_true", help="신규·변경된 업체 전부 처리")
    ap.add_argument("--list", action="store_true", help="처리 상태만 출력")
    ap.add_argument("--force", action="store_true", help="원장을 무시하고 전부 재처리")
    ap.add_argument("--jobs", "-j", type=int, default=1, metavar="N",
                    help="--all 에서 동시에 처리할 업체 수 (기본 1). "
                         "대부분의 시간이 API 응답 대기이므로 3~4를 권한다")
    ap.add_argument("--api", action="store_true", help="서술을 Claude API로 생성")
    ap.add_argument("--regen", action="store_true", help="기존 서술을 무시하고 재생성")
    ap.add_argument("--regen-field", default=None, metavar="KEY",
                    help="서술 중 한 칸만 재생성 (예: context_analysis). "
                         "나머지 지면은 그대로 둔다")
    ap.add_argument("--model", default=None,
                    help=f"기본 {api.DEFAULT_MODEL} (라우터 표기라 제공자가 붙는다)")
    ap.add_argument("--effort", default="high", help="추론 강도 (기본 high)")
    ap.add_argument("--out", default="out")
    ap.add_argument("--data", default="data")
    ap.add_argument("--narrative", default="narrative")
    ap.add_argument("--parse-only", action="store_true",
                    help="파싱·채점·검증까지만 수행 (무료, API 안 씀)")
    ap.add_argument("--docx", action="store_true",
                    help="PDF 와 함께 Word(.docx) 도 뽑는다 — 요청한 업체만")
    ap.add_argument("--ignore-checks", action="store_true",
                    help="검증에서 치명적 문제가 나와도 진행한다")
    args = ap.parse_args()

    roster = load_roster(args.docs)
    if args.list:
        return cmd_list(args, roster)
    if args.all:
        return run_all(args, roster)
    if not args.name:
        ap.error("--name 또는 --all 중 하나가 필요합니다.")
    code, _ = run(args.docs, args.name, args.out, args.data, args.narrative,
                  args.parse_only, args.api, args.regen, args.model,
                  args.effort, roster, regen_field_key=args.regen_field,
                  ignore_checks=args.ignore_checks, docx=args.docx)
    return code


if __name__ == "__main__":
    sys.exit(main())
