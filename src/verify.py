# -*- coding: utf-8 -*-
"""파싱 결과 검증 — 돈을 쓰기 전에 멈추는 관문.

파싱이 성공했다는 것과 데이터가 쓸 만하다는 것은 다르다. 기존 `review`
목록은 구조적 실패(문서 없음, 표를 못 찾음)만 잡는다. 표는 읽혔는데 내용이
비어 있거나, 102문항 중 30개만 판독됐거나, 모든 답이 같은 값인 경우는
`review: 0`으로 통과한다. 그 상태로 서술을 사면 돈만 나가고 보고서는 못 쓴다.

50개 배치에서 이것이 특히 중요하다. 한 부씩 눈으로 볼 수 없으므로, 이상한
데이터는 API에 닿기 전에 걸러져야 한다.

두 등급으로 나눈다
------------------
치명 — 이 데이터로는 보고서를 만들 수 없다. API 호출을 막고 그 업체를 멈춘다.
       (--ignore-checks 로 무시할 수 있다)
경고 — 진행하되 사람이 봐야 한다. 보고서는 나오지만 확인이 필요하다.

기준값은 세 업체(업체49·업체26·업체01)의 실제 분포를 재서 잡았다.
정상 데이터가 경고를 띄우면 아무도 경고를 안 읽게 되므로, 통과하는 쪽으로
여유를 두었다.
"""
from .constants import DIM_CODES, QUESTIONS_PER_DIM

FATAL, WARN = "치명", "경고"

# ── 기준값 ────────────────────────────────────────────────────────
MIN_ANSWERS = 92            # 102문항 중 이보다 적으면 차원 평균이 흔들린다
MIN_PER_DIM = 4             # 차원당 6문항 중 최소 4개는 있어야 평균이 의미 있다
SKEW_RATIO = 0.70           # 한 값에 이만큼 쏠리면 자기평가가 한쪽으로 기운 것
MIN_STAGES = 3              # 여정 단계가 이보다 적으면 곡선이라 할 수 없다
EMPTY_ANSWER_RATIO = 0.4    # 인터뷰 빈 답변 비율
SHORT_ANSWER = 15           # 이보다 짧은 답변은 사실상 무응답으로 본다

# 없으면 '사업 환경' 장이 부실해지는 PART1 항목
KEY_FIELDS = ("사업자 형태", "업종", "업력")


def _issue(level, where, what, why=""):
    return {"level": level, "where": where, "what": what, "why": why}


def _survey(data, out):
    s = data.get("survey")
    if not s:
        out.append(_issue(FATAL, "설문지", "설문지를 읽지 못했습니다",
                          "정량 진단 전체가 이 문서에서 나온다"))
        return

    ans = s.get("part3_answers") or {}
    summary = s.get("part3_summary") or {}
    # 조사자가 요약표에 '미응답'이라고 적은 차원은 파싱 실패가 아니다.
    # 못 읽은 것과 안 쓴 것을 같은 등급으로 막으면, 정상 데이터가 치명으로 걸려
    # 아무도 검증을 안 믿게 된다.
    blank = set(summary.get("declared_blank") or [])
    expected = 102 - len(blank) * QUESTIONS_PER_DIM

    if blank:
        out.append(_issue(WARN, "PART3",
                          f"{'·'.join(sorted(blank))} 차원 미응답(조사자 명시)",
                          "합계·평균은 유효응답 기준으로 산출된다. "
                          "타 업체와 직접 비교할 때 유의가 필요하다"))

    if len(ans) < min(MIN_ANSWERS, expected):
        out.append(_issue(FATAL, "PART3",
                          f"응답 {len(ans)}/{expected}개만 판독됨",
                          "차원 평균을 믿을 수 없다"))
    elif len(ans) < expected:
        out.append(_issue(WARN, "PART3", f"응답 {len(ans)}/{expected}개",
                          "빠진 문항은 평균 계산에서 제외된다"))

    for code in DIM_CODES:
        n = sum(1 for q in ans if q.startswith(code))
        if code in blank:
            if n:
                out.append(_issue(WARN, f"PART3/{code}",
                                  f"미응답으로 적혔는데 {n}문항이 판독됨",
                                  "요약표와 응답이 어긋난다"))
            continue
        if n < MIN_PER_DIM:
            out.append(_issue(FATAL, f"PART3/{code}",
                              f"{n}/{QUESTIONS_PER_DIM}문항만 판독됨",
                              "이 차원의 점수가 왜곡된다"))

    # 조사자 손계산과 코드 채점을 맞춰본다. 50부에서 눈으로 못 보는 판독 오류를
    # 걸러내는 유일한 외부 근거다 — 실제로 업체43 L차원 오독을 이것이 잡았다.
    declared = summary.get("declared") or {}
    if declared:
        from .score import score_dimensions
        dims = score_dimensions(ans)
        for code, want in sorted(declared.items()):
            got = dims[code]
            if got["total"] != want["total"]:
                out.append(_issue(FATAL, f"PART3/{code}",
                                  f"합계 {got['total']}점인데 조사자는 {want['total']}점으로 적음",
                                  "판독이 조사자 채점과 다르다. 원본 표시를 확인해야 한다"))

    vals = list(ans.values())
    if vals:
        top = max(set(vals), key=vals.count)
        ratio = vals.count(top) / len(vals)
        if ratio == 1.0:
            out.append(_issue(FATAL, "PART3", f"102문항 전부 {top}점",
                              "차원 간 차이가 없어 진단이 성립하지 않는다"))
        elif ratio >= SKEW_RATIO:
            out.append(_issue(WARN, "PART3",
                              f"{ratio:.0%}가 {top}점에 쏠림",
                              "자기평가가 한쪽으로 기울었을 수 있다"))

    p1 = s.get("part1_info") or {}
    for key, v in p1.items():
        raw, sel = (v.get("raw") or ""), (v.get("selected") or [])
        if sel:
            continue
        if any(k in key for k in KEY_FIELDS) and "□" in raw:
            out.append(_issue(WARN, f"PART1/{key}", "선택지를 읽지 못함",
                              "사업 환경 서술과 표에서 빈칸이 된다"))
        elif "□" in raw:
            # 예전에는 네모 줄이 값으로 실려 표지까지 축소시켰다(CHANGELOG).
            # 지금은 render·prompt 가 이 칸을 뺀다 — 원본 빈칸인지 판독 실패인지만 본다.
            out.append(_issue(WARN, f"PART1/{key}", "보기 중 고른 항목이 없음",
                              "개요 표와 프롬프트에서 뺀다. 원본 빈칸인지 확인한다"))

    p2 = s.get("part2_assets") or []
    miss = [a["asset"] for a in p2 if a.get("owned") == "있음" and not a.get("usage")]
    if miss:
        out.append(_issue(WARN, "PART2", f"활용도 미기입 {len(miss)}종",
                          " · ".join(miss[:3])))


def _journeys(data, out):
    js = data.get("journeys") or []
    if not js:
        # **문서가 없는 것**과 **문서는 있는데 못 읽은 것**을 가른다.
        #
        # 못 읽은 것은 파싱 실패이므로 치명이다 — 조용히 반쯤 읽히느니 크게
        # 실패하는 편이 낫다. 반면 아예 내지 않은 업체가 있다(업체19).
        # 그것은 자료의 현실이지 고장이 아니고, 이제 7장을 싣지 않는 길이
        # 있으므로(build_sections) 보고서는 그대로 성립한다. 치명으로 두면
        # `--all` 을 돌릴 때마다 그 업체만 손으로 --ignore-checks 를 줘야 하고,
        # 원장에도 계속 실패로 남는다. 상권 리포트가 없을 때와 같은 취급이다.
        if not (data.get("sources") or {}).get("journey"):
            out.append(_issue(WARN, "고객여정", "고객여정지도가 제출되지 않았습니다",
                              "7장을 싣지 않고 나머지로 진단한다"))
            return
        out.append(_issue(FATAL, "고객여정", "여정 표를 찾지 못했습니다",
                          "문서는 있으나 표를 읽지 못했다 — 7장 전체가 이 표에서 나온다"))
        return
    for j in js:
        nm, stages = j.get("name", "?"), j.get("stages") or []
        if len(stages) < MIN_STAGES:
            out.append(_issue(WARN, f"고객여정/{nm}", f"단계 {len(stages)}개",
                              "감정 곡선을 그리기에 너무 적다"))
        emos = [s.get("emotion") for s in stages if s.get("emotion") is not None]
        if not emos:
            out.append(_issue(WARN, f"고객여정/{nm}", "감정 점수가 하나도 없음",
                              "감정 곡선 없이 서술만 실린다"))
        bad = [e for e in emos if not (1 <= int(e) <= 5)]
        if bad:
            out.append(_issue(WARN, f"고객여정/{nm}",
                              f"감정 점수 범위 밖: {bad}", "1~5 척도를 벗어났다"))


def _interview(data, out):
    iv = data.get("interview") or {}
    res = iv.get("responses") or {}
    if not res:
        out.append(_issue(FATAL, "인터뷰", "응답을 찾지 못했습니다",
                          "정성 진단의 근거가 통째로 빈다"))
        return
    empty = [k for k, r in res.items() if not (r.get("answer") or "").strip()]
    short = [k for k, r in res.items()
             if 0 < len((r.get("answer") or "").strip()) < SHORT_ANSWER]
    dead = len(empty) + len(short)
    if dead / len(res) >= EMPTY_ANSWER_RATIO:
        lvl = FATAL if dead == len(res) else WARN
        out.append(_issue(lvl, "인터뷰",
                          f"{len(res)}문항 중 {dead}개가 비었거나 한 줄 미만",
                          "서술이 일반론으로 흐른다"))


def check(data, market_path=None):
    """파싱 결과 → 문제 목록. 빈 목록이면 통과."""
    out = []
    _survey(data, out)
    _journeys(data, out)
    _interview(data, out)

    if not market_path:
        # 실패가 아니다 — 상권 리포트가 없으면 '사업 환경' 장으로 대체된다.
        out.append(_issue(WARN, "상권", "상권분석 리포트 없음",
                          "'사업 환경' 장으로 대체된다. 필요하면 소상공인365에서 받는다"))

    # 파서가 남긴 검수 플래그도 같은 목록에 합친다 — 볼 곳을 하나로.
    for r in data.get("review", []):
        out.append(_issue(WARN, r.get("where", "?"), r.get("reason", ""), ""))

    order = {FATAL: 0, WARN: 1}
    out.sort(key=lambda i: order[i["level"]])
    return out


def fatal(issues):
    return [i for i in issues if i["level"] == FATAL]


def to_text(name, issues):
    """사람이 읽을 검증 보고. 파일로 남긴다."""
    L = [f"# 검증 보고 — {name}", ""]
    f, w = fatal(issues), [i for i in issues if i["level"] == WARN]
    if not issues:
        L.append("문제 없음. 서술 생성으로 진행할 수 있다.")
        return "\n".join(L) + "\n"
    L.append(f"치명 {len(f)}건 · 경고 {len(w)}건")
    if f:
        L += ["", "## 치명 — 이 상태로는 보고서를 만들 수 없다", ""]
        for i in f:
            L.append(f"- **{i['where']}** {i['what']}"
                     + (f"\n  - {i['why']}" if i["why"] else ""))
    if w:
        L += ["", "## 경고 — 진행하되 확인이 필요하다", ""]
        for i in w:
            L.append(f"- **{i['where']}** {i['what']}"
                     + (f"\n  - {i['why']}" if i["why"] else ""))
    return "\n".join(L) + "\n"
