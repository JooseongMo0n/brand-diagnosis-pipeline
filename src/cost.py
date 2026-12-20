# -*- coding: utf-8 -*-
"""API 사용량·비용 집계.

data/usage.jsonl(호출 한 건당 한 줄)을 읽어 업체별·전체 비용을 낸다.

왜 별도 파일인가 — 원장(.runs.json)은 업체당 한 줄이라 마지막 실행분만 남는다.
UI를 다듬는 동안 같은 업체를 열 번 재생성하면 아홉 번은 기록에서 사라지는데
실제로 나간 돈은 열 번치다. 부당 단가를 알려면 누적이 필요하다.

    python3 -m src.cost              # 표로 출력
    python3 -m src.cost --md         # out/_cost.md 로도 저장

단가
----
OpenRouter는 호출마다 **실제 과금액**을 함께 돌려준다. 그 값이 기록에 있으면
그것을 쓴다 — 모델을 바꾸든 단가가 개정되든 집계가 저절로 맞는다.

아래 정가는 그 값이 없는 기록(MonoRouter 시절)에만 쓰는 환산표다. 그때 실제로
나간 돈은 리셀러 마진이 붙은 값이라 **하한**으로 읽는다. 과거 기록을 새 단가로
다시 매기지 않는 이유가 이것이다 — 그달에 나간 돈과 어긋난다.

    RATE_IN_USD=15
    RATE_OUT_USD=75
    USD_KRW=1380
"""
import glob
import json
import os
import sys
import unicodedata

DEFAULTS = {"RATE_IN_USD": 15.0, "RATE_OUT_USD": 75.0, "USD_KRW": 1380.0}
USAGE_LOG = os.path.join("data", "usage.jsonl")


def _rate(var):
    """환경변수 → .env → 기본값 순으로 읽는다."""
    if os.environ.get(var):
        try:
            return float(os.environ[var])
        except ValueError:
            pass
    if os.path.exists(".env"):
        for ln in open(".env", encoding="utf-8"):
            ln = ln.strip()
            if ln.startswith(var + "="):
                try:
                    return float(ln.split("=", 1)[1].strip().strip('"\''))
                except ValueError:
                    pass
    return DEFAULTS[var]


def load(path=USAGE_LOG):
    """usage.jsonl → 레코드 리스트. 깨진 줄은 건너뛴다."""
    if not os.path.exists(path):
        return []
    out = []
    for ln in open(path, encoding="utf-8"):
        ln = ln.strip()
        if not ln:
            continue
        try:
            r = json.loads(ln)
        except ValueError:
            continue
        if r.get("in") is not None or r.get("out") is not None:
            out.append(r)
    return out


def cost(rec, r_in, r_out):
    """호출 한 건의 비용(USD). 라우터가 알려준 실제 과금액이 있으면 그것을 쓴다."""
    if rec.get("usd") is not None:
        return rec["usd"]
    return ((rec.get("in") or 0) * r_in + (rec.get("out") or 0) * r_out) / 1_000_000


def _narrated():
    """정본 서술이 있는 업체 이름(`narrative/<업체>.json`)."""
    return {unicodedata.normalize("NFC", os.path.basename(p)[:-5])
            for p in glob.glob(os.path.join("narrative", "*.json"))}


def _canon(name, known):
    """원장의 이름 → 정본 이름.

    원장은 그때 `--name` 으로 준 이름을 그대로 남긴다. 이름 교정(`names.json`)
    전에 돈 기록은 명부 표기(`업체42`)로, 명부 표기가 아닌 이름으로 잘못 돈
    기록은 줄인 표기(`업체37 약칭`)로 남아 같은 업체가 두 줄로 갈린다. 교정표를
    먼저 걸고, 그래도 서술이 없는 이름이면 그 이름으로 시작하는 정본이 **하나뿐일
    때만** 합친다(둘 이상이면 어느 쪽인지 코드가 정하지 않는다).
    """
    from src.parse_roster import load_overrides
    name = unicodedata.normalize("NFC", name)
    name = load_overrides().get(name, name)
    if name in known:
        return name
    hits = [k for k in known if k.startswith(name)]
    return hits[0] if len(hits) == 1 else name


def by_company(records, r_in, r_out):
    """업체별 집계 → [{name, calls, in, out, usd}] (비용 큰 순)."""
    agg = {}
    known = _narrated()
    for r in records:
        name = _canon(r.get("name", "?"), known)
        a = agg.setdefault(name,
                           {"name": name, "calls": 0,
                            "in": 0, "out": 0, "usd": 0.0})
        a["calls"] += 1
        a["in"] += r.get("in") or 0
        a["out"] += r.get("out") or 0
        a["usd"] += cost(r, r_in, r_out)
    return sorted(agg.values(), key=lambda a: -a["usd"])


def _pad(s, width):
    import unicodedata
    w = sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))
    return str(s) + " " * max(1, width - w)


def report(records, r_in, r_out, krw):
    """사람이 읽을 표 문자열."""
    if not records:
        return ("기록이 없습니다 — data/usage.jsonl 이 비어 있습니다.\n"
                "이 파일은 --api 로 서술을 생성할 때부터 쌓입니다.")

    rows = by_company(records, r_in, r_out)
    total_usd = sum(a["usd"] for a in rows)
    total_in = sum(a["in"] for a in rows)
    total_out = sum(a["out"] for a in rows)

    L = [f"단가: 라우터가 알려준 실제 과금액 우선 · 없으면 입력 ${r_in:g} / "
         f"출력 ${r_out:g} per MTok · 환율 {krw:,.0f}원",
         "(옛 기록은 정가 환산이라 리셀러 마진이 빠진 하한이다)",
         "",
         _pad("업체", 18) + "호출  " + f"{'입력':>9} {'출력':>9}  {'원화':>9}",
         "─" * 60]
    for a in rows:
        L.append(_pad(a["name"], 18) + f"{a['calls']:>3}  "
                 f"{a['in']:>9,} {a['out']:>9,}  {a['usd'] * krw:>8,.0f}원")
    L.append("─" * 60)
    L.append(_pad(f"합계 {len(rows)}개 업체", 18) + f"{len(records):>3}  "
             f"{total_in:>9,} {total_out:>9,}  {total_usd * krw:>8,.0f}원")

    if rows:
        avg = total_usd * krw / len(rows)
        L += ["", f"업체당 평균 {avg:,.0f}원 "
                  f"(재생성 포함 · 업체당 호출 {len(records) / len(rows):.1f}회)"]
        # 재생성을 빼고 '한 번에 성공했을 때'의 단가도 같이 본다 — 50개 배치의
        # 예상 비용은 이쪽이지, UI를 다듬느라 열 번 돌린 지금 값이 아니다.
        firsts = {}
        for r in records:
            if r.get("kind") == "full":
                firsts.setdefault(r.get("name"), r)
        if firsts:
            one = sum(cost(r, r_in, r_out) for r in firsts.values()) / len(firsts)
            L.append(f"1회 생성 기준 {one * krw:,.0f}원 → 50개 배치 예상 "
                     f"{one * krw * 50:,.0f}원")

    # 서술은 있는데 원장에 없는 업체 — API 대신 서브에이전트가 쓴 서술이다
    # (`<업체>.subagent.json.bak`). 라우터 과금이 없으므로 위 합계에 들지 않는다.
    # 이 줄이 없으면 '38개 업체'만 보고 나머지가 빠진 줄 모른다.
    missing = sorted(_narrated() - {a["name"] for a in rows})
    if missing:
        sub = [m for m in missing if os.path.exists(
            os.path.join("narrative", m + ".subagent.json.bak"))]
        other = [m for m in missing if m not in sub]
        if sub:
            L += ["", f"서브에이전트 작성 {len(sub)}개 업체 — API 과금 없음(위 합계 밖)",
                  "  " + " · ".join(sub)]
        if other:
            L += ["", f"원장 기록 없음 {len(other)}개 업체", "  " + " · ".join(other)]
    return "\n".join(L)


def main():
    r_in, r_out, krw = (_rate("RATE_IN_USD"), _rate("RATE_OUT_USD"),
                        _rate("USD_KRW"))
    records = load()
    text = report(records, r_in, r_out, krw)
    print(text)
    if "--md" in sys.argv:
        os.makedirs("out", exist_ok=True)
        with open(os.path.join("out", "_cost.md"), "w", encoding="utf-8") as f:
            f.write("# API 사용량·비용\n\n```\n" + text + "\n```\n")
        print("\n→ out/_cost.md")
    return 0


if __name__ == "__main__":
    sys.exit(main())
