# -*- coding: utf-8 -*-
"""채점 엔진.

원문 [분석 가이드] 규칙:
  - 차원별: 6문항 × 5점 = 30점 만점, 평균 = 합계/6
  - 영역별: Ⅰ(A~E,5차원), Ⅱ(F~K,6차원), Ⅲ(L~Q,6차원)
  - 강·약점: 평균 임계값 구간화 + 우선 개선영역(하위 차원)
  - 종합 성숙단계 Lv.1~4 판정

성숙단계 판정 규칙(문서화):
  브랜드 성숙은 전략(Ⅰ)→생성(Ⅱ)→실행(Ⅲ) 순으로 쌓인다는 전제하에,
  '가장 기초가 되는 취약 영역'이 현재 단계를 결정한다.
    · 영역Ⅰ 평균 < 3.0            → Lv.1 도입기 (전략 미정립)
    · 영역Ⅱ 평균 < 3.0            → Lv.2 성장기 (생성 미흡)
    · 영역Ⅲ 평균 < 3.0            → Lv.3 확장기 (실행 미흡)
    · 세 영역 모두 ≥ 3.0          → Lv.4 성숙기
  (기준값 3.0 = 5점 척도의 '보통'. 정확한 루브릭은 전문가 확정 여지가 있어
   기본값으로 제공하며 constants에서 조정 가능.)
"""
from .constants import (
    DIMENSIONS, DIM_CODES, AREAS, QUESTIONS_PER_DIM, SCALE_MAX,
    MATURITY_LEVELS, STRONG_THRESHOLD, WEAK_THRESHOLD,
)

MATURITY_CUTOFF = 3.0  # 영역 평균 판정 기준


def _grade(avg):
    if avg is None:
        return "미판정"
    if avg >= STRONG_THRESHOLD:
        return "강점"
    if avg <= WEAK_THRESHOLD:
        return "약점"
    return "보통"


def score_dimensions(answers):
    """answers: {"A1":3,...} → 차원별 점수 dict."""
    dims = {}
    for code in DIM_CODES:
        vals = [answers[f"{code}{i}"] for i in range(1, QUESTIONS_PER_DIM + 1)
                if f"{code}{i}" in answers]
        total = sum(vals)
        avg = round(total / len(vals), 2) if vals else None
        dims[code] = {
            "code": code,
            "name": DIMENSIONS[code]["name"],
            "area": DIMENSIONS[code]["area"],
            "n": len(vals),
            "total": total,
            "max": QUESTIONS_PER_DIM * SCALE_MAX,
            "avg": avg,
            "grade": _grade(avg),
        }
    return dims


def score_areas(dims):
    areas = {}
    for key, meta in AREAS.items():
        codes = meta["dims"]
        totals = [dims[c]["total"] for c in codes]
        ns = [dims[c]["n"] for c in codes]
        avgs = [dims[c]["avg"] for c in codes if dims[c]["avg"] is not None]
        total = sum(totals)
        nq = sum(ns)
        avg = round(total / nq, 2) if nq else None
        areas[key] = {
            "key": key,
            "no": meta["no"],
            "name": meta["name"],
            "en": meta["en"],
            "desc": meta["desc"],
            "dims": codes,
            "total": total,
            "max": len(codes) * QUESTIONS_PER_DIM * SCALE_MAX,
            "avg": avg,
        }
    return areas


def determine_maturity(areas):
    aI = areas["I"]["avg"] or 0
    aII = areas["II"]["avg"] or 0
    aIII = areas["III"]["avg"] or 0
    if aI < MATURITY_CUTOFF:
        level = 1
    elif aII < MATURITY_CUTOFF:
        level = 2
    elif aIII < MATURITY_CUTOFF:
        level = 3
    else:
        level = 4
    meta = MATURITY_LEVELS[level]
    return {
        "level": level,
        "name": meta["name"],
        "awareness": meta["awareness"],
        "coaching": meta["coaching"],
        "focus_area": meta["focus_area"],
        "focus_area_name": AREAS[meta["focus_area"]]["name"],
    }


def compute(answers, top_n=4):
    """정량 채점 종합."""
    dims = score_dimensions(answers)
    areas = score_areas(dims)
    maturity = determine_maturity(areas)

    ranked = sorted(
        [d for d in dims.values() if d["avg"] is not None],
        key=lambda d: d["avg"],
    )
    overall_total = sum(d["total"] for d in dims.values())
    overall_n = sum(d["n"] for d in dims.values())
    overall_avg = round(overall_total / overall_n, 2) if overall_n else None

    return {
        "dimensions": dims,
        "areas": areas,
        "maturity": maturity,
        "overall": {
            "total": overall_total,
            "max": overall_n * SCALE_MAX,
            "n": overall_n,
            "avg": overall_avg,
        },
        "priority_improvements": ranked[:top_n],   # 하위 차원
        "top_strengths": list(reversed(ranked[-top_n:])),
        "weak_dims": [d for d in dims.values() if d["grade"] == "약점"],
        "strong_dims": [d for d in dims.values() if d["grade"] == "강점"],
    }


if __name__ == "__main__":
    import sys, json
    from .parse_survey import parse_survey
    docs = sys.argv[1] if len(sys.argv) > 1 else \
        "docs/(정량조사)브랜드진단_설문지_v1_업체49.docx"
    s = parse_survey(docs)
    r = compute(s["part3_answers"])
    print("== 영역 ==")
    for k, a in r["areas"].items():
        print(f"  {a['no']} {a['name']}: {a['total']}/{a['max']} 평균 {a['avg']}")
    print("전체 평균:", r["overall"]["avg"])
    print("성숙단계: Lv.%d %s (초점 영역 %s)" %
          (r["maturity"]["level"], r["maturity"]["name"], r["maturity"]["focus_area_name"]))
    print("우선 개선:", [(d["code"], d["name"], d["avg"]) for d in r["priority_improvements"]])
    print("강점 Top:", [(d["code"], d["name"], d["avg"]) for d in r["top_strengths"]])
