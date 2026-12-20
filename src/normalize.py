# -*- coding: utf-8 -*-
"""3개 파서를 통합해 업체별 정규화 JSON을 만든다.

docs 폴더에서 파일명 패턴으로 3종 문서를 찾고, 파싱 결과를 하나의
dict로 합친다. 파싱이 불완전한 부분은 예외로 중단하지 않고
`review` 목록에 남겨 사람이 검수/보정할 수 있게 한다.
"""
import glob
import json
import os
import unicodedata

from .parse_survey import parse_survey
from .parse_journey import parse_journey
from .parse_interview import parse_interview
from .constants import DIM_CODES, QUESTIONS_PER_DIM


def _nfc(s):
    # macOS 파일명은 NFD(자소 분리)로 저장됨 → NFC로 정규화 후 비교
    return unicodedata.normalize("NFC", s)


DOCX = (".docx",)


def _find(docs_dir, *keywords, exts=DOCX):
    """docs_dir(하위 폴더 포함)에서 keywords를 모두 포함하는 문서 1개를 찾는다.

    업체별 하위 폴더(docs/<교수>/<업체>/…)로 몇 겹을 정리해도 동작하며,
    폴더명 오타는 파일명만 보므로 영향을 주지 않는다. 임시파일(~$…)은 건너뛴다.
    """
    keys = [_nfc(k) for k in keywords]
    cands = []
    for ext in exts:
        cands += glob.glob(os.path.join(docs_dir, "*" + ext))
        cands += glob.glob(os.path.join(docs_dir, "**", "*" + ext), recursive=True)
    for path in sorted(set(cands)):
        base = _nfc(os.path.basename(path))
        if base.startswith("~$"):
            continue
        if all(k in base for k in keys):
            return path
    return None


def _docx_in(dirpath, *keywords, exts=DOCX):
    """폴더 **한 겹** 안에서 keywords를 모두 포함하는 문서.

    후보가 둘 이상이면 None — 한 폴더에 두 업체가 섞여 있을 때 남의 문서를
    끌어오느니 '없음'으로 두고 검수에 올리는 편이 안전하다."""
    keys = [_nfc(k) for k in keywords]
    try:
        files = sorted(os.listdir(dirpath))
    except OSError:
        return None
    hits = [os.path.join(dirpath, f) for f in files
            if not f.startswith("~$") and _nfc(f).lower().endswith(exts)
            and all(k in _nfc(f) for k in keys)]
    return hits[0] if len(hits) == 1 else None


def company_dir(docs_dir, name):
    """그 업체의 문서가 모여 있는 폴더.

    **파일명에 업체명이 들어간 문서가 있는 폴더**를 그 업체의 폴더로 본다.
    폴더명은 근거로 삼지 않는다 — `01_업체42`처럼 순번이 붙거나
    `업체01 오타`처럼 오타가 있어도 파일이 있는 자리는 정확하기 때문이다.
    docs 루트는 여러 업체가 섞이므로 폴더로 치지 않는다."""
    want = _nfc(name)
    root_abs = os.path.abspath(docs_dir)
    for root, _dirs, files in os.walk(docs_dir):
        if os.path.abspath(root) == root_abs:
            continue
        for f in sorted(files):
            fn = _nfc(f)
            if fn.startswith("~$") or not fn.lower().endswith((".docx", ".pdf")):
                continue
            if want in fn:
                return root
    return None


def find_doc(docs_dir, name, keyword, exts=DOCX):
    """업체의 <keyword> 문서 경로. 없으면 None.

    1) 파일명에 업체명과 keyword가 다 있으면 그것.
    2) 없으면 **그 업체 폴더 안**에서 keyword만으로 찾는다. 업체명 표기가
       문서마다 흔들리는 일이 있어서다(업체42 설문지 / 업체42 여정·인터뷰).
       표기를 열거해 맞추면 50부에서 언젠가 빠뜨린다 — 같은 폴더에 있다는
       사실을 근거로 쓴다. 상권 PDF를 찾는 방식과 같은 사다리다.
    """
    hit = _find(docs_dir, name, keyword, exts=exts)
    if hit:
        return hit
    cdir = company_dir(docs_dir, name)
    return _docx_in(cdir, keyword, exts=exts) if cdir else None


def build_dataset(docs_dir, name):
    """docs_dir 안에서 name(업체명)이 들어간 3종 문서를 파싱해 통합 dict 반환."""
    survey_path = find_doc(docs_dir, name, "설문지")
    journey_path = find_doc(docs_dir, name, "고객여정")
    # 인터뷰지는 PDF로 내보내 제출되기도 한다(업체16). 설문지·여정지도는
    # 표 구조를 그대로 읽어야 하므로 docx만 받는다 — PDF면 크게 실패해야 한다.
    interview_path = find_doc(docs_dir, name, "인터뷰", exts=DOCX + (".pdf",))

    review = []
    missing = []
    source_notes = []
    for label, p in [("설문지", survey_path), ("고객여정지도", journey_path), ("인터뷰지", interview_path)]:
        if p is None:
            missing.append(label)
        elif _nfc(name) not in _nfc(os.path.basename(p)):
            # 폴더를 근거로 찾아온 문서. 표기가 명부와 다르다는 뜻이라 알릴
            # 값이 있지만, `review`에 넣으면 안 된다 — 그것은 보고서 첫 장의
            # 검수 배너로 인쇄된다. 파일명은 독자가 볼 내용이 아니고, 판독이
            # 틀렸다는 뜻도 아니다. 로그로만 알린다.
            source_notes.append(f"{label} 파일명 표기가 명부와 다름 — "
                                f"폴더에서 찾음: {os.path.basename(p)}")

    data = {
        "name": name,
        "sources": {
            "survey": os.path.basename(survey_path) if survey_path else None,
            "journey": os.path.basename(journey_path) if journey_path else None,
            "interview": os.path.basename(interview_path) if interview_path else None,
        },
        "survey": None,
        "journeys": [],
        "interview": None,
        "review": review,
        "source_notes": source_notes,
    }
    if missing:
        review.append({"where": "문서탐색", "reason": f"문서 누락: {', '.join(missing)}"})

    if survey_path:
        s = parse_survey(survey_path)
        data["survey"] = s
        # PART3 누락/복수표기 검수 반영
        for r in s["part3_review"]:
            review.append({"where": f"PART3/{r['code']}", "reason": r["reason"], "detail": r})
        # 차원별 응답 수 점검 (각 6문항).
        # 조사자가 요약표에 '미응답'이라고 적은 차원은 뺀다 — 안 쓴 것을
        # 못 읽은 것처럼 적으면 검수 목록이 잡음으로 덮인다(verify.py가 따로 다룬다).
        declared_blank = set((s.get("part3_summary") or {}).get("declared_blank") or [])
        for dim in DIM_CODES:
            if dim in declared_blank:
                continue
            got = sum(1 for q in s["part3_answers"] if q.startswith(dim))
            if got != QUESTIONS_PER_DIM:
                review.append({"where": f"PART3/{dim}",
                               "reason": f"응답 {got}/{QUESTIONS_PER_DIM}개만 판독됨"})

    if journey_path:
        data["journeys"] = parse_journey(journey_path)
        if not data["journeys"]:
            review.append({"where": "고객여정", "reason": "여정 표를 찾지 못함"})

    if interview_path:
        data["interview"] = parse_interview(interview_path)
        if not data["interview"]["responses"]:
            review.append({"where": "인터뷰", "reason": "응답을 찾지 못함"})

    return data


def save_dataset(data, out_dir="data"):
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f"{data['name']}.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return path


if __name__ == "__main__":
    import sys
    name = sys.argv[2] if len(sys.argv) > 2 else "업체49"
    docs = sys.argv[1] if len(sys.argv) > 1 else "docs"
    d = build_dataset(docs, name)
    p = save_dataset(d)
    print(f"저장: {p}")
    print(f"검수 필요: {len(d['review'])}건")
    for r in d["review"]:
        print("  -", r["where"], ":", r["reason"])
