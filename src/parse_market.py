# -*- coding: utf-8 -*-
"""상권분석 리포트(소상공인365 PDF) 파서.

업체 폴더에 `상권분석리포트_<업체>.pdf` 를 넣어두면 자동으로 읽는다.
23쪽 전체를 서술에 쓰지는 않는다 — 이 프로젝트는 상권분석 프로젝트가 아니라
브랜드 진단이므로, 정량조사 결과와 대조되거나 근거를 보태는 지표만 남긴다.

남기는 것 : 업소 수(경쟁 밀도) · 월평균 매출 · 성별/연령대별 매출 구성 ·
            유동인구 성별/연령 구성 · 주중/주말 분포
버리는 것 : 배달매출, 교통시설, 주택현황, 월별 시계열 원표

'유동인구 연령 구성'과 '매출 연령 구성'이 어긋나는 지점이 브랜딩에서 가장
쓸모 있는 사실이라, 이 둘은 반드시 함께 넘긴다.
"""
import os
import re
import subprocess
import unicodedata

# 서술에 쓸 섹션만 통과시킨다. 숫자는 소상공인365 리포트의 목차 번호.
KEEP_SECTIONS = {
    "01": "요약",
    "02": "업종분석",
    "03": "매출분석",
    "04": "인구분석",
    "06": "고객특성",
}
SEC_RE = re.compile(r"^\s*(0[1-7])\s{2,}(\S+)")


def find_report(docs_dir, name):
    """업체 폴더(또는 하위 전체)에서 상권분석 리포트 PDF를 찾는다.

    파일명에 업체명이 있으면 그것으로 찾는다(`상권분석리포트_업체49.pdf`).
    없으면 **그 업체 폴더 안에 있다는 것**을 근거로 삼는다 — 소상공인365에서
    내려받으면 `상권분석리포트.pdf` 처럼 업체명 없이 오고, 50개를 매번 손으로
    고쳐 붙이면 언젠가 빠뜨린다. 폴더명은 `02_업체50`처럼 번호가 붙어도 된다.

    파일명 우선은 그대로다. 폴더명이 틀렸을 때 파일명이 구해주던 성질
    (`docs/업체01 오타/`)을 잃지 않기 위해서다.

    macOS 파일시스템은 한글 파일명을 NFD(자모 분리)로 저장하는데 파이썬
    문자열 리터럴은 NFC다. 정규화하지 않으면 '업체49'가 매칭되지 않는다."""
    want = unicodedata.normalize("NFC", name)
    fallback = None
    for root, _dirs, files in os.walk(docs_dir):
        in_folder = want in unicodedata.normalize("NFC", os.path.basename(root))
        for f in files:
            fn = unicodedata.normalize("NFC", f)
            if not (fn.lower().endswith(".pdf") and "상권분석" in fn):
                continue
            if want in fn:
                return os.path.join(root, f)
            if in_folder and fallback is None:
                fallback = os.path.join(root, f)
    return fallback


def _pdftotext(path):
    try:
        out = subprocess.run(["pdftotext", "-layout", path, "-"],
                             capture_output=True, timeout=60)
        return out.stdout.decode("utf-8", "replace")
    except (FileNotFoundError, subprocess.SubprocessError):
        return ""


def _clean(lines):
    """빈 줄·페이지 번호·차트 축 눈금(숫자만 있는 줄)을 걷어낸다.

    pdftotext는 막대그래프의 y축 눈금을 '1,800,000' 같은 단독 줄로 뱉는데,
    이게 표의 실제 수치와 섞이면 모델이 오독한다."""
    out = []
    for ln in lines:
        s = ln.strip()
        if not s:
            continue
        if re.fullmatch(r"[\d,]+", s):          # 축 눈금
            continue
        if re.fullmatch(r"\d{1,2}", s):          # 페이지 번호
            continue
        if re.fullmatch(r"['\d.\s,%~억만원개명건-]+", s) and len(s) < 12:
            continue
        out.append(re.sub(r"\s{3,}", "  ", s))
    return out


def parse(path):
    """PDF → {'meta':{...}, 'text': 서술용 요약 텍스트}. 실패 시 None."""
    raw = _pdftotext(path)
    if not raw.strip():
        return None
    lines = raw.split("\n")

    # ── 기본 정보 ──
    meta = {}
    m = re.search(r"분석지역\s*\n\s*(\S.*?)\s*\n", raw)
    if m:
        meta["area"] = m.group(1).strip()
    m = re.search(r"분석업종\s*\n\s*(\S.*?)\s*\n", raw)
    if m:
        meta["industry"] = m.group(1).strip()
    m = re.search(r"분석날짜\s+(\S+.*?)\n", raw)
    if m:
        meta["date"] = m.group(1).strip()

    # ── 섹션 분해 : 목차(앞부분)를 지나 본문부터 모은다 ──
    body_start = 0
    for i, ln in enumerate(lines):
        if re.match(r"^\s*01\s{4,}요약", ln):
            body_start = i
            break

    sections, cur = {}, None
    for ln in lines[body_start:]:
        m = SEC_RE.match(ln)
        if m and m.group(1) in KEEP_SECTIONS:
            cur = m.group(1)
            sections.setdefault(cur, [])
            continue
        if m:                      # 05·07 등 버리는 섹션으로 진입
            cur = None
            continue
        if cur:
            sections[cur].append(ln)

    parts = []
    for no in sorted(sections):
        body = _clean(sections[no])
        if body:
            parts.append(f"### {no} {KEEP_SECTIONS[no]}\n" + "\n".join(body))

    return {"meta": meta, "text": "\n\n".join(parts),
            "figures": extract_figures(raw)}


# ── 수치 추출 (차트용) ────────────────────────────────────────────
#
# 서술은 텍스트를 통째로 모델에 넘겨 맡기지만, 그림은 사람이 규격을 정해 그린다.
# 모델이 그린 숫자는 50개 보고서에서 모양이 제각각이 되고 검증도 어렵다.
#
# 소상공인365 리포트는 양식이 고정이라 '표 제목 → 몇 줄 뒤 비율 행'이 항상 같다.
# 각 표의 첫 번째 지역 행만 쓴다 — 매출은 행정동, 유동인구는 선택영역이 첫 행이다.
AGE_BINS = ["10대", "20대", "30대", "40대", "50대", "60대+"]
TIME_BINS = ["05~09시", "09~12시", "12~14시", "14~18시", "18~23시", "23~05시"]

# 지역명은 표의 행 머리에만 나온다. 줄 첫머리로 못박지 않으면 '유동인구'가
# '유동인 + 구'로 잘려 지역으로 잡힌다.
# '선택영역'은 같은 리포트 안에서도 표마다 '선택 영역'으로 띄어 쓴 곳이 있다
# (유동인구 표는 붙여 쓰고 매출 표는 띄어 쓴다). 둘 다 받고 표기는 붙여서 통일한다.
_REGION = re.compile(r"^\s*(선택\s?영역|[가-힣]{2,8}(?:동|읍|면|리|구|시|군))\s")
_NUM = re.compile(r"\d+(?:\.\d+)?")


def _first_ratio(lines, start, ncount, span=18):
    """표 제목 이후 첫 '비율' 행 → (지역명, [값…]). 못 찾으면 (None, None).

    '매출건수비율'은 건수 기준이라 금액 비율과 섞이면 안 된다."""
    region = None
    for ln in lines[start + 1:start + 1 + span]:
        if "매출건수" in ln:
            continue
        m = _REGION.match(ln)
        if m:
            region = m.group(1).replace(" ", "")
        if "비율" not in ln:
            continue
        vals = [float(v) for v in _NUM.findall(ln)]
        if len(vals) == ncount:
            return region, vals
    return None, None


def _find(lines, marker):
    for i, ln in enumerate(lines):
        if marker in ln:
            return i
    return -1


def extract_figures(raw):
    """리포트 원문 → 차트용 수치. 뽑히지 않은 항목은 키 자체를 넣지 않는다.

    반환 예:
      {"age":  {"bins":[…], "flow":[…], "sales":[…], "region":{…}},
       "time": {"bins":[…], "flow":[…], "sales":[…]},
       "gender": {"flow":[남,여], "sales":[남,여]}}
    """
    lines = raw.split("\n")
    out = {}

    # 성별(2) + 연령대(6) = 8개 값이 한 행에 온다.
    i = _find(lines, "성별/연령대별 일평균 유동인구")
    fr, fv = _first_ratio(lines, i, 8) if i >= 0 else (None, None)
    i = _find(lines, "성별/연령대별 월평균 매출액")
    sr, sv = _first_ratio(lines, i, 8) if i >= 0 else (None, None)

    if fv and sv:
        out["age"] = {"bins": AGE_BINS, "flow": fv[2:], "sales": sv[2:],
                      "region": {"flow": fr, "sales": sr}}
        out["gender"] = {"flow": fv[:2], "sales": sv[:2]}

    i = _find(lines, "시간대별 일평균 유동인구")
    _, ftv = _first_ratio(lines, i, 6) if i >= 0 else (None, None)
    i = _find(lines, "시간대별 월평균 매출액")
    _, stv = _first_ratio(lines, i, 6) if i >= 0 else (None, None)
    if ftv and stv:
        out["time"] = {"bins": TIME_BINS, "flow": ftv, "sales": stv}

    return out


def to_prompt_block(parsed, max_chars=9000):
    """프롬프트에 넣을 블록. 지나치게 길면 뒤를 자른다."""
    if not parsed or not parsed.get("text"):
        return ""
    meta = parsed.get("meta", {})
    head = " · ".join(f"{k}={v}" for k, v in meta.items() if v)
    body = parsed["text"]
    if len(body) > max_chars:
        body = body[:max_chars] + "\n…(이하 생략)"
    return (f"\n## 상권분석 (소상공인365) {head}\n"
            f"※ 아래는 원 리포트에서 브랜드 진단에 필요한 지표만 추린 것이다.\n"
            f"{body}")
