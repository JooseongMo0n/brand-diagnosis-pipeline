# -*- coding: utf-8 -*-
"""업체 리스트(xlsx) 파서 — 사업 환경 요약의 근거 데이터.

docs/업체_리스트.xlsx 는 50개 업체의 업태·업종·주요품목·권역·업력·수출여부·
사업장 주소를 담고 있다. 설문지에는 없는 '사업의 객관적 조건'이 여기 있으므로,
진단 서술에서 정량 점수와 대조하는 축으로 쓴다.

  예) 업력 92개월 · 수출 중 · 브랜드 성숙도 Lv.2
      → 사업은 성숙했으나 브랜드가 따라오지 못한 전형

업태로 '상권분석이 유의미한 업체'와 '사업 환경 요약이 맞는 업체'를 가른다.
제조업은 주소가 공장·지식산업센터라 반경 상권이 의미를 갖지 못한다.
"""
import datetime
import json
import os
import re

ROSTER_FILENAME = "업체_리스트.xlsx"

# 명부 값이 틀렸을 때의 교정표. 저장소 뿌리의 `names.json` 에 있다.
# 명부는 주관기관이 주는 것이라 손대지 않고(다시 받으면 덮인다), 교정만 따로
# 둔다. 보고서 표지·산출물 파일명·서술이 모두 교정된 값을 따른다.
#
# 틀리는 것은 업체명만이 아니다. 업체04는 주소와 권역이 맞지 않게
# 적혀 있었다. 그래서 값을
# 문자열로 적으면 이름 교정, 객체로 적으면 그 칸만 덮어쓰기로 읽는다.
#
#   "업체42": "업체42"          → 업체명을 고친다
#   "업체04": { "region": "○○권" } → region 칸만 고친다
#
# 어느 쪽이든 확인은 조사자에게 받는다 — 코드가 옳고 그름을 정하지 않는다.
NAMES_FILE = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "names.json")


def load_overrides(path=NAMES_FILE):
    """{명부 표기: 맞는 표기}. 파일이 없거나 깨졌으면 빈 dict.

    객체로 적은 칸 교정에서도 `name` 칸이 있으면 이름 교정으로 함께 읽는다.
    """
    fixes = load_field_fixes(path)
    out = {k: v for k, v in _load(path).items()
           if isinstance(v, str) and not k.startswith("_")}
    for k, v in fixes.items():
        if v.get("name"):
            out[k] = v["name"]
    return out


def load_field_fixes(path=NAMES_FILE):
    """{명부 표기: {칸: 값}}. 객체로 적은 것만 모은다."""
    return {k: v for k, v in _load(path).items()
            if isinstance(v, dict) and not k.startswith("_")}


def _load(path):
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}

# 리스트 2행(헤더)의 컬럼명 → 내부 키
COLMAP = {
    "업체명": "name", "대표자": "ceo", "연락처": "phone",
    "업태": "sector", "업종": "industry", "주요품목": "items",
    "지역기반\n특산물 활용": "local_produce", "사업적 특성": "traits",
    "설립\n연월일": "founded", "업력\n(개월)": "months",
    "권역": "region", "사업장 주소": "address",
    "수출여부 및 국가": "export", "제출처": "submitter",
}


def _kind(sector):
    """업태 → 상권분석 적합도 구분.

    'offline' : 손님이 찾아오는 점포 — 상권분석이 진단에 직접 쓰인다.
    'maker'   : 제조 — 주소가 공장·사무실이라 상권이 아니라 사업 환경으로 본다.
    """
    s = (sector or "").replace("\n", "").replace(" ", "")
    if "음식" in s or "숙막" in s or "숙박" in s:
        return "offline"
    if re.search(r"소매|도매", s) and "제조" not in s:
        return "offline"
    if "제조" in s:
        return "maker"
    return "maker"


def load_roster(docs_dir="docs", filename=ROSTER_FILENAME):
    """업체명 → 메타 dict. 파일이 없으면 빈 dict(파이프라인은 계속 진행)."""
    path = os.path.join(docs_dir, filename)
    if not os.path.exists(path):
        return {}
    try:
        import openpyxl
    except ImportError:
        return {}

    overrides = load_overrides()
    field_fixes = load_field_fixes()
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    header = list(next(ws.iter_rows(min_row=2, max_row=2, values_only=True)))
    idx = {}
    for label, key in COLMAP.items():
        if label in header:
            idx[key] = header.index(label)

    roster = {}
    for row in ws.iter_rows(min_row=4, values_only=True):
        nm = row[idx["name"]] if "name" in idx else None
        if not nm or not str(nm).strip():
            continue
        rec = {}
        for key, i in idx.items():
            v = row[i]
            rec[key] = str(v).replace("\n", " ").strip() if v is not None else ""
        nm = str(nm).strip()
        # 칸 교정은 **명부 표기로** 찾는다 — 이름 교정 전에 적용해야
        # 한 업체의 이름과 칸을 함께 고칠 수 있다.
        for key, val in (field_fixes.get(nm) or {}).items():
            if key != "name":
                rec[key] = val
        # kind 는 업태에서 나오므로 교정을 반영한 뒤에 매긴다.
        rec["kind"] = _kind(rec.get("sector"))
        nm = overrides.get(nm, nm)
        rec["name"] = nm
        roster[nm] = rec
    return roster


def find(roster, name):
    """업체명으로 조회. 공백·괄호 차이를 흡수한다."""
    if name in roster:
        return roster[name]
    key = re.sub(r"[\s()（）]", "", name)
    for k, v in roster.items():
        if re.sub(r"[\s()（）]", "", k) == key:
            return v
    return None


_FOUNDED = re.compile(r"(\d{4})\D+(\d{1,2})\D+(\d{1,2})")
_NUM_ONLY = re.compile(r"^\d+(\.\d+)?$")


def _months_since(founded, today=None):
    """설립일 → 오늘까지 흐른 개월. 읽을 수 없으면 None.

    명부의 `업력(개월)` 칸은 명부를 **만든 시점에 한 번 계산돼 굳은 값**이다.
    50개를 역산하면 27개가 2026년 4월 한 달에 몰린다 — 그때 계산해 적은 것이다.
    발행일이 그로부터 멀어질수록 어긋나고, 보고서는 배치가 도착할 때마다 몇 달에
    걸쳐 나가므로 어긋남은 커지기만 한다.
    """
    if not founded:
        return None
    m = _FOUNDED.search(str(founded))
    if not m:
        return None                      # 'YYYY년0월DD일'(업체18) 같은 오기
    y, mo = int(m.group(1)), int(m.group(2))
    if not 1 <= mo <= 12:
        return None
    t = today or datetime.date.today()
    return (t.year - y) * 12 + (t.month - mo)


def _tenure(months, founded=None, today=None):
    """업력을 사람이 말하는 단위로. 명부는 개월로만 적혀 있다.

    그대로 넘기면 서술이 그 단위를 그대로 쓴다 — 실제로 '업력 202개월'(16년),
    '업력 135개월'(11년)이 보고서에 실려 나갔다. 읽는 사람은 고령의 소상공인이고
    아무도 자기 업력을 개월로 말하지 않는다.

    24개월 미만만 개월로 둔다. 그 아래에서는 '1년'보다 '18개월'이 실제로 더
    구체적이기 때문이다. 그 위는 년으로 끊고, 나머지 개월이 있으면 함께 적는다.

    **설립일이 있으면 그것으로 다시 센다.** 설립일이 사실이고 개월수는 거기서
    나온 파생값인데, 파생값만 낡기 때문이다. 업체30은 명부가 2개월이라 적었지만
    설립일로 세면 발행 시점에는 6개월이었고, 프롬프트에 설립일과
    업력이 나란히 들어가는 탓에 서술이 **"20XX년 X월 X일 설립으로 업력 2개월"**
    이라 써 모순이 지면에 그대로 드러났다. 24개월을 넘으면 년으로 뭉개져 이
    어긋남이 안 보이므로, 드러나는 자리가 곧 갓 만든 브랜드다.

    다시 센 값이 명부보다 **작으면 명부를 쓴다.** 그런 경우는 설립일 쪽이 틀린
    것이다 — 업체11은 설립일이 발행일보다 미래(YYYY년 M월)로 적혀 있다.

    **`names.json` 의 칸 교정으로 '1~3년' 처럼 사람이 읽는 표기를 직접 줄 수
    있다.** 설립일이 그 브랜드의 실질 업력과 다른 경우가 있기 때문이다 — 업체30은
    법인 설립은 최근이지만 기존 브랜드에서 이어 온 사업이라
    대표가 설문에 '1~3년'이라 답했다. 사업을 승계하거나 법인으로 전환한 업체는
    같은 자리에 놓인다. 어느 쪽이 맞는지 코드가 정할 수 없으므로 조사자 확인을
    받아 적고, 적힌 값은 설립일보다 앞선다(다시 세지 않는다).
    """
    if isinstance(months, str):
        t = months.strip()
        if t and not _NUM_ONLY.match(t):
            return t
    try:
        m = int(float(months))
    except (TypeError, ValueError):
        m = 0
    fresh = _months_since(founded, today)
    if fresh is not None and fresh > m:
        m = fresh
    if m <= 0:
        return None
    if m < 24:
        return f"{m}개월"
    y, r = divmod(m, 12)
    return f"{y}년" if r == 0 else f"{y}년 {r}개월"


def to_prompt_block(rec):
    """프롬프트에 넣을 텍스트 블록. 개인정보(대표자·연락처)는 제외한다."""
    if not rec:
        return ""
    tenure = _tenure(rec.get("months"), rec.get("founded"))
    # 업력을 손으로 적어 준 업체는 **설립일을 빼고 보낸다.** 두 값을 나란히
    # 주면 모델이 산술로 엮어 모순을 쓴다 — 업체30 첫 판이 "20XX년 X월 X일
    # 설립으로 업력 2개월"이었다(발행은 8월). 손으로 적는 경우는 애초에 설립일과
    # 업력이 다른 것을 세는 경우이므로, 둘 중 사람이 정한 쪽만 남긴다.
    hand = isinstance(rec.get("months"), str) and not _NUM_ONLY.match(
        str(rec.get("months")).strip())
    # **코드가 못 읽는 설립일은 모델에게도 주지 않는다.** 업체18의 `YYYY년0월DD일`
    # 은 '0월'이라 `_months_since` 가 None 을 돌려주고 업력은 명부 개월수로 세는데,
    # 글자만 프롬프트에 남으면 모델이 'YYYY년 설립'으로 읽어 업력(명부 개월수)과
    # 엮는다 — 업체30에서 모순이 지면에 실린 그 자리다. 업력을 손으로 적어
    # 준 경우와 같은 이유이므로 같이 뺀다.
    readable = _months_since(rec.get("founded")) is not None
    fields = [("업태", "sector"), ("업종", "industry"),
              ("주요품목", "items"), ("권역", "region")]
    if not hand and readable:
        fields.append(("설립", "founded"))
    fields += [("지역 특산물 활용", "local_produce"),
               ("수출", "export"), ("사업적 특성", "traits")]

    L = ["\n## 사업 기본 정보 (사업계획 리스트)"]
    for label, key in fields:
        v = rec.get(key)
        if v:
            L.append(f"- {label}: {v}")
    # 업력은 순서상 '권역' 다음이 읽기 좋아 여기서 끼워 넣는다.
    if tenure:
        L.insert(5, f"- 업력: {tenure}")
    return "\n".join(L)
