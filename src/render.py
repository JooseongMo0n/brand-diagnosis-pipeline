# -*- coding: utf-8 -*-
"""렌더링: 컨텍스트 조립 → Jinja2 HTML → (Chrome/weasyprint) PDF.

PDF 경로:
  1) Google Chrome --headless --print-to-pdf  (기본, 시스템 설치 불필요)
  2) weasyprint                                (설치돼 있으면 사용 가능)
둘 다 없으면 HTML만 생성하고 브라우저 인쇄를 안내한다.
"""
import datetime
import glob
import os
import re
import subprocess
import unicodedata

from jinja2 import Environment, FileSystemLoader, select_autoescape

from .constants import DIMENSIONS, AREAS, MATURITY_LEVELS, DIM_CODES
from .parse_roster import load_overrides
from . import reads

TEMPLATE_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "templates")

# PART1 표시 순서 — (설문 라벨 매칭 키, 보고서 표기, 줄바꿈 허용)
#
# 설문지의 라벨은 입력 양식용이라 '업체명 / 브랜드명', '사업장 소재지(시·도)',
# '업종(택1)'처럼 안내 문구가 붙어 있다. 표에서는 항목명 길이를 고르게 맞춰야
# 두 쌍(항목–값 / 항목–값)이 나란히 읽히므로 표기를 다시 정한다.
# 값은 한 줄이 원칙이고, 길이를 예측할 수 없는 업체명·소재지만 줄바꿈을 허용한다.
PART1_FIELDS = [
    ("업체명",     "업체명",       True),
    ("대표자",     "대표자",       False),
    ("소재지",     "소재지",       True),
    ("사업자 형태", "사업자 형태",  False),
    ("업종",       "업종",         False),
    ("업력",       "업력",         False),
    ("종업원",     "종업원",       False),
    ("연 매출",    "연 매출",      False),
    ("온라인",     "온라인 매출",  False),
    ("지역",       "지역자원 연계", False),
]

# Gap 매트릭스 정렬 기준 — 높은 것이 위로 온다
PRIORITY_ORDER = {"높음": 0, "중간": 1, "낮음": 2}

# 설문 원문에 남는 입력 양식 흔적 — 빈 괄호, '기타( 내용 )' 껍데기 등
_ETC = re.compile(r"^기타\s*\((.*)\)$")
_PHONE = re.compile(r"\d[\d.\-\s]{6,}\d")


def _clean_value(key, val):
    """설문 원문 → 표에 실을 표기. 양식 문구를 걷어내고 표기를 통일한다."""
    v = re.sub(r"\s+", " ", val or "").strip()
    if key == "대표자":
        # 설문은 '성함 / 연락처'를 한 칸에 받는다. 보고서에는 성함만 싣는다.
        v = _PHONE.sub("", v.split("/")[0]).strip()
    m = _ETC.match(v)
    if m:                       # '기타(  요가   )' → '요가'
        v = m.group(1).strip() or "기타"
    v = re.sub(r"\(\s*\)", "", v).strip()
    v = v.replace("해당없음", "해당 없음")
    if key == "연 매출" and re.search(r"\d", v):
        # 설문 보기 다섯 중 둘은 '5천만 미만' · '5억 이상'처럼 범위어로 끝난다.
        # 뒤에 '원'을 그냥 붙이면 '5천만 미만 원'이 되어 어순이 어긋난다 —
        # 단위는 금액에 붙고 범위어는 그 뒤에 온다. 45부 중 21부가 이 둘을
        # 골랐다(나머지 '1억~3억' 같은 구간 보기는 뒤에 붙는 것이 맞다).
        v = re.sub(r"\s*원(?=\s|$)", "", v).strip()
        m = re.match(r"^(.*?)\s*(미만|이상|이하|초과)$", v)
        v = f"{m.group(1)} 원 {m.group(2)}" if m else v + " 원"
    return v


def _name_fixes():
    """{명부 표기: 정본 이름} — `names.json` 의 이름 교정.

    한쪽이 다른 쪽의 부분 문자열이면 바꾸지 않는다. 줄여 적은 표기
    ('업체37 약칭' / '업체37')를 교정하면 정본 안의 조각을 다시 치환해
    이름이 불어난다 — 한 번 나면 50부 중 어디서 났는지 찾기 어렵다.
    """
    return {w: r for w, r in load_overrides().items()
            if w not in r and r not in w}


def _fix_names(text):
    """표기 교정을 원본 문구에도 적용한다(`names.json`).

    업체 개요 표는 설문지에 적힌 값을 그대로 싣는데, 표기가 갈리는 업체에서는
    표지('업체42')와 개요 표('업체42')가 어긋나 오식으로 읽힌다. 개요 표는
    인용이 아니라 사실 정리이므로 교정된 이름으로 적는다."""
    for wrong, right in _name_fixes().items():
        if wrong in text:
            text = text.replace(wrong, right)
    return text


def _fix_names_deep(obj):
    """서술(dict/list/str) 안의 업체명 표기를 정본으로 맞춘다.

    서술은 설문·인터뷰 원문을 근거로 쓰이므로 모델이 **문서에 적힌 표기**를
    따라간다. 이름이 교정된 업체는 문서가 명부 표기(업체42의 `업체42`)로
    적혀 있어, 표지와 서술이 갈리면 어느 쪽이 상호인지 독자가 알 수 없다.
    상표 출원을 권하는 문장에 틀린 이름이 들어가면 그대로 실행 지침이 된다.

    **서술에만 건다.** 인터뷰 인용문과 여정 표 칸은 대표·조사자가 쓴 글이라
    그대로 싣는다 — 인용을 코드가 고쳐 쓰지는 않는다.
    """
    if isinstance(obj, str):
        return _fix_names(obj)
    if isinstance(obj, list):
        return [_fix_names_deep(v) for v in obj]
    if isinstance(obj, dict):
        return {k: _fix_names_deep(v) for k, v in obj.items()}
    return obj


def _part1_display(info):
    """parse_part1 결과 → [{label, value, wrap}] 순서 정리."""
    rows = []
    for key, label, wrap in PART1_FIELDS:
        for raw_label, v in info.items():
            if key.replace(" ", "") not in raw_label.replace(" ", ""):
                continue
            val = ", ".join(v["selected"]) if v["selected"] else v["raw"]
            if not v["selected"] and re.search("[□■]", v["raw"] or ""):
                # 보기는 있는데 고른 것이 없다 — 원본이 빈칸이다. 네모 줄을 값처럼
                # 싣지 않고 다른 빈 칸처럼 행을 뺀다(업체35 온라인 매출).
                val = ""
            val = _fix_names(_clean_value(key, val))
            if val:
                # 값은 한 줄이 원칙이지만, 파싱이 어긋나 원문이 통째로 들어오면
                # nowrap 칸이 지면 밖으로 삐져나가고 Chrome이 문서 전체를 줄인다.
                # 표지까지 작아지는 사고를 표 한 칸이 일으키게 두지 않는다.
                rows.append({"label": label, "value": val,
                             "wrap": wrap or len(val) > 24})
            break
    return rows


OWNED_MARKS = ("있음", "등록", "출원중")


def _batchim(word):
    """앞말이 받침으로 끝나는가. 한글이 아니면 판단하지 않는다(None)."""
    ch = (word or "").strip()[-1:]
    if not ("가" <= ch <= "힣"):
        return None
    return bool((ord(ch) - 0xAC00) % 28)


def _wa(word):
    """앞말의 받침에 맞춰 '와/과'를 고른다.

    자산 이름은 업체마다 다르므로 조사를 고정해 둘 수 없다 —
    '자사몰와', '카탈로그과' 같은 문장이 50개 보고서에 흩어진다."""
    return "과" if _batchim(word) else "와"


def _eun(word):
    """앞말의 받침에 맞춰 '은/는'을 고른다.

    업체명은 코드가 고를 수 없는 값인데 성숙단계 판정 문장이 '는'을 박아
    두어, 받침으로 끝나는 이름 24개가 '업체26는 Lv.4' 로 나갔다. 명부
    50개 중 24개가 여기 걸린다 — 한 부의 오타가 아니라 절반의 규칙이다.
    한글이 아닌 글자로 끝나면 '는'으로 둔다(읽는 법을 코드가 정할 수 없다)."""
    return "은" if _batchim(word) else "는"


def _assets_view(assets):
    """브랜드 자산 10종 → 보유·미보유로 가른 표시 자료.

    설문 원자료는 10행 모두 같은 무게의 표였는데, 실제로는 대부분이 '없음'이라
    지면의 대부분이 빈 칸이었다. '없음'을 여덟 줄 세우는 것은 정보도 아니고,
    "부족한 부분은 실패가 아니라 현재의 발전 단계로 설명한다"는 서술 원칙과도
    어긋난다. 보유한 것을 표로 세우고 미보유는 목록으로 접는다.

    한 줄 판정은 데이터에서 바로 만든다 — 사실 요약이라 해석이 아니고,
    50개 보고서가 같은 문장 틀을 쓰게 되며, API 비용도 들지 않는다.
    """
    owned = [a for a in assets if a.get("owned") in OWNED_MARKS]
    missing = [a for a in assets if a.get("owned") not in OWNED_MARKS]
    uses = [a["usage"] for a in owned if a.get("usage")]
    avg = round(sum(uses) / len(uses), 2) if uses else None

    # 판정 문장에는 괄호 부연을 뺀다 ('SNS 채널(인스타·블로그 등)' → 'SNS 채널')
    def _names(items):
        out = [re.sub(r"\s*\(.*?\)", "", a["asset"]).strip() for a in items]
        if len(out) == 1:
            return out[0]
        if len(out) == 2:
            return f"{out[0]}{_wa(out[0])} {out[1]}"
        return ", ".join(out[:-1]) + f", {out[-1]}"

    # 나열은 짧은 쪽으로 한다. 여덟 종을 보유한 업체에서 보유 목록을 다 부르면
    # '결론 한 줄'이 세 줄이 되어 한 줄로 못박는다는 자리의 뜻이 없어진다.
    # 열 중 여덟을 가졌다면 독자가 알아야 할 것은 없는 둘이 무엇인가이다.
    if not owned:
        verdict = f"전체 {len(assets)}종 가운데 확보된 브랜드 자산은 아직 확인되지 않는다."
    elif not missing:
        verdict = f"전체 {len(assets)}종을 모두 보유하고 있다."
    elif len(missing) < len(owned):
        verdict = (f"전체 {len(assets)}종 중 {len(owned)}종을 보유하고 있으며, "
                   f"아직 마련되지 않은 자산은 {_names(missing)}이다.")
    else:
        verdict = (f"전체 {len(assets)}종 중 {len(owned)}종을 보유하고 있으며, "
                   f"확보된 자산은 {_names(owned)}이다.")
    return {"owned": owned, "missing": missing, "n": len(assets),
            "n_owned": len(owned), "avg": avg, "verdict": verdict}


def _journey_blocks(insights, journey_charts):
    """여정 서술과 감정 그래프를 짝짓는다.

    이름으로만 맞추면 서술이 여정명을 글자 그대로 받아쓸 때만 맞는다.
    설문의 여정명이 '1회 체험'처럼 구체적이면 서술도 그대로 쓰지만,
    '고객여정'처럼 뭉뚱그려져 있으면 서술은 제목을 새로 짓는다
    ('업체26 외식 고객여정(검색-방문-식사-결제-후기-추천)').
    그러면 짝이 어긋나고 그림이 통째로 빠진다 — 감정 점수는 멀쩡히 있는데도.

    서술은 여정을 받은 순서대로 쓰므로, 이름이 맞으면 이름으로,
    아니면 순서로 짝짓는다. 남는 쪽은 그림 없이 서술만 싣는다.
    """
    by_name = {c["name"]: c for c in journey_charts}
    taken, blocks = set(), []
    for i, ins in enumerate(insights):
        chart = by_name.get(ins.get("journey"))
        if chart is None and i < len(journey_charts):
            chart = journey_charts[i]
        if chart is not None and chart["name"] in taken:
            chart = None
        if chart is not None:
            taken.add(chart["name"])
        blocks.append({"ins": ins, "chart": chart})
    return blocks


# ── 폰트에 없는 글자 ──────────────────────────────────────────────
# Chrome은 @font-face 폰트에 없는 글자 하나를 만나면 그 글자만 시스템 폰트로
# 그리고, macOS에서는 그것이 Type 3로 박힌다(흐리고 검색·복사가 어긋난다).
# `pdffonts`로 확인하기 전에는 눈에 잘 띄지 않아 50부에서 조용히 섞인다.
#
# 원본 문서와 서술에는 별난 문자가 섞여 온다 — 업체02 설문지의 '20∼50명'은
# 물결표가 아니라 수학 기호 U+223C였다. 그래서 렌더 직전에 **뜻이 같고 폰트에
# 있는 글자**로 바꾼다. 짝을 모르는 글자는 억지로 지우지 않고 검수로 알린다 —
# 지우면 '9,900원' 같은 값이 소리 없이 뭉개진다.
FONT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                        "assets", "fonts")

_LOOKALIKE = {
    "\u223c": "~",   # ∼ 수학 물결 → 물결표
    "\u02dc": "~",   # ˜ 스페이싱 틸드
    "\uff5e": "~",   # ～ 전각 물결
    "\u2500": "-",   # ─ 괘선
    "\u2502": "|",   # │ 괘선
    "\u2015": "\u2014",   # ― → —
    "\u2043": "\u00b7",   # ⁃ → ·
    "\u2219": "\u00b7",   # ∙ → ·
    "\u25aa": "\u00b7",   # ▪ → ·
    # Symbol·Wingdings 글머리표. Word가 이 글자들을 유니코드가 아니라 사용자
    # 영역에 넣어 저장한다 — 어느 폰트에도 없으므로 그대로 두면 Type 3가 된다.
    "\uf0b7": "\u00b7",   # Symbol • (업체14·업체15 인터뷰지)
    "\uf0a7": "\u00b7",   # Wingdings ▪
    "\uf0d8": "\u00b7",   # Wingdings ➢
    "\uf0fc": "\u2713",   # Wingdings ✓
}


def _font_coverage():
    """번들 폰트가 가진 코드포인트. fontTools가 없으면 None(검사 생략)."""
    if _font_coverage.cache is not None:
        return _font_coverage.cache or None
    cov = set()
    try:
        from fontTools.ttLib import TTFont
    except ImportError:
        _font_coverage.cache = set()
        return None
    for path in sorted(glob.glob(os.path.join(FONT_DIR, "*.ttf"))):
        try:
            font = TTFont(path, lazy=True)
            for t in font["cmap"].tables:
                cov |= set(t.cmap.keys())
            font.close()
        except Exception:
            continue
    _font_coverage.cache = cov
    return cov or None


_font_coverage.cache = None


def _font_safe(obj, cov, missing):
    """문맥 전체를 훑어 폰트에 없는 글자를 바꾼다. 남은 것은 missing에 모은다."""
    if isinstance(obj, str):
        if obj.isascii():            # base64 그림·영문은 볼 것 없다
            return obj
        out = []
        for ch in obj:
            # 줄바꿈·탭은 폰트에 글리프가 없는 것이 정상이다
            if ch.isspace() or ord(ch) < 0x20:
                out.append(ch)
                continue
            if cov is None or ord(ch) in cov:
                out.append(ch)
                continue
            alt = _LOOKALIKE.get(ch)
            if alt is None:
                alt = unicodedata.normalize("NFKC", ch)
                if any(ord(c) not in cov for c in alt):
                    alt = None
            if alt is None:
                missing.add(ch)
                out.append(ch)
            else:
                out.append(alt)
        return "".join(out)
    if isinstance(obj, dict):
        return {k: _font_safe(v, cov, missing) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_font_safe(v, cov, missing) for v in obj]
    return obj


def font_safe_context(ctx):
    """렌더용 문맥을 폰트가 감당할 수 있는 글자로 정리한다."""
    cov = _font_coverage()
    missing = set()
    out = _font_safe(ctx, cov, missing)
    out["font_warnings"] = [
        f"폰트에 없는 글자 {ch!r}(U+{ord(ch):04X}) — 그 글자만 시스템 폰트로 "
        "그려집니다(Type 3). 대체 글자를 정해 주세요." for ch in sorted(missing)]
    return out


def _tools_used(data):
    """표지·판권에 적을 '진단 도구' 목록. **실제로 쓴 자료만** 적는다.

    셋을 다 받는 것이 기본이지만 그렇지 않은 업체가 있다 — 업체19는
    고객여정지도를 내지 않았다. 그런데도 표지에 그것이 도구로 적혀 있으면
    조사자는 낸 줄 알고 대표는 안 낸 줄 아는 상태로 같은 문장을 읽게 된다.
    50부에서 어느 부가 무엇을 냈는지는 이 줄로만 드러난다.
    """
    tools = []
    if (data.get("survey") or {}).get("part3_answers"):
        # 괄호를 쓰지 않는다 — 판권 문장이 이 목록을 다시 괄호로 감싼다.
        tools.append("정량 설문 102문항")
    if data.get("interview"):
        tools.append("브랜드 아이덴티티 인터뷰")
    if data.get("journeys"):
        tools.append("고객여정지도")
    return tools


def build_context(data, score, charts, narr):
    # 표기 교정은 서술을 쓰기 전에 한 번 건다 — gap 표·여정 블록이 여기서 갈라져
    # 나가므로, 뒤에서 각각 걸면 언젠가 한 갈래를 빠뜨린다.
    narr = _fix_names_deep(narr)
    dims = score["dimensions"]
    # 차원 표: 영역별 그룹
    area_rows = []
    for key in ("I", "II", "III"):
        meta = AREAS[key]
        drows = [dims[c] for c in meta["dims"]]
        area_rows.append({"area": score["areas"][key], "dims": drows})

    # Gap 매트릭스에 정량 점수 병합.
    # 서술이 내놓는 순서에는 뜻이 없다(낮음·낮음·중간·높음·높음… 식으로 섞여 나온다).
    # 우선순위 표에서 순서가 없으면 독자는 아홉 행을 전부 읽어야 무엇부터
    # 손대야 하는지 알게 된다. 우선순위 → 점수 낮은 순으로 세운다.
    gap_rows = []
    for g in narr.get("gap_analysis", []):
        d = dims.get(g["dim"])
        gap_rows.append({**g,
                         "dim_name": DIMENSIONS.get(g["dim"], {}).get("name", ""),
                         "score": d["avg"] if d else None})
    gap_rows.sort(key=lambda g: (PRIORITY_ORDER.get(g.get("priority"), 9),
                                 g["score"] if g["score"] is not None else 9))

    # 성숙단계 표 (현재 레벨 강조)
    cur = score["maturity"]["level"]
    maturity_table = []
    for lv in (1, 2, 3, 4):
        m = MATURITY_LEVELS[lv]
        maturity_table.append({
            "level": lv, "name": m["name"],
            "focus": AREAS[m["focus_area"]]["no"] + ". " + AREAS[m["focus_area"]]["name"],
            "awareness": m["awareness"], "coaching": m["coaching"],
            "current": lv == cur,
        })

    interview = data.get("interview") or {}
    assets = data["survey"]["part2_assets"] if data.get("survey") else []
    asset_view = _assets_view(assets)

    area_ok = any((narr.get("area_analysis") or {}).get(k, {}).get("summary")
                  for k in ("I", "II", "III"))
    # 점포 업체는 상권을, 제조·메이커는 사업 조건을 다룬다. 같은 자리·같은 번호에
    # 놓되 제목만 바꾼다 — 50개 보고서의 목차 골격을 동일하게 유지하기 위함이다.
    ctx = narr.get("context_analysis") or {}
    titles = ({} if ctx.get("kind") == "market"
              else {"context": ("사업 환경", "Business Environment")})
    sections = build_sections({
        "context": bool(ctx.get("headline")),
        "assets": bool(assets),
        "qual": area_ok,
        # **자료**가 있는지로 가른다. 서술이 찼는지로 가르면 여정지도를 내지
        # 않은 업체에서 AI가 지어낸 장이 실린다(업체19가 그랬다).
        "journey": bool(data.get("journeys")) and bool(narr.get("journey_insights")),
    }, titles)
    return font_safe_context({
        "sections": sections,
        "name": data["name"],
        "issued": datetime.date.today().strftime("%Y년 %-m월 %-d일"),
        "part1": _part1_display(data["survey"]["part1_info"]) if data.get("survey") else [],
        "assets": assets,
        "av": asset_view,
        "score": score,
        "area_rows": area_rows,
        "charts": charts,
        # 그림 밑 한 줄 판독 — 데이터에서 조립한다(src/reads.py)
        "reads": {"area": reads.area(score), "radar": reads.radar(score)},
        "narr": narr,
        "gap_rows": gap_rows,
        "journey_blocks": _journey_blocks(narr.get("journey_insights") or [],
                                          charts.get("journeys") or []),
        "maturity_table": maturity_table,
        "interview": interview,
        "journeys": data.get("journeys", []),
        # 표지·판권에 적는 '진단 도구'. 실제로 쓴 자료만 적는다.
        "tools": _tools_used(data),
        "review": data.get("review", []),
        "generated": True,
    })


# 섹션 목록 — 순서는 고정, 번호는 실제로 실리는 것에만 매긴다.
# 자료가 없는 업체에서 '6 고객여정 분석' 제목만 찍히고 아래가 비는 사고를 막고,
# 빠진 섹션 때문에 번호가 3,4,6,7처럼 튀지도 않게 한다.
SECTION_ORDER = [
    ("summary",  "종합 요약",                  "Executive Summary"),
    # 제목·영문은 업체 유형에 따라 바뀐다(상권/사업). build_sections의 titles 참고.
    ("context",  "상권 환경",                  "Market Environment"),
    ("assets",   "브랜드 자산 보유·활용 현황",  "Brand Assets"),
    ("quant",    "정량 진단 결과",             "Quantitative Diagnosis"),
    ("maturity", "브랜드 성숙단계 판정",        "Maturity Stage"),
    ("qual",     "정성 진단 · 영역별 심층 해석", "Qualitative Diagnosis"),
    ("journey",  "고객여정 분석",              "Customer Journey"),
    ("closing",  "종합 제언",                  "Recommendation"),
]


def build_sections(available, titles=None):
    """{key: {"no", "title", "en"}} — available에 False인 키는 제외한다.

    available에 없는 키는 항상 싣는다(점수·서술은 언제나 존재한다).
    titles는 {key: (title, en)} 형태의 제목 교체다(업체 유형별 표기)."""
    out, n = {}, 0
    for key, title, en in SECTION_ORDER:
        if not available.get(key, True):
            continue
        title, en = (titles or {}).get(key, (title, en))
        n += 1
        out[key] = {"no": n, "title": title, "en": en}
    return out


def render_html(context):
    env = Environment(
        loader=FileSystemLoader(TEMPLATE_DIR),
        autoescape=select_autoescape(["html"]),
        trim_blocks=True, lstrip_blocks=True,
    )
    env.filters["nl2br"] = lambda s: (s or "").replace("\n", "<br>")
    env.filters["eun"] = _eun
    # 점수 표기는 보고서 전체에서 소수 두 자리로 통일한다.
    # 2.7 / 3.2 / 2.47 이 섞이면 같은 척도의 값으로 안 읽힌다.
    env.filters["sc"] = lambda v: "" if v is None else "%.2f" % float(v)
    tmpl = env.get_template("report.html.j2")
    return tmpl.render(**context)


CHROME_PATHS = [
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
]


def html_to_pdf(html_path, pdf_path):
    """HTML → PDF. Chrome headless 우선, 없으면 weasyprint, 둘 다 없으면 False."""
    chrome = next((p for p in CHROME_PATHS if os.path.exists(p)), None)
    if chrome:
        subprocess.run(
            [chrome, "--headless", "--disable-gpu", "--no-pdf-header-footer",
             f"--print-to-pdf={pdf_path}", f"file://{os.path.abspath(html_path)}"],
            check=True, capture_output=True,
        )
        return "chrome"
    try:
        from weasyprint import HTML
        HTML(filename=html_path).write_pdf(pdf_path)
        return "weasyprint"
    except Exception:
        return None


def render(context, out_dir="out"):
    """2단계 렌더링 — 목차 쪽수를 채우기 위함이다.

    1차: 쪽수 자리를 비운 목차로 PDF를 만든다(목차 페이지가 이미 존재하므로
         이후 쪽 위치가 확정된다).
    2차: 1차 PDF에서 각 섹션의 시작 쪽을 읽어 목차를 채우고 다시 만든다.
    마지막으로 쪽번호를 얹는다. 표지·목차에는 번호를 매기지 않는다.
    """
    from . import paginate

    os.makedirs(out_dir, exist_ok=True)
    html_path = os.path.join(out_dir, f"{context['name']}.html")
    pdf_path = os.path.join(out_dir, f"{context['name']}.pdf")

    def _write(ctx):
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(render_html(ctx))
        return html_to_pdf(html_path, pdf_path)

    engine = _write({**context, "toc_pages": {}})
    if engine:
        pages = paginate.section_pages(pdf_path, context.get("sections", {}))
        if pages:
            engine = _write({**context, "toc_pages": pages})
            # Word 쪽도 이 값을 쓴다. `PAGEREF` 는 갱신 전까지 박아 둔 값을
            # 그대로 보이므로 맞는 쪽수를 넣어야 한다 — render_docx._toc.
            context["toc_pages"] = pages
        paginate.stamp_page_numbers(
            pdf_path, label=f"{context['name']} · 브랜드 진단 보고서")
    return html_path, (pdf_path if engine else None), engine
