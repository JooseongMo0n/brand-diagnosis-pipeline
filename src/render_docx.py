# -*- coding: utf-8 -*-
"""보고서 Word(docx) 렌더러.

왜 따로 있나
------------
갈라 놓은 것은 **지면을 그리는 층 하나**다. 자료 조립은
`render.build_context()` 가 이미 끝내 두었다 — 조사(`_eun`), 그림 판독
문장(`reads.py`), 표 정렬, 폰트에 없는 글자 치환까지. 이 파일은 그 묶음을
그대로 받아 Word 규칙으로 다시 그린다. 채점·서술·문장 조립이 두 벌이 되는
일은 없다. 지면 배치만 두 벌이다.

PDF가 정본이고 Word는 **조사자가 문구를 고치기 위한 부본**이다. 그래서 둘을
지킨다.

1. **서식은 스타일로 준다.** 글자에 직접 바르면 교수님이 문장을 세 줄 늘렸을
   때 서식이 따라오지 않는다. '보기엔 같은데 손대면 무너지는' 문서가 되고,
   그러면 PDF를 그대로 변환한 것과 다를 바가 없다.
2. **꼬리말 쪽번호는 Word가 세고, 목차 쪽수는 박아 둔다.** `PAGE`는 Word가
   쪽을 다시 나눌 때마다 스스로 고치지만 `PAGEREF`는 그렇지 않다. 한때
   `updateFields`로 열 때 갱신하게 했더니 **쪽 나눔이 끝나기 전에 갱신돼
   목차가 전부 1쪽이 됐고**, 열 때마다 '다른 파일을 참조할 수 있다'는 경고
   상자가 떴다. 지금은 PDF에서 잰 쪽수(`toc_pages`)를 필드의 값으로 박는다 —
   지면이 PDF와 겹치므로 같은 숫자다.

막대는 왜 표인가
----------------
막대 그래프(차원별 수준·활용도·영역 평균)를 그림으로 넣으면 교수님이 표의
폭을 바꿨을 때 막대만 제자리에 남는다. 칸 너비가 비율인 **한 줄짜리 표**로
넣으면 폭을 따라 늘고 준다. 눈금(약점 기준 2.50)은 칸 경계의 세로줄이 맡는다.

폰트
----
docx도 폰트를 심을 수 있다(ECMA-376 §17.8, 난독화된 .odttf). Pretendard와
Noto Sans KR 한자 subset은 둘 다 OFL이라 심는 것이 허용된다. 다만 Word
버전에 따라 안 먹기도 하므로 **폰트 파일을 함께 드려 한 번 설치**하시게 하는
편이 확실하다. 심기에 실패해도 문서는 열린다(그 글꼴만 대체된다).
"""
import base64
import copy
import io
import os
import re
import shutil
import struct
import zipfile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import (WD_ALIGN_PARAGRAPH, WD_LINE_SPACING,
                             WD_TAB_ALIGNMENT)
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

from .render import _eun

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FONT_DIR = os.path.join(ROOT, "assets", "fonts")

# ── 팔레트 — templates/styles.css 의 :root 와 같은 값 ────────────────
INK = "212121"
INK2 = "54544F"
INK3 = "8C8C86"
RULE = "D6D3CC"
RULE2 = "EAE7E0"
ACCENT = "E07400"          # 주황 — 판정과 경고에만
CREAM = "FFEAC1"           # 크림 — 면
ACCENT_D = "A85700"        # 크림 위에 얹는 주황
TINT = "FAF7F1"
WHITE = "FFFFFF"
# 크림 면 위의 칸 구분선. CSS 는 rgba(33,33,33,.16) 을 크림에 얹는다.
CREAM_RULE = "DBCAA7"
# 막대의 빈 부분. 크림 칸 안에서는 rgba(33,33,33,.13).
BAR_BG = "E4D6B7"

# 활자 위계 — CSS 의 --t1 ~ --t6
T1, T2, T3, T4, T5, T6 = 19, 13, 11, 10, 9.5, 7.5

FONT = "Pretendard"
FALLBACK = "Apple SD Gothic Neo"

PAGE_W = 210.0
MARGIN_X = 13.0
CONTENT_W = PAGE_W - MARGIN_X * 2      # 184mm

# 표지만 여백이 다르다 — 컬러블록이 지면 가장자리까지 나간다.
COVER_PAD_X = 6.35
COVER_BLOCK_W = 197.3
COVER_BLOCK_H = 91.7
COVER_INSET_X = 5.65        # 컬러블록 안쪽 왼쪽 여백 = 블록의 tblInd
COVER_INSET_T = 6.3         # 컬러블록 안쪽 위 여백
COVER_GAP = 5.65            # 주황–크림 사이  (.block.bot{ margin-top })
COVER_FACTS_GAP = 14.0      # 크림–통계 3단   (.cover .facts{ margin-top })
COVER_ISSUED_GAP = 9.0      # 통계–발행 정보  (.cover .issued{ margin-top })


# ── XML 잔손질 ──────────────────────────────────────────────────────
# OOXML 은 자식 차례가 규격에 박혀 있다. 뒤에 그냥 붙이면 Word 가 "읽을 수 없는
# 내용"이라며 문서를 거부한다 — 화면에는 아무 표시도 없다가 여는 순간 터진다.
# 그래서 모든 삽입이 이 표를 지나게 한다.
_ORDER = {
    "pPr": ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
            "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
            "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
            "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
            "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
            "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
            "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
            "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"],
    "rPr": ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
            "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
            "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
            "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
            "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
            "eastAsianLayout", "specVanish", "oMath", "rPrChange"],
    "tcPr": ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
             "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign",
             "hideMark", "headers", "cellIns", "cellDel", "cellMerge",
             "tcPrChange"],
    "trPr": ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore",
             "wAfter", "cantSplit", "trHeight", "tblHeader", "tblCellSpacing",
             "jc", "hidden", "ins", "del", "trPrChange"],
    "tblPr": ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual",
              "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
              "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout",
              "tblCellMar", "tblLook", "tblCaption", "tblDescription",
              "tblPrChange"],
    "sectPr": ["headerReference", "footerReference", "footnotePr", "endnotePr",
               "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType",
               "pgNumType", "cols", "formProt", "vAlign", "noEndnote",
               "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid",
               "printerSettings", "sectPrChange"],
}


def _local(el):
    return el.tag.split("}")[-1]


def _place(parent, el):
    order = _ORDER.get(_local(parent))
    name = _local(el)
    if not order or name not in order:
        parent.append(el)
        return el
    rank = order.index(name)
    for child in parent:
        cname = _local(child)
        if cname in order and order.index(cname) > rank:
            child.addprevious(el)
            return el
    parent.append(el)
    return el


def _sub(parent, tag, **attrs):
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn("w:" + k), str(v))
    return _place(parent, el)


def _shade(prop, fill):
    """칸·문단·글자 배경. prop 은 tcPr · pPr · rPr 중 하나."""
    _sub(prop, "w:shd", val="clear", color="auto", fill=fill)


def _borders(prop, tag, **sides):
    """sides: bottom=(sz, color) 꼴. sz 는 1/8 pt (1px ≈ 6)."""
    bdr = OxmlElement(tag)
    for side in ("top", "left", "bottom", "right"):
        spec = sides.get(side)
        if not spec:
            continue
        sz, color = spec
        _sub(bdr, "w:" + side, val="single", sz=sz, space=0, color=color)
    if len(bdr):
        _place(prop, bdr)
    return bdr


def _pPr(par):
    return par._p.get_or_add_pPr()


def _rPr(run):
    return run._r.get_or_add_rPr()


def _tcPr(cell):
    return cell._tc.get_or_add_tcPr()


def _rfonts(prop, name):
    """한글은 eastAsia 로 잡아야 Word 가 대체 글꼴로 새지 않는다."""
    rf = prop.find(qn("w:rFonts"))
    if rf is None:
        rf = _sub(prop, "w:rFonts")
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rf.set(qn("w:" + attr), name)


def _cell_width(cell, mm):
    tcPr = _tcPr(cell)
    for old in tcPr.findall(qn("w:tcW")):
        tcPr.remove(old)
    _sub(tcPr, "w:tcW", w=int(mm * 56.6929), type="dxa")
    cell.width = Mm(mm)


def _tbl_ind(table, mm):
    """표를 왼쪽 여백에서 얼마나 들여 놓을지.

    **Word 는 칸 안쪽 여백만큼 표를 왼쪽으로 당긴다.** 테두리·음영 상자의 왼쪽
    자리는 `여백 + tblInd − 칸의 왼쪽 안쪽 여백` 이다. CSS 의 padding 은 상자를
    움직이지 않으므로, 안쪽 여백을 준 표는 그만큼 tblInd 로 되밀어야 두 산출물이
    같은 자리에 선다. 표지 컬러블록이 5.65mm 왼쪽으로 삐져나가 오른쪽이 잘린
    것이 이것이었다."""
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblInd")):
        tblPr.remove(old)
    _sub(tblPr, "w:tblInd", w=int(mm * 56.6929), type="dxa")
    return table


def _cell_margins(table, top=0.0, left=0.0, bottom=0.0, right=0.0):
    """표 전체의 칸 안쪽 여백.

    Word 기본은 좌우 1.9mm 인데 CSS 는 `td{padding:8px 0}` 이라 좌우가 0 이고
    위아래가 2.1mm 다. 그대로 두면 열마다 글자가 밀리고 음영 상자가 왼쪽으로
    나간다. 칸마다 `_tight` 로 덮는 자리(막대·중첩 표)는 그대로 0 이 된다."""
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblCellMar")):
        tblPr.remove(old)
    mar = _sub(tblPr, "w:tblCellMar")
    for side, mm in (("top", top), ("left", left),
                     ("bottom", bottom), ("right", right)):
        _sub(mar, "w:" + side, w=int(mm * 56.6929), type="dxa")
    return table


# CSS 의 `tbody td{ padding:6px 8px }` — 표 기본. 6px = 1.59mm, 8px = 2.12mm.
# 업체 개요(.spec)와 차원별 점수(.dimtbl)는 값이 달라 각자 다시 준다.
CELL_PAD_Y, CELL_PAD_X = 1.59, 2.12


def _grid(table, widths_mm):
    """표의 열 너비를 못 박는다.

    Word 는 고정 배치에서 `w:tblGrid` 를 먼저 본다. 칸(`tcW`)만 주고 격자를
    두면 표가 **내용 폭으로 줄어든다** — 표지 컬러블록이 글자 폭만큼만 칠해져
    나온 것이 그 때문이었다. `tblW` 까지 함께 준다."""
    tbl = table._tbl
    old = tbl.find(qn("w:tblGrid"))
    if old is not None:
        tbl.remove(old)
    grid = OxmlElement("w:tblGrid")
    for w in widths_mm:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(int(w * 56.6929)))
        grid.append(col)
    tbl.tblPr.addnext(grid)
    for stale in tbl.tblPr.findall(qn("w:tblW")):
        tbl.tblPr.remove(stale)
    _sub(tbl.tblPr, "w:tblW", w=int(sum(widths_mm) * 56.6929), type="dxa")
    _sub(tbl.tblPr, "w:tblLayout", type="fixed")
    _cell_margins(table, top=CELL_PAD_Y, left=CELL_PAD_X,
                  bottom=CELL_PAD_Y, right=CELL_PAD_X)
    _tbl_ind(table, CELL_PAD_X)
    table.autofit = False


def _fixed(table, widths_mm):
    """열 너비를 못 박는다. Word 의 자동 맞춤은 긴 칸에 끌려간다."""
    _grid(table, widths_mm)
    for row in table.rows:
        for cell, w in zip(row.cells, widths_mm):
            _cell_width(cell, w)


def _no_borders(table):
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    bdr = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        _sub(bdr, "w:" + side, val="none", sz=0, space=0, color="auto")
    _place(tblPr, bdr)


def _row_height(row, mm, exact=False):
    trPr = row._tr.get_or_add_trPr()
    _sub(trPr, "w:trHeight", val=int(mm * 56.6929),
         hRule="exact" if exact else "atLeast")


def _cant_split(table):
    """행이 쪽을 넘어 쪼개지지 않게. CSS 의 `page-break-inside:avoid` 자리다.
    표가 행과 행 사이에서 넘어가는 것은 그대로 둔다 — 긴 표는 넘어가야 한다."""
    for row in table.rows:
        _sub(row._tr.get_or_add_trPr(), "w:cantSplit", val="1")
    return table


def _keep(par, together=True, with_next=False):
    pPr = _pPr(par)
    if together:
        _sub(pPr, "w:keepLines", val="1")
    if with_next:
        _sub(pPr, "w:keepNext", val="1")


def _spacer(target, mm, style="판권"):
    """세로 간격만 두는 빈 문단.

    빈 문단도 제 줄 높이를 차지하므로 그냥 두면 CSS 의 margin 보다 그만큼
    벌어진다. 글자를 1pt 로 줄이고 줄간격을 exact 1pt 로 못 박아 줄을 없앤 뒤
    간격은 전부 space_after 로 준다."""
    par = _p(target, "", style)
    _no_space(par)
    par.paragraph_format.line_spacing = Pt(1)          # exact — 줄을 없앤다
    _sub(_sub(_pPr(par), "w:rPr"), "w:sz", val="2")    # 1pt 글자
    par.paragraph_format.space_after = Mm(max(0.0, mm - 0.35))
    return par


def _no_space(par):
    par.paragraph_format.space_before = Pt(0)
    par.paragraph_format.space_after = Pt(0)


# ── 필드(쪽수·목차 쪽수)와 책갈피 ───────────────────────────────────
def _field(par, instr, cached="1"):
    """`{ PAGE }` 같은 필드. `cached` 는 갱신 전에 보이는 값이다.

    **`PAGE` 와 `PAGEREF` 는 다르게 움직인다.** `PAGE` 는 쪽을 다시 나눌 때
    Word 가 저절로 고치지만 `PAGEREF` 는 갱신할 때까지 이 값 그대로 있다.
    그러니 `PAGEREF` 에는 맞는 값을 넣어 둬야 한다 — `_toc` 참조."""
    r1 = par.add_run()
    _sub(r1._r, "w:fldChar", fldCharType="begin")
    r2 = par.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    r2._r.append(it)
    r3 = par.add_run()
    _sub(r3._r, "w:fldChar", fldCharType="separate")
    r4 = par.add_run(cached)
    r5 = par.add_run()
    _sub(r5._r, "w:fldChar", fldCharType="end")
    return [r1, r2, r3, r4, r5]


_BM_ID = [1000]


def _bookmark(par, name):
    _BM_ID[0] += 1
    bid = _BM_ID[0]
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bid))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bid))
    # `w:pPr` 는 문단의 **첫 자식**이어야 한다. 맨 앞에 꽂으면 규격을 어긴다.
    pPr = par._p.find(qn("w:pPr"))
    if pPr is None:
        par._p.insert(0, start)
    else:
        pPr.addnext(start)
    par._p.append(end)


# ── 스타일 ──────────────────────────────────────────────────────────
# 서식을 글자에 바르지 않고 여기 모아 둔다. 교수님이 문장을 늘려도 서식이
# 따라오고, 한 곳만 고치면 문서 전체가 함께 바뀐다.
STYLES = {
    # 이름                 크기  굵게  색     정렬     줄간격 앞  뒤
    "본문":              (T5,  False, INK,  "just",  1.687, 0, 8),
    "본문 좁게":         (T5,  False, INK,  "just",  1.55,  0, 3),
    "리드":              (11,  False, INK,  "just",  1.687, 0, 9),
    "섹션 제목":         (T1,  True,  INK,  "left",  1.10,  0, 4),
    "블록 제목":         (T2,  True,  INK,  "left",  1.30,  14, 5),
    "판정 한 줄":        (T2,  True,  INK,  "left",  1.50,  2, 7),
    "소제목":            (T3,  True,  INK,  "left",  1.40,  12, 3),
    "항목 라벨":         (T4,  True,  INK2, "left",  1.40,  5, 1),
    "본문 상세":         (T5,  False, INK,  "just",  1.62,  0, 3),
    "그림 판독":         (T5,  False, INK,  "center", 1.50, 3, 2),
    "캡션":              (8,   False, INK3, "center", 1.50, 0, 6),
    "각주":              (8.5, False, INK3, "left",  1.60,  0, 5),
    "목차 행":           (T2,  True,  INK,  "left",  1.30,  4, 4),
    "표 머리":           (8,   True,  INK,  "left",  1.30,  0, 0),
    "표 본문":           (9,   False, INK,  "left",  1.50,  0, 0),
    "표 본문 작게":      (T6,  False, INK2, "left",  1.55,  0, 0),
    "인용":              (T5,  False, INK2, "left",  1.72,  0, 4),
    "목록":              (T5,  False, INK,  "left",  1.62,  0, 4),
    "판권":              (8,   False, INK3, "left",  1.70,  0, 0),
    "표지 이름":         (45,  True,  WHITE, "left", 1.05,  0, 0),
    "표지 제목":         (34,  True,  INK,  "left",  1.05,  0, 0),
    "표지 라벨":         (9.5, True,  WHITE, "left", 1.30,  0, 0),
    "표지 값":           (12,  True,  INK,  "left",  1.35,  0, 0),
    "수치 라벨":         (T4,  True,  ACCENT_D, "left", 1.30, 0, 2),
    "수치 값":           (26,  True,  INK,  "left",  1.10,  0, 2),
    "수치 부연":         (T6,  False, INK2, "left",  1.50,  0, 0),
}

def _line(pf, pt):
    """줄간격을 CSS 의 line-height 와 같은 뜻으로 준다.

    CSS 의 line-height 는 **글자 크기**에 곱하지만 Word 의 배수 줄간격은
    **글꼴의 단일 줄높이**에 곱한다. Pretendard 는 1.193em 이라 같은 1.62 를
    줘도 Word 쪽이 19% 벌어졌다 — 14쪽짜리가 18쪽이 된 주된 원인이다. 그래서
    배수가 아니라 `글자 크기 × line-height` 를 그대로 준다.

    규칙은 **exact 가 아니라 atLeast** 다. exact 는 줄 높이를 못 박아 더 큰
    것이 오면 **말없이 잘라 낸다** — 상권 차트 두 장이 통째로 사라진 적이
    있고, 한자는 Noto(1.448em)라 본문에서도 잘릴 자리다. atLeast 면
    Pretendard 글줄에는 준 값이 그대로 나오고, 그림·한자처럼 더 큰 것이 올
    때만 줄이 스스로 자란다. 50부에서 눈으로 못 보는 잘림을 만들지 않는다."""
    pf.line_spacing = Pt(round(pt, 2))
    pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST


_ALIGN = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
          "right": WD_ALIGN_PARAGRAPH.RIGHT, "just": WD_ALIGN_PARAGRAPH.JUSTIFY}


def _wordwrap(pPr):
    """줄을 **어절 단위**로 넘긴다. CSS 의 `word-break:keep-all` 자리다.

    ★ 값이 `1` 이다. 이름 그대로 '낱말(word) 단위로 넘긴다'는 뜻인데, 한때
    `0` 으로 두고 '낱말을 쪼개지 않는다'로 읽었다. 그래서 이 설정이 한 번도
    듣지 않았고 본문이 낱말 가운데서 갈렸다 — `집계 / 되었다`, `Lv.4` 가
    `L / v.4`, `1,143건` 이 `1,1 / 43건`. 다섯 가지를 Word 로 직접 뽑아
    대조해 정한 값이므로 짐작으로 뒤집지 않는다.
    """
    for old in pPr.findall(qn("w:wordWrap")):
        pPr.remove(old)
    _sub(pPr, "w:wordWrap", val="1")
    return pPr


def _doc_defaults(doc):
    """문서 기본 문단 서식.

    **Word 는 한글과 라틴 글자·숫자 사이에 스스로 공백을 넣는다**
    (`autoSpaceDE`·`autoSpaceDN`, 기본 켜짐). 그래서 '5억'이 '5 억', '102문항'
    이 '102 문항', '2026년 8월'이 '2026 년 8 월' 로 나갔다. 브라우저에는 없는
    규칙이라 같은 자료에서 두 산출물의 **글자가 달라진다** — 디자인이 아니라
    내용의 문제다. 스타일마다 끄면 새 스타일에서 빠지므로 문서 기본에 건다."""
    styles = doc.styles.element
    dd = styles.find(qn("w:docDefaults"))
    if dd is None:
        dd = OxmlElement("w:docDefaults")
        styles.insert(0, dd)
    pd = dd.find(qn("w:pPrDefault"))
    if pd is None:
        pd = OxmlElement("w:pPrDefault")
        dd.append(pd)
    pPr = pd.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        pd.append(pPr)
    for old in pPr.findall(qn("w:spacing")):     # 기본 뒤 간격 10pt 를 지운다
        pPr.remove(old)
    _sub(pPr, "w:kinsoku", val="1")              # 금칙 처리는 그대로 둔다
    _wordwrap(pPr)
    _sub(pPr, "w:overflowPunct", val="1")
    _sub(pPr, "w:autoSpaceDE", val="0")
    _sub(pPr, "w:autoSpaceDN", val="0")
    _sub(pPr, "w:snapToGrid", val="0")           # 줄이 문서 격자에 끌려가지 않게

    # 동아시아 언어를 한국어로 밝힌다. python-docx 기본 서식은
    # `w:lang w:eastAsia="en-US"` 다 — 교수님이 문서를 손볼 때 맞춤법 검사와
    # 조판 규칙이 한국어로 걸린다. (어절 유지는 이것이 아니라 `_wordwrap` 이
    # 맡는다 — 언어만 고쳐서는 갈림이 그대로였다.)
    rd = dd.find(qn("w:rPrDefault"))
    if rd is None:
        rd = OxmlElement("w:rPrDefault")
        dd.insert(0, rd)
    rPr = rd.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        rd.append(rPr)
    for old in rPr.findall(qn("w:lang")):
        rPr.remove(old)
    _sub(rPr, "w:lang", val="ko-KR", eastAsia="ko-KR", bidi="ar-SA")
    return pPr


def _mk_styles(doc):
    _doc_defaults(doc)
    base = doc.styles["Normal"]
    base.font.name = FONT
    base.font.size = Pt(T5)
    base.font.color.rgb = RGBColor.from_string(INK)
    _rfonts(base.element.get_or_add_rPr(), FONT)

    for name, (size, bold, color, align, line, before, after) in STYLES.items():
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = base
        st.quick_style = True
        st.font.size = Pt(size)
        st.font.bold = bold
        st.font.color.rgb = RGBColor.from_string(color)
        _rfonts(st.element.get_or_add_rPr(), FONT)
        pf = st.paragraph_format
        pf.alignment = _ALIGN[align]
        _line(pf, size * line)
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        _wordwrap(st.element.get_or_add_pPr())
    return doc


def _p(target, text="", style="본문", **kw):
    par = target.add_paragraph(style=style)
    if text:
        par.add_run(text)
    for k, v in kw.items():
        setattr(par.paragraph_format, k, v)
    return par


def _run(par, text, size=None, bold=None, color=None, shade=None,
         spacing=None, italic=None):
    r = par.add_run(text)
    if size is not None:
        r.font.size = Pt(size)
    if bold is not None:
        r.font.bold = bold
    if italic is not None:
        r.font.italic = italic
    if color is not None:
        r.font.color.rgb = RGBColor.from_string(color)
    rpr = _rPr(r)
    _rfonts(rpr, FONT)
    if shade is not None:
        _shade(rpr, shade)
    if spacing is not None:                     # letter-spacing, 1/20 pt
        _sub(rpr, "w:spacing", val=int(spacing * 20))
    return r


def _badge(par, text, size=T4, fill=ACCENT, color=WHITE):
    """주황 네모 안의 글자. 칸을 쓰지 않고 글자 배경으로 만든다 —
    표로 만들면 옆 칸의 키에 끌려 네모가 늘어난다."""
    return _run(par, " %s " % text, size=size, bold=True,
                color=color, shade=fill)


PX = 25.4 / 96.0            # CSS px → mm
SEC_BADGE = 22 * PX        # .sec-head .no{ width:22px; height:22px }
SEC_GAP = 11 * PX          # .sec-head{ gap:11px }
SEC_PAD_B = 7 * PX         # .sec-head{ padding-bottom:7px }
SEC_MAR_B = 18 * PX        # .sec-head{ margin-bottom:18px }
DIM_BADGE = 17 * PX        # .prio .dim{ width:17px; height:17px }
DIM_GAP = 7 * PX           # .prio .dim{ margin-right:7px }


def _square(cell, mm, text, size, fill=ACCENT, color=WHITE):
    """칸을 정확한 정사각형 배지로 채운다.

    **글자 배경(`_badge`)으로는 정사각형이 안 된다.** 상자 높이가 그 줄의
    높이를 따라가기 때문이다 — 19pt 제목과 한 줄에 있는 장 번호는 2.7×10.3mm
    로 길쭉해졌다(원본 PDF는 5.76×5.76mm). 폭과 높이를 함께 못 박을 수 있는
    것은 표뿐이다. 막대를 그림이 아니라 표로 만든 것과 같은 이유다."""
    _clear(cell)
    _tight(cell)
    tbl = cell.add_table(rows=1, cols=1)
    _no_borders(tbl)
    _grid(tbl, [mm])
    _cell_margins(tbl)                  # 안쪽 여백 0 — 정사각형을 지킨다
    _tbl_ind(tbl, 0)
    row = tbl.rows[0]
    _row_height(row, mm, exact=True)    # `_tight` 라 칸 여백이 0 이므로 그대로 높이다
    c = row.cells[0]
    _cell_width(c, mm)
    _tight(c)
    _shade(_tcPr(c), fill)
    c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    q = c.paragraphs[0]
    q.style = "표 본문"
    _no_space(q)
    q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if text:
        _run(q, str(text), size=size, bold=True, color=color)
    tail = cell.paragraphs[-1]
    tail.style = "표 본문"
    _no_space(tail)
    tail.paragraph_format.line_spacing = Pt(1)
    _sub(_sub(_pPr(tail), "w:rPr"), "w:sz", val="2")
    return tbl


def _label(par, text):
    """영문 구분자 — 8pt, 자간 넓게, 회색."""
    return _run(par, text.upper(), size=T6, bold=True, color=INK3, spacing=1.2)


# ── 그림 ────────────────────────────────────────────────────────────
def _png_size(raw):
    """PNG 폭·높이(px). Pillow 없이 IHDR 만 읽는다 — Pillow 는 선택 의존성이다."""
    if len(raw) < 24 or raw[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    w, h = struct.unpack(">II", raw[16:24])
    return w, h


def _decode(uri):
    if not uri:
        return None
    if uri.startswith("data:"):
        uri = uri.split(",", 1)[-1]
    try:
        return base64.b64decode(uri)
    except Exception:
        return None


def _picture(target, uri, max_mm, dpi=150):
    """차트를 얹는다. 자연 크기를 넘지 않게 하되 지면 폭을 넘지도 않게 한다."""
    raw = _decode(uri)
    if not raw:
        return None
    size = _png_size(raw)
    width = max_mm
    if size:
        natural = size[0] / dpi * 25.4
        width = min(max_mm, natural)
    par = target.add_paragraph(style="그림 판독")
    _no_space(par)
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.add_run().add_picture(io.BytesIO(raw), width=Mm(width))
    _keep(par, with_next=True)
    return par


def _chart_block(target, uri, max_mm, read=None, cap=None):
    if _picture(target, uri, max_mm) is None:
        return
    if read:
        _p(target, read, "그림 판독")
    if cap:
        _p(target, cap, "캡션")


# ── 막대 ────────────────────────────────────────────────────────────
def _bar(cell, ratio, width_mm, fill=INK, bg=RULE2, tick=False,
         height_mm=1.4):
    """칸 안에 막대 하나. 한 줄짜리 표라 칸 폭을 따라 늘고 준다.

    tick 이 켜지면 절반(약점 기준 2.50) 자리에 세로줄을 둔다 — 막대 색이 왜
    바뀌는지를 눈금이 설명한다. 0 폭 칸은 Word 가 흔들리므로 최소치를 준다."""
    ratio = max(0.0, min(1.0, float(ratio or 0)))
    half = 0.5 if tick else None
    if half is None:
        parts = [(ratio, fill), (1 - ratio, bg)]
        edge = 0
    elif ratio <= half:
        parts = [(ratio, fill), (half - ratio, bg), (1 - half, bg)]
        edge = 1
    else:
        parts = [(half, fill), (ratio - half, fill), (1 - ratio, bg)]
        edge = 0

    widths = [max(0.2, width_mm * frac) for frac, _ in parts]
    tbl = cell.add_table(rows=1, cols=len(parts))
    _no_borders(tbl)
    _grid(tbl, widths)
    row = tbl.rows[0]
    _row_height(row, height_mm, exact=True)
    for i, (frac, color) in enumerate(parts):
        c = row.cells[i]
        _cell_width(c, widths[i])
        _shade(_tcPr(c), color)
        _tight(c)
        if tick and i == edge:
            _borders(_tcPr(c), "w:tcBorders", right=(6, INK3))
        p = c.paragraphs[0]
        _no_space(p)
        p.paragraph_format.line_spacing = Pt(2)
        p.style = "표 본문"
    return tbl


def _clear(cell):
    """python-docx 가 칸마다 넣어 두는 빈 문단을 지운다."""
    for p in list(cell.paragraphs):
        p._p.getparent().remove(p._p)


def _tight(cell):
    """칸 안쪽 여백을 0으로. 막대·중첩 표가 칸에 꽉 차게 한다."""
    mar = _sub(_tcPr(cell), "w:tcMar")
    for side in ("top", "left", "bottom", "right"):
        _sub(mar, "w:" + side, w=0, type="dxa")
    return cell


def _cell_par(cell, style):
    """칸의 마지막 문단이 비어 있으면 그것을 쓴다.

    `_clear` 로 비운 뒤 문단을 더하면 병합(`merge`)이 깨진다 — python-docx 가
    합칠 때 상대 칸의 첫 블록을 보는데 그게 없어서다. 그래서 기본 빈 문단은
    남겨 두고 여기서 다시 쓴다."""
    ps = cell.paragraphs
    if ps and not ps[-1].runs and not ps[-1].text:
        ps[-1].style = style
        return ps[-1]
    return cell.add_paragraph(style=style)


def _bar_cell(cell, ratio, width_mm, **kw):
    """칸 하나를 막대로 채운다. 표 뒤에 따라붙는 빈 문단은 눌러 둔다."""
    _clear(cell)
    _tight(cell)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _bar(cell, ratio, width_mm, **kw)
    tail = cell.paragraphs[-1]
    tail.style = "표 본문"
    _no_space(tail)
    tail.paragraph_format.line_spacing = Pt(1)
    _sub(_sub(_pPr(tail), "w:rPr"), "w:sz", val="2")
    return cell


# ── 표 만들기 ───────────────────────────────────────────────────────
def _inner_table(cell, widths_mm):
    """칸 안의 표. 뒤에 따라붙는 빈 문단을 눌러 칸이 높아지지 않게 한다."""
    _clear(cell)
    _tight(cell)
    tbl = cell.add_table(rows=1, cols=len(widths_mm))
    _no_borders(tbl)
    _grid(tbl, widths_mm)
    for c, w in zip(tbl.rows[0].cells, widths_mm):
        _cell_width(c, w)
        _tight(c)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    tail = cell.paragraphs[-1]
    tail.style = "표 본문"
    _no_space(tail)
    tail.paragraph_format.line_spacing = Pt(1)
    _sub(_sub(_pPr(tail), "w:rPr"), "w:sz", val="2")
    return tbl


def _table(doc, widths_mm, header=None, style_head="표 머리"):
    tbl = doc.add_table(rows=0, cols=len(widths_mm))
    _no_borders(tbl)
    _grid(tbl, widths_mm)
    if header:
        row = tbl.add_row()
        for cell, (text, align), w in zip(row.cells, header, widths_mm):
            _cell_width(cell, w)
            p = _cell_par(cell, style_head)
            p.alignment = _ALIGN[align]
            _run(p, text, spacing=0.65)
            tcPr = _tcPr(cell)
            _shade(tcPr, CREAM)
            _borders(tcPr, "w:tcBorders", bottom=(9, INK))
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _sub(row._tr.get_or_add_trPr(), "w:tblHeader", val="1")   # 면이 넘어가면 다시 붙는다
    return tbl


def _add_row(tbl, widths_mm, last=False, shade=None, top=None, merge=None):
    """merge=(a, b) 는 칸을 합친다. **지우기 전에** 합쳐야 한다 — python-docx 는
    합칠 때 상대 칸의 첫 블록을 보므로 빈 칸을 합치면 터진다."""
    row = tbl.add_row()
    if merge:
        row.cells[merge[0]].merge(row.cells[merge[1]])
    seen = set()
    for i, cell in enumerate(row.cells):
        if id(cell._tc) in seen:
            continue
        seen.add(id(cell._tc))
        if merge and i == merge[0]:
            w = sum(widths_mm[merge[0]:merge[1] + 1])
        else:
            w = widths_mm[i]
        _cell_width(cell, w)
        tcPr = _tcPr(cell)
        if shade:
            _shade(tcPr, shade)
        sides = {"bottom": (15, INK) if last else (6, RULE2)}
        if top:
            sides["top"] = top
        _borders(tcPr, "w:tcBorders", **sides)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    return row


def _cell_text(cell, text, style="표 본문", align="left", **kw):
    p = _cell_par(cell, style)
    p.alignment = _ALIGN[align]
    if text:
        _run(p, str(text), **kw)
    return p


# ── 지면 구성 ───────────────────────────────────────────────────────
def _cover(doc, ctx):
    """주황·크림 컬러블록 2단. 지면 가장자리까지 나가므로 여백이 다르다."""
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin = sec.right_margin = Mm(COVER_PAD_X)
    sec.top_margin = Mm(6)
    sec.bottom_margin = Mm(6)

    def block(fill, height):
        tbl = doc.add_table(rows=1, cols=1)
        _no_borders(tbl)
        _fixed(tbl, [COVER_BLOCK_W])
        _tbl_ind(tbl, COVER_INSET_X)     # 아래 tcMar 왼쪽과 같은 값이어야 한다
        row = tbl.rows[0]
        # **Word 의 `trHeight atLeast` 는 칸 안쪽 여백을 뺀 높이다.** 91.7mm 를
        # 그대로 주면 위 여백 6.3mm 만큼 블록이 커진다(실측 97.7mm). CSS 쪽은
        # border-box 라 padding 이 높이 안에 든다 — 그 차이를 여기서 뺀다.
        _row_height(row, height - COVER_INSET_T)
        cell = row.cells[0]
        _clear(cell)
        tcPr = _tcPr(cell)
        _shade(tcPr, fill)
        mar = _sub(tcPr, "w:tcMar")
        for side, mm in (("top", COVER_INSET_T), ("left", COVER_INSET_X),
                         ("bottom", 0.0), ("right", COVER_INSET_X)):
            _sub(mar, "w:" + side, w=int(mm * 56.6929), type="dxa")
        return cell

    top = block(ACCENT, COVER_BLOCK_H)
    p = top.add_paragraph(style="표지 라벨")
    _no_space(p)
    _run(p, "소상공인 브랜드 진단", spacing=1.5)
    p = top.add_paragraph(style="표지 이름")
    p.paragraph_format.space_before = Pt(10)
    _run(p, ctx["name"])

    _spacer(doc, COVER_GAP)

    bot = block(CREAM, COVER_BLOCK_H)
    p = bot.add_paragraph(style="표지 제목")
    _no_space(p)
    _run(p, "브랜드 진단 보고서")
    p = bot.add_paragraph(style="표지 값")
    p.paragraph_format.space_before = Pt(11)
    _run(p, "1회차 사전진단", size=11)
    p = bot.add_paragraph(style="표지 라벨")
    p.paragraph_format.space_before = Pt(7)
    _run(p, "BRAND DIAGNOSIS REPORT", color=INK2, spacing=1.5)

    # 하단 메타 3단
    score = ctx["score"]
    facts = [("종합 성숙단계", "Lv.%s %s" % (score["maturity"]["level"],
                                        score["maturity"]["name"]), None),
             ("종합 성숙도", _sc(score["overall"]["avg"]), " / 5.00"),
             ("코칭 초점", score["maturity"]["focus_area_name"], None)]
    _spacer(doc, COVER_FACTS_GAP)
    # `.cover .facts{ grid-template-columns:repeat(3,1fr); gap:0 10mm }` —
    # 빈 열로 사이를 띄운다. 균등 3분할로 두면 셋째 단이 6.6mm 왼쪽에 선다.
    gap_w = 10.0
    col_w = (COVER_BLOCK_W - COVER_INSET_X - gap_w * 2) / 3
    tbl = doc.add_table(rows=1, cols=5)
    _no_borders(tbl)
    _fixed(tbl, [col_w, gap_w, col_w, gap_w, col_w])
    _tbl_ind(tbl, COVER_INSET_X)
    for cell in tbl.rows[0].cells[1::2]:
        _clear(cell)
        _cell_par(cell, "판권")
    for cell, (k, v, unit) in zip(tbl.rows[0].cells[0::2], facts):
        _clear(cell)
        p = cell.add_paragraph(style="표지 라벨")
        _no_space(p)
        _run(p, k, size=8, color=INK3, spacing=1.1)
        p = cell.add_paragraph(style="표지 값")
        _run(p, v)
        if unit:
            _run(p, unit, size=9, bold=True, color=INK3)

    p = _p(doc, "", "각주")
    p.paragraph_format.left_indent = Mm(COVER_INSET_X)
    p.paragraph_format.space_before = Mm(COVER_ISSUED_GAP)
    _run(p, "진단 도구 : " + " · ".join(ctx["tools"]), size=8.5, color=INK3)
    p.add_run().add_break()
    _run(p, "발행 " + ctx["issued"], size=8.5, color=INK3)


def _body_section(doc, footer_label, numbered):
    """새 Word 구역. 표지·목차·본문이 여백과 쪽번호가 달라 구역을 나눈다."""
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin = sec.right_margin = Mm(MARGIN_X)
    sec.top_margin = Mm(18)
    sec.bottom_margin = Mm(15)
    sec.footer_distance = Mm(10)
    sec.footer.is_linked_to_previous = False
    if numbered:
        _sub(sec._sectPr, "w:pgNumType", start="1")
        p = sec.footer.paragraphs[0]
        p.style = doc.styles["판권"]
        _no_space(p)
        p.paragraph_format.tab_stops.add_tab_stop(
            Mm(CONTENT_W), WD_TAB_ALIGNMENT.RIGHT)
        _run(p, footer_label, size=8, color=INK3)
        p.add_run("\t")
        for r in _field(p, " PAGE "):
            r.font.size = Pt(8)
            r.font.color.rgb = RGBColor.from_string(INK3)
    else:
        for p in list(sec.footer.paragraphs):
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
    return sec


def _toc(doc, ctx):
    pages = ctx.get("toc_pages") or {}
    p = _p(doc, "", "섹션 제목")
    p.paragraph_format.tab_stops.add_tab_stop(
        Mm(CONTENT_W), WD_TAB_ALIGNMENT.RIGHT)
    _run(p, "목차")
    p.add_run("\t")
    _label(p, "Contents")
    _borders(_pPr(p), "w:pBdr", bottom=(15, INK))
    p.paragraph_format.space_after = Pt(4)

    for key, sec in ctx["sections"].items():
        row = _p(doc, "", "목차 행")
        tabs = row.paragraph_format.tab_stops
        tabs.add_tab_stop(Mm(10))
        tabs.add_tab_stop(Mm(CONTENT_W), WD_TAB_ALIGNMENT.RIGHT)
        _run(row, "%02d" % sec["no"], size=T4, bold=True, color=ACCENT)
        row.add_run("\t")
        _run(row, sec["title"], size=T2, bold=True)
        _run(row, "   ")
        _label(row, sec["en"])
        row.add_run("\t")
        # 갱신 전에 보이는 값 = PDF 에서 잰 쪽수. 없으면(PDF 미생성) 빈칸으로
        # 두어 **틀린 숫자를 싣지 않는다** — 한때 장 번호를 넣어 두어
        # 목차가 1~8쪽으로 보였다.
        cached = str(pages.get(key, "")) or " "
        for r in _field(row, " PAGEREF %s \\h " % _anchor(key), cached):
            r.font.size = Pt(T3)
            r.font.bold = True
            r.font.color.rgb = RGBColor.from_string(INK2)
        _borders(_pPr(row), "w:pBdr", bottom=(6, RULE2))


def _anchor(key):
    return "sec_" + re.sub(r"[^a-zA-Z0-9_]", "", key)


def _sec_head(doc, key, sec, first=False):
    """장 머리 — 주황 번호 배지 + 제목 + 영문. 장은 새 쪽 맨 위에서 시작한다.

    **표로 짠다.** 배지가 정사각형이어야 하는데(`_square` 참조) 글자 배경으로는
    안 되기 때문이다. 쪽 나눔은 표에 걸 수 없어 앞에 높이 없는 빈 문단을 둔다."""
    if not first:
        brk = _spacer(doc, 0)
        _sub(_pPr(brk), "w:pageBreakBefore", val="1")

    title_w = CONTENT_W - SEC_BADGE - SEC_GAP
    tbl = doc.add_table(rows=1, cols=3)
    _no_borders(tbl)
    _fixed(tbl, [SEC_BADGE, SEC_GAP, title_w])
    _cell_margins(tbl, bottom=SEC_PAD_B)     # .sec-head{ padding-bottom:7px }
    _tbl_ind(tbl, 0)
    _cant_split(tbl)
    row = tbl.rows[0]
    for c in row.cells:
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _borders(_tcPr(c), "w:tcBorders", bottom=(15, INK))
    _clear(row.cells[1])
    _cell_par(row.cells[1], "판권")

    _square(row.cells[0], SEC_BADGE, str(sec["no"]), T3)

    cell = row.cells[2]
    _clear(cell)
    p = _cell_par(cell, "섹션 제목")
    _no_space(p)
    p.paragraph_format.tab_stops.add_tab_stop(
        Mm(title_w), WD_TAB_ALIGNMENT.RIGHT)
    _run(p, sec["title"], size=T1, bold=True)
    p.add_run("\t")
    _label(p, sec["en"])
    _keep(p, with_next=True)
    _bookmark(p, _anchor(key))
    _spacer(doc, SEC_MAR_B)                  # .sec-head{ margin-bottom:18px }
    return p


def _block_title(doc, text):
    p = _p(doc, "", "블록 제목")
    _run(p, text)
    _borders(_pPr(p), "w:pBdr", bottom=(6, RULE))
    _keep(p, with_next=True)
    return p


def _sc(v):
    return "" if v is None else "%.2f" % float(v)


# ── 1. 종합 요약 ────────────────────────────────────────────────────
FIG_PAD_X = 4.2             # 크림 수치 칸 안쪽 좌우 여백 = 그 표의 tblInd


def _figures(doc, cells, widths):
    """크림 배경의 수치 요약 칸. cells 는 (라벨, 그리는 함수) 목록."""
    tbl = doc.add_table(rows=1, cols=len(cells))
    _no_borders(tbl)
    _fixed(tbl, widths)
    _tbl_ind(tbl, FIG_PAD_X)         # 아래 tcMar 왼쪽과 같은 값이어야 한다
    row = tbl.rows[0]
    for i, (cell, (label, draw)) in enumerate(zip(row.cells, cells)):
        tcPr = _tcPr(cell)
        if i:
            _borders(tcPr, "w:tcBorders", left=(6, CREAM_RULE))
        _shade(tcPr, CREAM)
        mar = _sub(tcPr, "w:tcMar")
        for side, mm in (("top", 3.4), ("left", FIG_PAD_X), ("bottom", 3.7),
                         ("right", FIG_PAD_X)):
            _sub(mar, "w:" + side, w=int(mm * 56.6929), type="dxa")
        p = _cell_par(cell, "수치 라벨")
        _no_space(p)
        _run(p, label)
        draw(cell, widths[i] - 8.4)
    return tbl


def _summary(doc, ctx):
    score, narr = ctx["score"], ctx["narr"]
    ov, mat = score["overall"], score["maturity"]

    def big(cell, width):
        p = cell.add_paragraph(style="수치 값")
        _run(p, _sc(ov["avg"]))
        _run(p, "/ 5.00", size=11, bold=True, color=INK2)
        n = ("102문항 중 %s문항 응답" % ov["n"]) if ov["n"] < 102 else "102문항"
        _p(cell, "%s · %s / %s점" % (n, ov["total"], ov["max"]), "수치 부연")

    def stage(cell, width):
        p = cell.add_paragraph(style="수치 값")
        _run(p, "Lv.%s" % mat["level"])
        _run(p, " " + mat["name"], size=15, bold=True)
        p = cell.add_paragraph(style="수치 부연")
        _badge(p, "코칭 초점 · " + mat["focus_area_name"], size=8)

    def areas(cell, width):
        # `.ar{ display:flex; gap:9px }` · `.an{ width:30px }`
        # `.av{ width:34px; font-size:13pt }` · `.ab{ flex:1; height:5px }`
        # 사이 간격은 빈 열이 맡는다. 폭을 다 더해도 칸 안폭을 넘지 않아야
        # 막대가 크림 칸 밖으로 나가지 않는다.
        # `.av{ width:34px }` 은 9.0mm 인데 13pt `5.00` 은 10.2mm 다. 브라우저는
        # 넘쳐도 그냥 그리지만 **Word 는 줄을 바꾼다** — `3.2/0` 으로 갈렸다.
        # 그래서 CSS 폭이 아니라 폰트에서 잰 폭으로 잡는다.
        an_w, av_w, gap_w = 7.94, 10.8, 2.38
        cols = [an_w, gap_w, av_w, gap_w, width - an_w - av_w - gap_w * 2]
        inner = cell.add_table(rows=0, cols=5)
        _no_borders(inner)
        _grid(inner, cols)
        for k in ("I", "II", "III"):
            a = score["areas"][k]
            r = inner.add_row()
            _row_height(r, 9.6)              # 13pt 글줄 + .ar{ margin-top:7px }
            for c, cw in zip(r.cells, cols):
                _cell_width(c, cw)
                _tight(c)
            _cell_text(r.cells[0], a["name"].replace("브랜드 ", ""),
                       "표 본문 작게", size=T5, color=INK2)
            _sub(_tcPr(r.cells[2]), "w:noWrap")     # 넘치더라도 줄은 바꾸지 않는다
            _cell_text(r.cells[2], _sc(a["avg"]), "표 본문", align="right",
                       size=13, bold=True)
            _bar_cell(r.cells[4], (a["avg"] or 0) / 5, cols[4],
                      fill=INK, bg=BAR_BG, height_mm=1.32)
        tail = cell.paragraphs[-1]
        _no_space(tail)
        tail.paragraph_format.line_spacing = Pt(1)
        _sub(_sub(_pPr(tail), "w:rPr"), "w:sz", val="2")

    _figures(doc, [("종합 성숙도", big), ("성숙단계", stage),
                   ("영역별 평균", areas)],
             [55.0, 55.0, 74.0])
    _spacer(doc, 5.29)                      # .figures{ margin-bottom:20px }

    es = narr.get("executive_summary") or {}
    if isinstance(es, dict):
        kind = (narr.get("context_analysis") or {}).get("kind")
        rows = [("핵심 진단", es.get("headline")),
                ("강점", es.get("strengths")),
                ("핵심 보완점", es.get("gaps")),
                ("시장 기회" if kind == "market" else "사업 여건",
                 es.get("opportunity"))]
        for label, body in rows:
            if not body:
                continue
            p = _p(doc, label, "소제목")
            _keep(p, with_next=True)
            _p(doc, body, "본문 상세")
        acts = es.get("actions") or []
        if acts:
            p = _p(doc, "우선 실행과제", "소제목")
            _keep(p, with_next=True)
            for i, a in enumerate(acts):
                q = _p(doc, "", "본문 상세")
                # `.brief .acts li{ padding-left:19px; text-indent:-19px }`
                q.paragraph_format.left_indent = Mm(5.03)
                q.paragraph_format.first_line_indent = Mm(-5.03)
                _run(q, "①②③④⑤"[i] if i < 5 else "·")
                _run(q, "  " + a)
    elif es:
        for para in str(es).split("\n\n"):
            _p(doc, para, "리드")

    if ctx.get("part1"):
        _block_title(doc, "업체 개요")
        widths = [33.1, 58.9, 33.1, 58.9]
        tbl = _table(doc, widths)
        _borders(tbl._tbl.tblPr, "w:tblBorders", top=(9, INK))
        _cell_margins(tbl, top=2.12, bottom=2.12)   # .spec{ padding:8px 0 }
        _tbl_ind(tbl, 0)
        fields = list(ctx["part1"])
        if len(fields) % 2:
            fields.append({"label": "", "value": "", "wrap": False})
        for i in range(0, len(fields), 2):
            pair = fields[i:i + 2]
            last = i + 2 >= len(fields)
            row = _add_row(tbl, widths, last=last)
            for j, f in enumerate(pair):
                _cell_text(row.cells[j * 2], f["label"], "표 본문",
                           size=9, color=INK2)
                _cell_text(row.cells[j * 2 + 1], f["value"], "표 본문", size=9)


# ── 상권 / 사업 환경 ────────────────────────────────────────────────
def _context(doc, ctx):
    ca = ctx["narr"].get("context_analysis") or {}
    p = _p(doc, ca.get("headline", ""), "판정 한 줄")
    _keep(p, with_next=True)
    market = (ctx.get("charts") or {}).get("market") or {}
    for key in ("age", "time"):
        if market.get(key):
            cap = ("연령대별" if key == "age" else "시간대별")
            _chart_block(doc, market[key], CONTENT_W,
                         read=market.get(key + "_read"),
                         cap="%s 구성비(%%)%s" % (cap, market.get("region_note", "")))
    if ca.get("points"):
        for pt in ca["points"]:
            q = _p(doc, pt.get("title", ""), "소제목")
            _keep(q, with_next=True)
            _p(doc, pt.get("body", ""), "본문 상세")
    elif ca.get("detail"):
        for para in ca["detail"].split("\n\n"):
            _p(doc, para, "본문 상세")


# ── 브랜드 자산 ─────────────────────────────────────────────────────
def _assets(doc, ctx):
    av = ctx["av"]
    p = _p(doc, av.get("verdict", ""), "판정 한 줄")
    _keep(p, with_next=True)

    def owned(cell, width):
        q = cell.add_paragraph(style="수치 값")
        _run(q, str(av["n_owned"]))
        _run(q, "/ %s종" % av["n"], size=11, bold=True, color=INK2)
        _p(cell, "설문 PART2 자기응답 기준", "수치 부연")

    def usage(cell, width):
        q = cell.add_paragraph(style="수치 값")
        if av.get("avg"):
            _run(q, _sc(av["avg"]))
            _run(q, "/ 5.00", size=11, bold=True, color=INK2)
        else:
            _run(q, "–")
        _p(cell, "보유한 자산을 실제로 쓰고 있는 정도", "수치 부연")

    _figures(doc, [("보유 자산", owned), ("평균 활용도", usage)], [92.0, 92.0])

    if av.get("owned"):
        _block_title(doc, "보유 자산별 활용도")
        widths = [103.0, 81.0]
        tbl = _table(doc, widths,
                     header=[("브랜드 자산", "left"), ("활용도 (5점)", "left")])
        for i, a in enumerate(av["owned"]):
            row = _add_row(tbl, widths, last=(i == len(av["owned"]) - 1))
            _cell_text(row.cells[0], a["asset"])
            cell = row.cells[1]
            if a.get("usage"):
                inner = _inner_table(cell, [widths[1] - 20.0, 16.0])
                r = inner.rows[0]
                _bar_cell(r.cells[0], a["usage"] / 5, widths[1] - 20.0)
                _cell_text(r.cells[1], _sc(a["usage"]), "표 본문",
                           align="right", size=T3, bold=True)
            else:
                _cell_text(cell, "–", "표 본문", color=INK3)

    if av.get("missing"):
        _block_title(doc, "아직 마련되지 않은 자산 · %d종" % len(av["missing"]))
        names = [a["asset"] for a in av["missing"]]
        half = (len(names) + 1) // 2
        cols = [names[:half], names[half:]]
        ms_gap = 8.47                       # .missing{ column-gap:32px }
        ms_col = (CONTENT_W - ms_gap) / 2
        tbl = doc.add_table(rows=1, cols=3)
        _no_borders(tbl)
        _fixed(tbl, [ms_col, ms_gap, ms_col])
        _tight(tbl.rows[0].cells[1])
        for cell, items in zip(tbl.rows[0].cells[0::2], cols):
            _clear(cell)
            _tight(cell)
            for it in items:
                q = cell.add_paragraph(style="목록")
                q.paragraph_format.left_indent = Mm(4.23)      # .missing
                q.paragraph_format.first_line_indent = Mm(-4.23)
                _run(q, "· ", color=RULE)
                _run(q, it, color=INK2)
        _p(doc, "이후 코칭에서 우선 구축 대상으로 검토한다.", "각주")


# ── 정량 진단 ───────────────────────────────────────────────────────
DIM_PAD_X = 2.1            # .dimtbl 의 좌우 padding 8px
DIM_ROW_H = 7.4            # .dimtbl 의 height 28px


def _quant(doc, ctx):
    score, charts, reads = ctx["score"], ctx["charts"], ctx["reads"]
    _chart_block(doc, charts.get("area_bar"), CONTENT_W * 0.76,
                 read=reads.get("area"), cap="3대 영역 평균 (5.00 만점)")

    _block_title(doc, "차원별 성숙도 · 17개 차원")
    rw_gap = 10.58                          # .radar-wrap{ gap:40px }
    rw_l = (CONTENT_W - rw_gap) / 2.15      # 1fr
    tbl = doc.add_table(rows=1, cols=3)
    _no_borders(tbl)
    _fixed(tbl, [rw_l, rw_gap, CONTENT_W - rw_gap - rw_l])
    left, mid, right = tbl.rows[0].cells
    _tight(left)
    _tight(mid)
    _tight(right)
    _clear(left)
    _clear(right)
    left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    for grp in ctx["area_rows"]:
        for d in grp["dims"]:
            q = left.add_paragraph(style="표 본문 작게")
            _no_space(q)
            _line(q.paragraph_format, 8.5 * 1.68)              # .radar-key
            q.paragraph_format.tab_stops.add_tab_stop(Mm(5))
            _run(q, d["code"], size=8.5, bold=True, color=INK)
            q.add_run("\t")
            _run(q, d["name"], size=8.5, color=INK2)
    _picture(right, charts.get("radar"), 92.7)
    _p(doc, reads.get("radar", ""), "그림 판독")
    _p(doc, "점선 = 전체 평균 " + _sc(score["overall"]["avg"]), "캡션")

    _block_title(doc, "차원별 점수")
    widths = [95.7, 16.6, 20.2, 51.5]
    tbl = _table(doc, widths, header=[("차원", "left"), ("합계", "right"),
                                      ("평균", "right"), ("수준", "left")])
    # 이 표만 CSS 가 다르다 — `.dimtbl th,td{ height:28px; padding:0 8px }`.
    # 위아래 여백 대신 행 높이로 잡는다. 20행이라 행마다 2mm 씩 어긋나면
    # 한 쪽이 통째로 밀린다.
    _cell_margins(tbl, left=DIM_PAD_X, right=DIM_PAD_X)
    _tbl_ind(tbl, DIM_PAD_X)
    _row_height(tbl.rows[0], DIM_ROW_H)
    groups = ctx["area_rows"]
    for gi, grp in enumerate(groups):
        area = grp["area"]
        row = _add_row(tbl, widths, shade=TINT, top=(9, INK), merge=(0, 1))
        _row_height(row, DIM_ROW_H)
        p = _cell_par(row.cells[0], "표 본문")
        _run(p, "%s. %s" % (area["no"], area["name"]), size=T4, bold=True)
        _run(p, "   " + area.get("desc", ""), size=T5, color=INK2)
        _cell_text(row.cells[2], _sc(area["avg"]), "표 본문", align="right",
                   size=T4, bold=True)
        for i, d in enumerate(grp["dims"]):
            last = (gi == len(groups) - 1) and (i == len(grp["dims"]) - 1)
            row = _add_row(tbl, widths, last=last)
            _row_height(row, DIM_ROW_H)
            _cell_text(row.cells[0], "%s. %s" % (d["code"], d["name"]))
            tot = str(d["total"])
            p = _cell_text(row.cells[1], "", "표 본문", align="right")
            _run(p, tot, color=INK3)
            if d.get("n") and d["n"] < 6:
                _run(p, "/%s" % (d["n"] * 5), size=T5, color=INK3)
            _cell_text(row.cells[2], _sc(d["avg"]), "표 본문", align="right",
                       bold=True)
            bw = widths[3] - 14.0
            inner = _inner_table(row.cells[3], [bw, 12.0])
            r = inner.rows[0]
            weak = d.get("grade") == "약점"
            _bar_cell(r.cells[0], (d["avg"] or 0) / 5, bw,
                      fill=ACCENT if weak else INK, tick=True)
            grade = d.get("grade")
            if grade and grade != "보통":
                _cell_text(r.cells[1], grade, "표 본문", size=T4, bold=True,
                           color=ACCENT if weak else INK)
            else:
                _cell_text(r.cells[1], "", "표 본문")

    _p(doc, "차원별 6문항 · 30점 만점. 막대 위 눈금은 약점 기준 2.50이며, "
            "눈금에 미치지 못하는 차원은 주황 막대로 구분한다. 강점은 4.00 이상이다.",
       "각주")

    _block_title(doc, "우선 개선영역")
    for i, p_item in enumerate(ctx["narr"].get("priority_improvements") or []):
        tbl = doc.add_table(rows=1, cols=3)
        _no_borders(tbl)
        pr_n, pr_gap = 11.11, 3.70
        body_w = CONTENT_W - pr_n - pr_gap
        _fixed(tbl, [pr_n, pr_gap, body_w])
        num, mid, body = tbl.rows[0].cells
        _tight(mid)
        _clear(num)
        _clear(body)
        _tight(num)
        _tight(body)
        q = num.add_paragraph(style="수치 값")
        _no_space(q)
        _run(q, "%02d" % (i + 1), size=22, bold=True, color=CREAM)
        dim = p_item.get("dim") or ""
        if dim:
            head = _inner_table(body, [DIM_BADGE, DIM_GAP,
                                       body_w - DIM_BADGE - DIM_GAP])
            _square(head.rows[0].cells[0], DIM_BADGE, dim, 8.5)
            _clear(head.rows[0].cells[1])
            _cell_par(head.rows[0].cells[1], "판권")
            q = _cell_par(head.rows[0].cells[2], "소제목")
        else:
            q = body.add_paragraph(style="소제목")
        _no_space(q)
        _run(q, p_item.get("title", ""), size=T3, bold=True)
        for label, key in (("진단", "why"), ("실행 제언", "action")):
            if not p_item.get(key):
                continue
            _p(body, label, "항목 라벨")
            _p(body, p_item[key], "본문 상세")
        _cant_split(tbl)
        _spacer(doc, 4.76)              # .prio{ margin-bottom:18px }


# ── 성숙단계 판정 ───────────────────────────────────────────────────
def _maturity(doc, ctx):
    score, narr = ctx["score"], ctx["narr"]
    p = _p(doc, "", "본문")
    _run(p, "브랜드 성숙은 ")
    _run(p, "전략(Ⅰ) → 생성(Ⅱ) → 실행(Ⅲ)", bold=True)
    _run(p, " 순으로 축적된다는 전제하에, 가장 기초가 되는 취약 영역이 현재 "
            "단계를 결정한다. ")
    _run(p, ctx["name"], bold=True)
    _run(p, _eun(ctx["name"]) + " ")
    _run(p, "Lv.%s %s" % (score["maturity"]["level"], score["maturity"]["name"]),
         bold=True)
    _run(p, " 단계에 해당한다.")

    widths = [35.0, 29.4, 73.6, 46.0]
    tbl = _table(doc, widths, header=[("단계", "left"), ("취약·초점 영역", "left"),
                                      ("브랜드 인식 수준", "left"),
                                      ("코칭 초점", "left")])
    rows = ctx["maturity_table"]
    for i, m in enumerate(rows):
        cur = m.get("current")
        row = _add_row(tbl, widths, last=(i == len(rows) - 1),
                       shade=TINT if cur else None)
        if cur:
            _borders(_tcPr(row.cells[0]), "w:tcBorders",
                     left=(18, ACCENT), bottom=(6, RULE2))
        _cell_text(row.cells[0], "Lv.%s %s%s" % (m["level"], m["name"],
                                                 " ◀ 현재" if cur else ""),
                   "표 본문", bold=bool(cur))
        for j, key in enumerate(("focus", "awareness", "coaching"), start=1):
            _cell_text(row.cells[j], m.get(key, ""), "표 본문", bold=bool(cur))

    om = narr.get("overall_maturity") or {}
    if om.get("headline"):
        p = _p(doc, om["headline"], "소제목")
        _keep(p, with_next=True)
        for para in (om.get("detail") or "").split("\n\n"):
            if para:
                _p(doc, para, "본문 상세")


# ── 정성 진단 ───────────────────────────────────────────────────────
SW_GAP = 5.29              # .sw{ gap:20px }
SW_COL = (CONTENT_W - SW_GAP) / 2
Q_GAP = 6.35               # .quotes{ gap:16px 24px } — 열 사이
Q_ROW_GAP = 4.23           # 같은 곳의 행 사이
Q_COL = (CONTENT_W - Q_GAP) / 2


def _qual(doc, ctx):
    score, narr = ctx["score"], ctx["narr"]
    for k in ("I", "II", "III"):
        area = score["areas"][k]
        aa = (narr.get("area_analysis") or {}).get(k) or {}
        p = _p(doc, "", "블록 제목")
        p.paragraph_format.tab_stops.add_tab_stop(
            Mm(CONTENT_W), WD_TAB_ALIGNMENT.RIGHT)
        _run(p, "%s. %s" % (area["no"], area["name"]), size=T2, bold=True)
        p.add_run("\t")
        _run(p, _sc(area["avg"]), size=T3, bold=True)
        _borders(_pPr(p), "w:pBdr", bottom=(6, RULE))
        _keep(p, with_next=True)
        if aa.get("headline"):
            q = _p(doc, aa["headline"], "소제목")
            q.paragraph_format.space_before = Pt(4)
            _keep(q, with_next=True)
        if aa.get("summary"):
            # CSS 의 `.area-item{ page-break-inside:avoid }` 자리. 요약을 강점·보완점
            # 표에 붙이고 그 행을 쪼개지 않아야 영역 하나가 두 쪽에 갈리지 않는다
            # — 없으면 머리·요약만 앞 쪽에 남고 강점·보완점이 넘어갔다(업체35 Ⅲ).
            _keep(_p(doc, aa["summary"], "본문 상세"), with_next=True)

        tbl = doc.add_table(rows=1, cols=3)
        _no_borders(tbl)
        _fixed(tbl, [SW_COL, SW_GAP, SW_COL])
        _cant_split(tbl)
        _tight(tbl.rows[0].cells[1])
        for cell, (label, items, color) in zip(
                tbl.rows[0].cells[0::2],
                [("강점", aa.get("strengths") or [], INK),
                 ("보완점", aa.get("weaknesses") or [], ACCENT)]):
            _clear(cell)
            _tight(cell)
            q = cell.add_paragraph(style="소제목")
            _no_space(q)
            _run(q, label, color=color)
            _borders(_pPr(q), "w:pBdr", bottom=(9, color))
            q.paragraph_format.space_after = Pt(5)
            for it in items:
                r = cell.add_paragraph(style="목록")
                r.paragraph_format.left_indent = Mm(3.44)      # ul.tight
                r.paragraph_format.first_line_indent = Mm(-3.44)
                _run(r, "· ", color=INK3 if color == INK else ACCENT)
                _run(r, it)
        _p(doc, "", "본문 좁게").paragraph_format.space_after = Pt(9)

    if ctx.get("gap_rows"):
        # 제목의 차원 수는 report.html.j2 의 `gap_rows|length` 와 같은 값이다.
        # `rows` 는 아래에서 할당되므로 여기서는 ctx 를 직접 센다.
        _block_title(doc, f"정량–정성 Gap 매트릭스 · {len(ctx['gap_rows'])}개 차원")
        _p(doc, "설문 점수와 인터뷰에서 관찰된 실제 수준을 비교해 반영 "
                "우선순위를 도출한다.", "각주")
        widths = [16.6, 35.0, 12.9, 12.9, 23.9, 82.7]
        tbl = _table(doc, widths,
                     header=[("우선순위", "left"), ("차원", "left"),
                             ("설문", "right"), ("관찰", "right"),
                             ("Gap 유형", "left"), ("해석", "left")])
        rows = ctx["gap_rows"]
        for i, g in enumerate(rows):
            row = _add_row(tbl, widths, last=(i == len(rows) - 1))
            _cell_text(row.cells[0], g["priority"], "표 본문",
                       bold=(g["priority"] == "높음"))
            _cell_text(row.cells[1], "%s. %s" % (g["dim"], g["dim_name"]))
            _cell_text(row.cells[2], _sc(g["score"]), "표 본문", align="right")
            _cell_text(row.cells[3], g["observed"], "표 본문", align="right",
                       bold=(g["observed"] == "하"),
                       color=ACCENT if g["observed"] == "하" else INK)
            _cell_text(row.cells[4], g["gap_type"])
            _cell_text(row.cells[5], g["interpretation"])
        # CSS 의 `.gaptbl tr{ page-break-inside:avoid }` 자리. 해석 칸이 길어
        # 행 높이가 커서 쪽 경계에 잘 걸린다 — 없으면 한 차원이 두 쪽으로
        # 쪼개져 앞쪽에 점수·판정만, 뒤쪽에 해석 꼬리만 남는다(업체18 J 차원).
        _cant_split(tbl)

    keymap = [("1-1", "창업 계기"), ("4-1", "핵심 강점"),
              ("4-3", "기억에 남는 반응"), ("3-2", "핵심 타겟 고객"),
              ("2-4", "3년 후 목표"), ("5-2", "가장 큰 어려움")]
    responses = (ctx.get("interview") or {}).get("responses") or {}
    picks = [(lab, responses[q]["answer"]) for q, lab in keymap
             if responses.get(q, {}).get("answer")]
    if picks:
        _block_title(doc, "인터뷰 핵심 응답")
        tbl = doc.add_table(rows=0, cols=3)
        _no_borders(tbl)
        _grid(tbl, [Q_COL, Q_GAP, Q_COL])
        for i in range(0, len(picks), 2):
            pair = picks[i:i + 2]
            row = tbl.add_row()
            for c, w in zip(row.cells, (Q_COL, Q_GAP, Q_COL)):
                _cell_width(c, w)
                _tight(c)
            for cell, item in zip(row.cells[0::2], pair):
                _clear(cell)
                _tight(cell)
                q = cell.add_paragraph(style="항목 라벨")
                _no_space(q)
                _run(q, item[0])
                _borders(_pPr(q), "w:pBdr", bottom=(6, RULE))
                q.paragraph_format.space_after = Pt(4)
                body = _truncate(item[1], 165)
                r = cell.add_paragraph(style="인용")
                _run(r, "“", size=14, bold=True, color=RULE)
                _run(r, body)
                r.paragraph_format.space_after = Mm(Q_ROW_GAP)
        # CSS 의 `.quote{ page-break-inside:avoid }` 자리 — 인용 한 쌍이 한 행이다.
        _cant_split(tbl)


def _truncate(text, n):
    text = (text or "").strip()
    if len(text) <= n:
        return text
    cut = text[:n]
    sp = cut.rfind(" ")
    if sp > n * 0.6:
        cut = cut[:sp]
    return cut.rstrip() + "…"


# ── 고객여정 ────────────────────────────────────────────────────────
def _journey(doc, ctx):
    for block in ctx.get("journey_blocks") or []:
        ins, chart = block.get("ins") or {}, block.get("chart")
        p = _p(doc, "", "블록 제목")
        _run(p, ins.get("journey", "고객여정"))
        _borders(_pPr(p), "w:pBdr", bottom=(6, RULE))
        _keep(p, with_next=True)
        if chart and chart.get("img"):
            _picture(doc, chart["img"], CONTENT_W * 0.74)
            _p(doc, chart.get("read", ""), "그림 판독")
            _p(doc, chart.get("steps", ""), "캡션")
        elif chart and chart.get("stages"):
            widths = [20.2, 54.6, 54.6, 54.6]
            tbl = _table(doc, widths,
                         header=[("구간", "left"), ("고객 행동", "left"),
                                 ("접점", "left"), ("불편 · 격차", "left")],
                         style_head="표 본문 작게")
            stages = chart["stages"]
            for i, st in enumerate(stages):
                row = _add_row(tbl, widths, last=(i == len(stages) - 1))
                _cell_text(row.cells[0], st.get("phase") or (i + 1),
                           "표 본문 작게", bold=True, color=INK)
                for j, key in enumerate(("action", "touchpoint", "pain"),
                                        start=1):
                    _cell_multiline(row.cells[j], st.get(key) or "")
        for label, key in (("감정 흐름", "low_points"),
                           ("불편 · 격차", "pains"),
                           ("개선 제언", "recommendation")):
            if ins.get(key):
                _p(doc, label, "항목 라벨")
                _p(doc, ins[key], "본문 상세")
        _p(doc, "", "본문 좁게").paragraph_format.space_after = Pt(8)


def _cell_multiline(cell, text):
    p = cell.add_paragraph(style="표 본문 작게")
    for i, line in enumerate(str(text).split("\n")):
        if i:
            p.add_run().add_break()
        _run(p, line)
    return p


# ── 종합 제언 ───────────────────────────────────────────────────────
def _closing(doc, ctx):
    closing = ctx["narr"].get("closing")
    if isinstance(closing, str):
        for para in closing.split("\n\n"):
            if para:
                _p(doc, para, "리드")
    else:
        for pt in closing or []:
            p = _p(doc, pt.get("title", ""), "소제목")
            _keep(p, with_next=True)
            _p(doc, pt.get("body", ""), "본문 상세")

    p = _p(doc, "", "판권")
    p.paragraph_format.space_before = Pt(24)
    _borders(_pPr(p), "w:pBdr", top=(12, INK))
    _run(p, "소상공인 브랜드 진단 보고서 — %s · 발행 %s"
         % (ctx["name"], ctx["issued"]), size=8, color=INK3)
    p.add_run().add_break()
    _run(p, "본 보고서는 1회차 사전진단(%s) 응답을 종합해 작성되었다."
         % " · ".join(ctx["tools"]), size=8, color=INK3)


# ── 폰트 심기 ───────────────────────────────────────────────────────
# ECMA-376 §17.8 — 첫 32바이트를 GUID 로 뒤집어 XOR 한 .odttf 를 넣는다.
# 실패해도 문서는 열린다. 그 글꼴만 시스템 대체본으로 그려질 뿐이다.
EMBED = [("Pretendard", {"Regular": "Pretendard-Regular.ttf",
                         "Bold": "Pretendard-Bold.ttf"})]

_GUIDS = [
    "1A2B3C4D-5E6F-4A7B-8C9D-0E1F2A3B4C5D",
    "2B3C4D5E-6F7A-4B8C-9D0E-1F2A3B4C5D6E",
]


def _obfuscate(raw, guid):
    key = bytes.fromhex(guid.replace("-", ""))[::-1]
    head = bytearray(raw[:32])
    for i in range(min(32, len(head))):
        head[i] ^= key[i % 16]
    return bytes(head) + raw[32:]


def _embed_fonts(path):
    """저장된 docx 안에 글꼴을 넣는다. 실패하면 조용히 원본을 남긴다.

    `w:font` 안의 차례도 규격에 있다 — embedRegular 가 embedBold 보다
    먼저다. 뒤집히면 Word 가 문서를 통째로 거부한다."""
    files = []
    for family, faces in EMBED:
        for style in ("Regular", "Bold", "Italic", "BoldItalic"):
            fname = faces.get(style)
            full = os.path.join(FONT_DIR, fname) if fname else None
            if full and os.path.exists(full):
                files.append((family, style, full))
    if not files:
        return False

    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as zin:
            data = {n: zin.read(n) for n in zin.namelist()}

        ct = data["[Content_Types].xml"].decode("utf-8")
        if "obfuscatedFont" not in ct:
            ct = re.sub(
                r"(<Types[^>]*>)",
                r'\1<Default Extension="odttf" ContentType='
                r'"application/vnd.openxmlformats-officedocument.obfuscatedFont"/>',
                ct, count=1)
            data["[Content_Types].xml"] = ct.encode("utf-8")

        ft = data.get("word/fontTable.xml", b"").decode("utf-8")
        if not ft or "</w:fonts>" not in ft:
            return False

        rel_items, embeds = [], {}
        for i, (family, style, full) in enumerate(files):
            guid = _GUIDS[i % len(_GUIDS)]
            with open(full, "rb") as f:
                raw = f.read()
            target = "fonts/font%d.odttf" % (i + 1)
            data["word/" + target] = _obfuscate(raw, guid)
            rid = "rIdFont%d" % (i + 1)
            rel_items.append(
                '<Relationship Id="%s" Type="http://schemas.openxmlformats.org'
                '/officeDocument/2006/relationships/font" Target="%s"/>'
                % (rid, target))
            embeds.setdefault(family, []).append(
                '<w:embed%s r:id="%s" w:fontKey="{%s}"/>'
                % (style, rid, guid.upper()))

        data["word/_rels/fontTable.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package'
            '/2006/relationships">%s</Relationships>' % "".join(rel_items)
        ).encode("utf-8")

        for family, tags in embeds.items():
            block = ('<w:font w:name="%s">'
                     '<w:panose1 w:val="00000000000000000000"/>'
                     '<w:charset w:val="81"/>'
                     '<w:family w:val="auto"/>'
                     '<w:pitch w:val="variable"/>'
                     '%s</w:font>' % (family, "".join(tags)))
            ft = re.sub(r'<w:font w:name="%s">.*?</w:font>'
                        % re.escape(family), "", ft, flags=re.S)
            ft = ft.replace("</w:fonts>", block + "</w:fonts>")
        data["word/fontTable.xml"] = ft.encode("utf-8")

        st = data.get("word/settings.xml", b"").decode("utf-8")
        if st and "embedTrueTypeFonts" not in st:
            # 차례가 있다 — zoom 뒤, proofState 앞.
            st = st.replace("<w:proofState",
                            "<w:embedTrueTypeFonts/>"
                            '<w:saveSubsetFonts w:val="false"/><w:proofState', 1)
            data["word/settings.xml"] = st.encode("utf-8")

        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for n in list(data):
                zout.writestr(n, data[n])
        os.replace(tmp, path)
        return True
    except Exception:
        if os.path.exists(tmp):
            os.remove(tmp)
        return False


# ── `updateFields` 를 켜지 않는다 ───────────────────────────────────
# settings.xml 에 `<w:updateFields w:val="true"/>` 를 넣으면 Word 가 문서를
# 열 때 필드를 다시 센다. 그렇게 두었다가 둘을 얻었다.
#
# 1. **열 때마다 경고 상자가 뜬다** — "이 문서에는 다른 파일을 참조할 수 있는
#    필드가 있습니다. 필드를 업데이트하시겠습니까?" Word 의 보안 물음이라 끌
#    방법이 없고, 교수님이 열 때마다 답해야 한다.
# 2. **목차가 전부 1쪽이 된다** — 그 갱신은 쪽 나눔이 끝나기 전에 일어나서
#    `PAGEREF` 가 죄다 1을 돌려준다. 한 번 갱신된 필드는 다시 세지 않으므로
#    그대로 굳는다. (내보내기·인쇄 때는 쪽 나눔이 끝난 뒤라 맞게 나온다 —
#    화면과 PDF 가 달라 더 헷갈린다.)
#
# 그래서 목차 쪽수는 **PDF 에서 잰 값을 필드에 박아 둔다**(`_toc`). 지면을
# PDF 와 맞춰 두었으므로 같은 숫자다. 꼬리말 쪽번호(`PAGE`)는 Word 가 쪽을
# 다시 나눌 때 저절로 고치므로 손댈 것이 없다.
#
# 교수님이 문장을 늘려 쪽이 밀리면 목차만 뒤처진다. ⌘A → F9 로 갱신된다.


# ── 진입점 ──────────────────────────────────────────────────────────
BUILDERS = {
    "summary": _summary,
    "context": _context,
    "assets": _assets,
    "quant": _quant,
    "maturity": _maturity,
    "qual": _qual,
    "journey": _journey,
    "closing": _closing,
}


def render(ctx, out_dir="out", embed_font=True):
    """ctx(= render.build_context 의 결과) → out/<업체>.docx 경로."""
    doc = Document()
    _mk_styles(doc)
    _cover(doc, ctx)

    _body_section(doc, "", numbered=False)
    _toc(doc, ctx)

    label = "%s · 브랜드 진단 보고서" % ctx["name"]
    _body_section(doc, label, numbered=True)

    first = True
    for key, sec in ctx["sections"].items():
        build = BUILDERS.get(key)
        if build is None:
            continue
        _sec_head(doc, key, sec, first=first)
        build(doc, ctx)
        first = False

    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "%s.docx" % ctx["name"])
    doc.save(path)
    if embed_font:
        _embed_fonts(path)
    return path
