# -*- coding: utf-8 -*-
"""정성조사 브랜드 아이덴티티 인터뷰지 파서(.docx · .pdf).

모듈별 질문(No. | 질문 | 응답 메모)을 읽어 응답을 구조화한다.
또한 대상 기본정보(업체명·대표자)와 종합요약을 수집한다.

조사자가 docx 대신 **PDF로 내보내 제출하는 일이 있다**(업체16). PDF에는 표
구조가 남아 있지 않으므로 글자 좌표로 표를 되살린다 — 자세한 것은 `_from_pdf`.
"""
import os
import re
import subprocess
import xml.etree.ElementTree as ET
from docx.oxml.ns import qn
from .opendoc import open_docx
from docx.table import Table
from docx.text.paragraph import Paragraph

QNO_RE = re.compile(r"^\s*(\d+)\s*[-–]\s*(\d+)\s*$")

# 인터뷰지 구조는 업체 공통으로 고정 → 질문번호 접두사로 모듈을 안정적으로 매핑
MODULE_BY_NO = {
    1: "창업 배경 및 철학",
    2: "브랜드 미션·비전·핵심가치",
    3: "타겟고객 인식 및 포지셔닝",
    4: "차별화 및 핵심가치(USP) 인식",
    5: "성장 방향 및 코칭 기대",
}


def _txt(x):
    return _BULLET_RE.sub("\u00b7", x.text).replace("\xa0", " ").strip()


def parse_interview(path):
    """확장자로 갈라 같은 모양의 dict를 돌려준다."""
    if path.lower().endswith(".pdf"):
        return _from_pdf(path)
    return _from_docx(path)


def _from_docx(path):
    doc = open_docx(path)
    responses = {}   # "1-1" -> {"question":..., "answer":...}
    basic = {}
    modules = []     # 등장 순서대로 모듈 제목
    last_heading = None

    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            t = _txt(Paragraph(child, doc))
            mh = re.match(r"^\s*\[(\d+)\]\s*(.+)", t)
            if mh:
                last_heading = {"no": int(mh.group(1)), "title": mh.group(2).strip()}
                modules.append(last_heading)
        elif child.tag == qn("w:tbl"):
            table = Table(child, doc)
            for row in table.rows:
                cells = row.cells
                if len(cells) < 2:
                    continue
                c0 = _txt(cells[0])
                # 기본정보 행: '업체명 / 브랜드명 | 업체49'
                if "업체명" in c0 and "브랜드명" in c0:
                    basic["업체명"] = _txt(cells[1])
                elif "응답자" in c0 or "대표자" in c0:
                    basic["대표자"] = _txt(cells[1])
                # 질문 행: 'No.가 1-1' 형태, 3열(No|질문|응답메모)
                if len(cells) >= 3:
                    mq = QNO_RE.match(c0)
                    if mq:
                        mod_no = int(mq.group(1))
                        qno = f"{mq.group(1)}-{mq.group(2)}"
                        responses[qno] = {
                            "module_no": mod_no,
                            "module": MODULE_BY_NO.get(mod_no, ""),
                            "question": _txt(cells[1]),
                            "answer": _txt(cells[2]),
                        }
    used = sorted({v["module_no"] for v in responses.values()})
    return {
        "basic": basic,
        "modules": [{"no": n, "title": MODULE_BY_NO.get(n, "")} for n in used],
        "responses": responses,
    }


# ── PDF 제출본 ────────────────────────────────────────────────────
# 조사자가 인터뷰지를 PDF로 내보내 제출하면 표가 사라진다. 남는 것은 글자와
# 좌표뿐이라 세 칸(No.·질문·응답)을 x좌표로 되살린다.
#
#   · 세로 칸 나누기 — 왼쪽 x가 몰리는 자리 두 곳이 질문 칸과 응답 칸의 왼쪽
#     끝이다. 폭을 상수로 박지 않는다(여백은 문서마다 다르다).
#   · 가로 행 나누기 — 문항번호(1-1)를 닻으로 쓴다. 닻과 닻 사이에서 줄 간격이
#     가장 크게 벌어진 곳이 행의 경계다. 답변 칸은 위로 붙고 질문 칸은 가운데로
#     놓여 세로 중심이 서로 어긋나므로, 가까운 닻에 붙이는 방식은 쓸 수 없다.

_XH = "{http://www.w3.org/1999/xhtml}"
_CODE_RE = re.compile(r"^\s*(\d+)\s*[-–]\s*(\d+)\s*$")
_HANGUL_RE = re.compile(r"^[가-힣]+$")
# 불릿은 문서마다 모양이 다르고, Symbol·Wingdings 불릿은 유니코드가 아니라
# 사용자 영역 글자로 저장된다(). 어느 폰트에도 없어 그대로 두면 렌더에서
# Type 3를 부른다. **아는 글머리표만** 바꾼다 — 모르는 사용자 영역 글자는
# 지우지 않고 렌더의 폰트 검사가 검수로 올린다.
_BULLET_RE = re.compile(r"[\u2022\u25cf\u25aa\u2219\u2043\uf0b7\uf0a7\uf0d8]")
# 표 머리행 — 문항번호가 없어 첫 행에 딸려 들어간다.
_HEADER_RE = re.compile(r"^(No\.?|질문|응답\s*메모.*)$")


def _is_header(text):
    return bool(_HEADER_RE.match(text.strip()))


COL_TOL = 12.0          # 같은 칸으로 볼 x 차이(pt)
EDGE_SLACK = 1.2        # 글자 폭 어림의 오차분 — 좁으면 붙는 쪽으로 기운다
LINE_TOL = 5.0          # 같은 줄로 볼 세로 차이(pt)
# 문단을 가르는 자리 — 문장부호로만 판단한다. '다'·'요'로 끝났다고
# 문장이 끝난 것은 아니다('물과 함' + '께'처럼 낱말 가운데일 수 있다).
_SENT_END = tuple(".?!…”’\")]")


def _pdf_lines(path):
    """[{page, x, top, bottom, text}] — 좌표가 붙은 글자 줄."""
    out = subprocess.run(["pdftotext", "-bbox-layout", path, "-"],
                         capture_output=True, check=True).stdout
    root = ET.fromstring(out)
    lines = []
    for pno, page in enumerate(root.iter(_XH + "page")):
        for ln in page.iter(_XH + "line"):
            words = [(w.text or "").strip() for w in ln.iter(_XH + "word")]
            text = " ".join(w for w in words if w)
            text = _BULLET_RE.sub("\u00b7", text)   # 여러 모양의 불릿 → 가운뎃점
            if not text:
                continue
            widths = [(float(w.get("xMax")) - float(w.get("xMin"))) / len(w.text)
                      for w in ln.iter(_XH + "word")
                      if (w.text or "").strip() and _HANGUL_RE.match(w.text)]
            lines.append({
                "page": pno,
                "x": float(ln.get("xMin")),
                "right": float(ln.get("xMax")),
                "top": float(ln.get("yMin")),
                "bottom": float(ln.get("yMax")),
                "text": text,
                "char_w": sorted(widths)[len(widths) // 2] if widths else 0.0,
            })
    # 불릿 기호는 항목 글자보다 몇 pt 아래에 놓여 뒤로 밀린다. 세로가 조금
    # 어긋난 조각은 같은 줄로 묶어 왼쪽부터 읽는다.
    lines.sort(key=lambda l: (l["page"], l["top"], l["x"]))
    band = None
    for l in lines:
        if (band is None or l["page"] != band["page"]
                or l["top"] - band["top"] > LINE_TOL):
            band = l
        l["band"] = (band["page"], band["top"])
    lines.sort(key=lambda l: (l["band"], l["x"]))
    return lines


def _columns(lines):
    """(질문칸 왼쪽 x, 응답칸 왼쪽 x). 못 가르면 None.

    문항번호 줄 **주변**만 재서 정한다. 인터뷰지 끝에는 칸 폭이 다른 종합요약
    표가 따로 있어, 문서 전체의 x를 세면 그쪽으로 끌려간다.
    """
    codes = [l for l in lines if _CODE_RE.match(l["text"])]
    if not codes:
        return None
    code_x = min(l["x"] for l in codes)
    near = []
    for c in codes:
        h = max(c["bottom"] - c["top"], 10.0)
        for l in lines:
            if l["page"] != c["page"] or l["x"] <= code_x + 1:
                continue
            if abs(l["top"] - c["top"]) <= h * 6:
                near.append(l["x"])
    if len(near) < 4:
        return None
    # 1pt 차이로 흩어지므로 가까운 값끼리 묶어 센다
    near.sort()
    groups = [[near[0]]]
    for x in near[1:]:
        if x - groups[-1][-1] > COL_TOL:
            groups.append([])
        groups[-1].append(x)
    groups.sort(key=len, reverse=True)
    if len(groups) < 2:
        return None
    q_x, a_x = sorted(min(g) for g in groups[:2])
    if a_x - q_x < 40:                   # 한 칸으로 뭉쳤다 — 표가 아니다
        return None
    return q_x, a_x


def _join(lines, edge):
    """줄들을 문장으로 잇는다.

    한글은 줄 끝에서 낱말 가운데가 잘리므로('브랜' + '드 이야기') 그냥 이어야
    한다. 그런데 원문에 공백이 있던 자리에서 줄이 바뀌면 그 공백이 줄 끝에서
    사라져('운영해 온' + '사업을') 붙이면 낱말이 엉킨다.

    가르는 근거는 **줄 끝에 남은 자리**다. 한 글자가 더 들어갈 만큼 남았는데도
    줄이 바뀌었다면, 거기서 사라진 것은 공백이다. 남은 자리가 그보다 좁으면
    글자 가운데서 잘린 것이므로 붙인다. (한 글자보다 좁게 남은 공백 줄바꿈은
    구별할 수 없어 붙는다 — 뜻은 상하지 않는다.)
    """
    text = ""
    prev = None
    for ln in lines:
        if prev is None:
            text = ln["text"]
        elif ln["text"].startswith("\u00b7"):
            text += "\n" + ln["text"]   # 불릿 항목은 늘 새 줄로
        elif prev["text"].endswith(_SENT_END):
            text += "\n" + ln["text"]
        elif prev["char_w"] and edge - prev["right"] >= prev["char_w"] * EDGE_SLACK:
            text += " " + ln["text"]
        else:
            text += ln["text"]
        prev = ln
    return text.strip()


def _split(body):
    """줄들을 행 경계에서 나눈다.

    행 경계의 세로 간격은 칸 안 줄 간격보다 뚜렷하게 크다(업체16 제출본은
    4.9pt 대 13~154pt). 문서마다 글자 크기가 다르므로 상수로 박지 않고 그 쪽의
    **중앙값 간격**을 기준으로 삼는다.
    """
    if len(body) < 2:
        return [body] if body else []
    gaps = [(body[i + 1]["top"] - body[i]["bottom"], i)
            for i in range(len(body) - 1)]
    m = sorted(g for g, _ in gaps)[len(gaps) // 2]
    thr = max(m * 2.0, m + 4.0)
    cuts = sorted(i for g, i in gaps if g > thr)
    groups, prev = [], 0
    for c in cuts:
        groups.append(body[prev:c + 1])
        prev = c + 1
    groups.append(body[prev:])
    return groups


def _rows(lines, q_x, a_x):
    """문항번호를 닻 삼아 줄들을 행으로 묶는다. [(code, [질문줄], [응답줄])]

    행의 세로 경계는 줄 간격이 크게 벌어진 자리다(`_split`). 답변 칸은 위로,
    질문 칸은 가운데로 놓여 세로 중심이 서로 어긋나므로, 가까운 문항번호에
    붙이는 방식은 쓸 수 없다.

    쪽이 넘어가면 한 행의 답변이 다음 쪽 머리로 이어진다. 그때는 덩어리가
    문항 수보다 하나 많아지고, 남는 첫 덩어리가 앞 행의 이어짐이다.
    """
    mid = (q_x + a_x) / 2
    rows = []
    for page in sorted({l["page"] for l in lines}):
        pl = [l for l in lines if l["page"] == page]
        codes = [l for l in pl if _CODE_RE.match(l["text"])]

        if not codes:
            # 문항번호가 없는 쪽 — 앞 행의 답이 넘어온 것이다. 이때는 칸의
            # 왼쪽 끝에 딱 맞는 줄만 받는다. 인터뷰지 뒤에 붙는 종합요약 표가
            # 답변 칸과 비슷한 자리에 오므로 들여쓴 줄까지 받으면 섞인다.
            if rows:
                rows[-1][2].extend(l for l in pl
                                   if abs(l["x"] - a_x) <= COL_TOL
                                   and not _is_header(l["text"]))
            continue

        # 표가 끝나는 높이. 인터뷰지 뒤에는 칸 폭이 다른 종합요약 표가 붙는데,
        # 그 앞에는 반드시 왼쪽 여백에서 시작하는 제목 줄이 있다. 문항번호가
        # 다 나온 뒤에 처음 나타나는 왼쪽 여백 줄부터는 표가 아니다.
        floor = max(c["top"] for c in codes)
        lefts = [l["top"] for l in pl
                 if l["x"] < q_x - COL_TOL and not _CODE_RE.match(l["text"])
                 and l["top"] > floor]
        stop = min(lefts) if lefts else 1e9
        body = [l for l in pl
                if not _CODE_RE.match(l["text"]) and not _is_header(l["text"])
                and l["top"] < stop
                and (q_x - COL_TOL <= l["x"] < mid or l["x"] >= a_x - COL_TOL)]

        groups = _split(body)
        if len(groups) == len(codes) + 1:          # 앞 쪽에서 넘어온 답이 있다
            lead, groups = groups[0], groups[1:]
            if rows:
                rows[-1][2].extend(l for l in lead if l["x"] >= mid)
        elif len(groups) != len(codes):
            # 간격만으로 못 가른다 — 문항 수에 맞춰 큰 간격부터 자른다.
            groups = _force(body, len(codes))

        for c, g in zip(codes, groups + [[]] * len(codes)):
            rows.append((c["text"].replace("–", "-").replace(" ", ""),
                         [l for l in g if l["x"] < mid],
                         [l for l in g if l["x"] >= mid]))
    return rows


def _force(body, ngroups):
    """간격이 애매할 때 — 큰 간격부터 ngroups-1 곳을 잘라 맞춘다."""
    if ngroups <= 1 or len(body) < ngroups:
        return [body] if body else []
    gaps = sorted(((body[i + 1]["top"] - body[i]["bottom"], i)
                   for i in range(len(body) - 1)), reverse=True)
    cuts = sorted(i for _, i in gaps[:ngroups - 1])
    groups, prev = [], 0
    for c in cuts:
        groups.append(body[prev:c + 1])
        prev = c + 1
    groups.append(body[prev:])
    return groups


def _pdf_basic(lines, q_x):
    """기본정보 표(항목 | 기재)에서 업체명·대표자를 줍는다."""
    basic = {}
    for i, l in enumerate(lines):
        t = l["text"]
        if l["x"] >= q_x:
            continue
        want = None
        if "업체명" in t and "브랜드명" in t:
            want = "업체명"
        elif "응답자" in t or "대표자" in t:
            want = "대표자"
        if not want:
            continue
        # 같은 높이에서 오른쪽에 있는 줄이 값이다
        for m in lines:
            if m is l or m["page"] != l["page"] or m["x"] <= l["x"]:
                continue
            if abs(m["top"] - l["top"]) <= (l["bottom"] - l["top"]):
                basic[want] = m["text"]
                break
    return basic


def _from_pdf(path):
    lines = _pdf_lines(path)
    cols = _columns(lines)
    if not cols:
        return {"basic": {}, "modules": [], "responses": {}}
    q_x, a_x = cols

    # 칸의 오른쪽 끝 — '한 글자가 더 들어갔을까'를 재는 기준선이다.
    rows = _rows(lines, q_x, a_x)
    q_edge = max([l["right"] for _, qs, _ in rows for l in qs] or [0.0])
    a_edge = max([l["right"] for _, _, ans in rows for l in ans] or [0.0])

    responses = {}
    for code, q, a in rows:
        m = _CODE_RE.match(code)
        if not m:
            continue
        mod_no = int(m.group(1))
        responses[f"{m.group(1)}-{m.group(2)}"] = {
            "module_no": mod_no,
            "module": MODULE_BY_NO.get(mod_no, ""),
            "question": _join(q, q_edge),
            "answer": _join(a, a_edge),
        }
    used = sorted({v["module_no"] for v in responses.values()})
    return {
        "basic": _pdf_basic(lines, q_x),
        "modules": [{"no": n, "title": MODULE_BY_NO.get(n, "")} for n in used],
        "responses": responses,
    }


if __name__ == "__main__":
    import sys, json
    r = parse_interview(sys.argv[1])
    print(json.dumps(r, ensure_ascii=False, indent=1))
