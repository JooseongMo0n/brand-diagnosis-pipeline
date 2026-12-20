# -*- coding: utf-8 -*-
"""쪽번호 스탬프와 목차 쪽수 산출.

Chrome headless는 CSS 페이지 마진 박스(@page { @bottom-right })를 지원하지
않고, CLI로 꼬리말 템플릿을 넘길 수도 없다(기본 꼬리말은 file:// URL이 찍혀
쓸 수 없다). 그래서 PDF를 만든 뒤 쪽번호를 얹는 방식으로 처리한다.

목차 쪽수는 생성된 PDF를 쪽 단위로 훑어 섹션 제목이 처음 나오는 쪽을 찾는다.
템플릿의 섹션 제목 문자열이 유일하므로 이 방법이 안정적이다.
"""
import io
import os
import re
import subprocess
import unicodedata

# 표지와 목차는 번호를 매기지 않는다. 본문 첫 장이 1쪽이다.
UNNUMBERED_FRONT = 2


def _page_texts(pdf_path):
    """PDF를 쪽별 텍스트 리스트로 반환."""
    try:
        out = subprocess.run(["pdftotext", "-layout", pdf_path, "-"],
                             capture_output=True, timeout=120)
    except (FileNotFoundError, subprocess.SubprocessError):
        return []
    raw = out.stdout.decode("utf-8", "replace")
    # pdftotext는 쪽 구분에 폼피드(\f)를 넣는다
    return [unicodedata.normalize("NFC", p) for p in raw.split("\f")]


def section_pages(pdf_path, sections, front=UNNUMBERED_FRONT):
    """섹션 키 → 표시 쪽번호. 못 찾으면 그 키는 빠진다.

    sections: {key: {"no":1, "title":"종합 요약", ...}} 형태
    """
    pages = _page_texts(pdf_path)
    found = {}
    for key, sec in sections.items():
        title = unicodedata.normalize("NFC", sec["title"])
        # '1 종합 요약' 처럼 번호와 제목이 붙어 나오는 첫 쪽을 찾는다.
        # 표지·목차(front)는 건너뛴다 — 목차에도 같은 제목이 있어 먼저 걸린다.
        pat = re.compile(r"%s\s+%s" % (sec["no"], re.escape(title)))
        for i in range(front, len(pages)):
            if pat.search(pages[i]) or title in pages[i]:
                found[key] = i + 1 - front
                break
    return found


def stamp_page_numbers(pdf_path, label="", front=UNNUMBERED_FRONT):
    """PDF 각 쪽 하단에 쪽번호(와 문서명)를 얹는다. 성공 여부 반환."""
    try:
        from pypdf import PdfReader, PdfWriter
        from reportlab.pdfgen import canvas
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
    except ImportError:
        return False

    font = "Helvetica"
    ttf = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "assets", "fonts", "Pretendard-Regular.ttf")
    if os.path.exists(ttf):
        try:
            pdfmetrics.registerFont(TTFont("Pretendard", ttf))
            font = "Pretendard"
        except Exception:
            pass

    reader = PdfReader(pdf_path)
    total = len(reader.pages)
    writer = PdfWriter()
    W, H = A4

    for i, page in enumerate(reader.pages):
        if i >= front:
            buf = io.BytesIO()
            c = canvas.Canvas(buf, pagesize=A4)
            c.setFont(font, 8)
            c.setFillColorRGB(0.55, 0.55, 0.52)
            if label:
                c.drawString(13 * 2.8346, 10 * 2.8346, label)
            c.drawRightString(W - 13 * 2.8346, 10 * 2.8346, str(i + 1 - front))
            c.save()
            buf.seek(0)
            page.merge_page(PdfReader(buf).pages[0])
        writer.add_page(page)

    tmp = pdf_path + ".tmp"
    with open(tmp, "wb") as f:
        writer.write(f)
    os.replace(tmp, pdf_path)
    return total > 0
