# -*- coding: utf-8 -*-
"""Pretendard OTF → TTF 변환 (한 번만 돌리면 된다).

왜 필요한가
-----------
Chrome(macOS) --print-to-pdf 는 서체를 PDF에 심을 때 윤곽선 형식에 따라
전혀 다르게 처리한다.

    CFF 윤곽선(.otf)  → Type 3   글자를 도형 그리기 절차로 박아 넣는다
    glyf 윤곽선(.ttf) → CID TrueType  서체를 서브셋해 제대로 심는다

Type 3으로 박히면 화면에서 글자가 흐릿하고, 검색·복사가 어긋나며, 13쪽짜리
보고서가 2.6MB까지 부푼다. 확인은 `pdffonts out/<업체>.pdf` 로 한다.

Pretendard는 OTF로만 배포되므로, 3차 베지에 곡선을 2차로 근사해 TTF로 바꾼다.
오차 한도는 1/1000em — 인쇄 해상도에서 눈에 보이지 않는 수준이다.

쓰는 법
-------
    pip install fonttools cu2qu
    python3 scripts/otf2ttf.py

결과는 assets/fonts/ 에 떨어지고 templates/styles.css 의 @font-face 가 그 파일을
직접 물어 쓴다. 시스템에 설치된 Pretendard(~/Library/Fonts)는 차트를 그리는
matplotlib만 쓴다 — 차트는 PNG로 래스터화되므로 이 문제와 무관하다.
"""
import os

from fontTools.ttLib import TTFont
from fontTools.ttLib.tables._g_l_y_f import table__g_l_y_f
from fontTools.ttLib.tables._l_o_c_a import table__l_o_c_a
from fontTools.pens.ttGlyphPen import TTGlyphPen
from cu2qu.pens import Cu2QuPen

MAX_ERR = 1.0            # 1/1000 em
WEIGHTS = ("Regular", "Bold")   # 본문 CSS가 쓰는 굵기는 400과 700뿐이다
SRC_DIR = os.path.expanduser("~/Library/Fonts")
OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "assets", "fonts")

# maxp는 glyf 폰트의 필수 표다. 값은 폰트 저장 시 fontTools가 다시 계산하므로
# 0으로 초기화해 두면 된다(maxZones만 1이어야 한다).
_MAXP_ZERO = (
    "maxPoints", "maxContours", "maxCompositePoints", "maxCompositeContours",
    "maxTwilightPoints", "maxStorage", "maxFunctionDefs", "maxInstructionDefs",
    "maxStackElements", "maxSizeOfInstructions", "maxComponentElements",
    "maxComponentDepth",
)


def otf2ttf(src, dst):
    font = TTFont(src)
    upem = font["head"].unitsPerEm
    glyphset = font.getGlyphSet()

    glyphs = {}
    for name in font.getGlyphOrder():
        pen = TTGlyphPen(glyphset)
        glyphset[name].draw(Cu2QuPen(pen, MAX_ERR * upem / 1000))
        glyphs[name] = pen.glyph()

    glyf = table__g_l_y_f()
    glyf.glyphs = glyphs
    glyf.glyphOrder = font.getGlyphOrder()
    font["glyf"] = glyf
    font["loca"] = table__l_o_c_a()

    font["maxp"].tableVersion = 0x00010000
    font["maxp"].numGlyphs = len(glyphs)
    for key in _MAXP_ZERO:
        setattr(font["maxp"], key, 0)
    font["maxp"].maxZones = 1
    font["head"].indexToLocFormat = 0

    del font["CFF "]
    font.sfntVersion = "\000\001\000\000"    # TrueType 시그니처
    font.save(dst)


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    for weight in WEIGHTS:
        src = os.path.join(SRC_DIR, f"Pretendard-{weight}.otf")
        if not os.path.exists(src):
            raise SystemExit(f"원본이 없습니다: {src}\n"
                             "Pretendard를 ~/Library/Fonts 에 설치한 뒤 다시 실행하세요.")
        dst = os.path.join(OUT_DIR, f"Pretendard-{weight}.ttf")
        otf2ttf(src, dst)
        print(f"  {dst}  {os.path.getsize(dst) / 1e6:.2f} MB")


if __name__ == "__main__":
    main()
