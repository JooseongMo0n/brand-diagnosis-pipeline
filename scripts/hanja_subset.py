# -*- coding: utf-8 -*-
"""Noto Sans KR(OFL)에서 한자 영역만 추려 assets/fonts/ 에 둔다.

왜 있나. Pretendard에는 한자가 한 글자도 없다. 그런데 보고서에는 들어온다 —
한 업체 대표는 자기 원칙을 한자가 섞인 말(예: '○無 원칙')로 부르고, 명부의 업체명에
한자가 섞여 올 수도 있다. Chrome은 `@font-face` 폰트에 없는 글자를 만나면
**그 글자만** 시스템 폰트로 그리고, macOS에서 그것은 Type 3로 박힌다.

글자를 바꿔서 피하지 않는다. '○無'를 '○무'로 고치면 보고서가 대표의 표기를
왜곡한다. 폰트가 감당하게 하는 것이 옳다.

Noto Sans KR을 쓰는 이유는 두 가지다. OFL이라 저장소에 넣어도 되고, Google
Fonts가 **가변 TTF(glyf)** 로 배포해 Pretendard와 같이 CID 폰트로 제대로
심긴다(OTF/CFF를 쓰면 그 자체가 Type 3의 원인이 된다 — scripts/otf2ttf.py 참고).

한글·라틴은 담지 않는다. 본문은 Pretendard가 맡아야 하고, 두 폰트가 한 지면에
섞여 보이면 안 되기 때문이다. styles.css 에서 unicode-range 로 한자에서만
쓰이게 물린다.

    python3 scripts/hanja_subset.py
"""
import os
import sys
import urllib.request

from fontTools.subset import Options, Subsetter
from fontTools.ttLib import TTFont
from fontTools.varLib.instancer import instantiateVariableFont

SRC = ("https://github.com/google/fonts/raw/main/ofl/notosanskr/"
       "NotoSansKR%5Bwght%5D.ttf")
LICENSE = "https://raw.githubusercontent.com/notofonts/noto-cjk/main/Sans/LICENSE"
OUT_DIR = os.path.join(os.path.dirname(__file__), os.pardir, "assets", "fonts")

# 한자만. 부수(2E80~)와 호환한자(F900~)까지 넣는다 — 호환한자는 한국어에서
# 같은 글자의 다른 독음을 적을 때 실제로 쓰인다.
RANGES = ((0x2E80, 0x2EFF), (0x3400, 0x4DBF), (0x4E00, 0x9FFF), (0xF900, 0xFAFF))

WEIGHTS = (("Regular", 400), ("Bold", 700))


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    src = os.path.join(OUT_DIR, "_NotoSansKR-var.ttf")
    if not os.path.exists(src):
        print("내려받는 중 …", SRC)
        urllib.request.urlretrieve(SRC, src)

    keep = {c for c in TTFont(src, lazy=True).getBestCmap()
            if any(a <= c <= b for a, b in RANGES)}
    print("담을 글자 %d자" % len(keep))
    if len(keep) < 4000:
        sys.exit("한자가 너무 적다 — 받은 파일을 확인하라")

    for name, wght in WEIGHTS:
        font = instantiateVariableFont(TTFont(src), {"wght": wght}, inplace=True)
        opt = Options()
        opt.layout_features = ["*"]
        opt.name_IDs = ["*"]
        opt.notdef_outline = True
        opt.drop_tables += ["DSIG"]
        sub = Subsetter(options=opt)
        sub.populate(unicodes=keep)
        sub.subset(font)
        out = os.path.join(OUT_DIR, "NotoSansKR-Hanja-%s.ttf" % name)
        font.save(out)
        print("%s  %.1fMB" % (out, os.path.getsize(out) / 1e6))

    urllib.request.urlretrieve(LICENSE, os.path.join(OUT_DIR, "NotoSansKR-OFL.txt"))
    os.remove(src)


if __name__ == "__main__":
    main()
