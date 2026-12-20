# -*- coding: utf-8 -*-
"""설문·인터뷰·고객여정 docx에 붙은 이미지 추출.

응답자들은 문서에 화면 캡처를 붙인다. 실제로 들어온 것은 네이버 플레이스
페이지(별점·리뷰 수·주차 여부), 메뉴판(가격대), 리뷰 요약 화면('음식이
맛있어요' N회 같은 항목별 집계)이었다. 이것은 장식이 아니라 근거다 —
설문 응답에는 없고, 상권 리포트에도 없으며, 정성 진단에 바로 쓰인다.

지금까지 파싱은 글과 표만 읽고 word/media/ 는 손대지 않았다. 그래서 이
자료들이 통째로 버려졌다. 여기서 뽑아 API에 이미지 블록으로 함께 보낸다.

거르는 기준
-----------
긴 변 400px 미만은 뺀다. 실물로 확인해 보면 그 아래는 문서를 꾸미려고 넣은
작은 썸네일(간판 사진 200px 등)이라 읽을 글자가 없다. 판단 근거가 못 되는
그림을 넣으면 서술이 '사진에서 보이듯' 같은 빈 문장을 만들어 낸다.

크기 맞추기
-----------
긴 변을 1568px로 줄인다(Anthropic 권장 상한). 화면 캡처의 글자가 읽혀야
하므로 JPEG 품질은 넉넉히 준다. 세로로 아주 긴 캡처는 줄이면 글자가 뭉개지므로
높이 기준으로도 상한을 두고, 넘으면 위에서부터 잘라 여러 장으로 나눈다.
"""
import base64
import io
import os
import re
import zipfile

MIN_EDGE = 400          # 긴 변이 이보다 작으면 장식으로 본다
MAX_EDGE = 1568         # Anthropic 권장 상한
MAX_RATIO = 2.2         # 세로:가로가 이보다 길면 나눠 싣는다
MAX_IMAGES = 12         # 한 업체당 상한 — 이 이상은 근거가 아니라 앨범이다
JPEG_QUALITY = 88

_EXT_OK = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff", ".webp")


def _load_pil():
    try:
        from PIL import Image
        return Image
    except ImportError:
        return None


def _order(name):
    """word/media 의 번호 순. 문서에 넣은 순서에 가장 가깝다.

    파일명을 문자열로 정렬하면 image10 이 image2 보다 앞에 온다. 그림이
    상한을 넘는 문서에서는 그 차이가 '앞의 열 장'과 '흩어진 열 장'을
    가른다 — 업체40 여정지도(24장)에서 자사몰·리뷰 집계 캡처가 통째로
    빠지고 인스타 그리드만 실렸다."""
    m = re.search(r"(\d+)", os.path.basename(name))
    return (int(m.group(1)) if m else 0, name)


def _slices(im, Image):
    """세로로 긴 캡처를 읽을 수 있는 크기의 조각으로 나눈다.

    네이버 플레이스 캡처는 762×2042 처럼 세로가 길다. 통째로 1568px에
    맞추면 가로가 585px까지 줄어 본문 글자가 뭉개진다. 가로를 살리고
    세로를 잘라 잇는 편이 읽힌다 — 어차피 모델은 여러 장을 함께 본다."""
    w, h = im.size
    if h <= w * MAX_RATIO:
        return [im]
    step = int(w * MAX_RATIO)
    out = []
    for top in range(0, h, step):
        out.append(im.crop((0, top, w, min(top + step, h))))
    return out


def _encode(im, Image):
    """RGB JPEG base64로. 알파 채널은 흰 바탕에 합성한다."""
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    elif im.mode != "RGB":
        im = im.convert("RGB")

    w, h = im.size
    if max(w, h) > MAX_EDGE:
        scale = MAX_EDGE / max(w, h)
        im = im.resize((max(1, int(w * scale)), max(1, int(h * scale))),
                       Image.LANCZOS)

    buf = io.BytesIO()
    im.save(buf, format="JPEG", quality=JPEG_QUALITY, optimize=True)
    return base64.b64encode(buf.getvalue()).decode("ascii")


def from_docx(path, Image, budget=MAX_IMAGES):
    """docx 하나에서 쓸 만한 이미지 → [{"data", "media_type", "source"}]

    상한에 걸리면 **그림 하나가 통째로 들어가지 못하는 자리에서 멈춘다.**
    쪼갠 조각의 앞부분만 보내면 모델은 그것을 온전한 화면으로 읽는다 —
    잘린 자리에 무엇이 있었는지 알 길이 없다. 조각에는 몇 장 중 몇째인지
    붙여, 뒤가 끊겼다는 것이 드러나게 한다."""
    out = []
    if budget <= 0:
        return out
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError):
        return out
    with z:
        names = sorted((n for n in z.namelist()
                        if n.startswith("word/media/")
                        and n.lower().endswith(_EXT_OK)), key=_order)
        for name in names:
            try:
                im = Image.open(io.BytesIO(z.read(name)))
                im.load()
            except Exception:
                continue                      # 열리지 않는 그림은 조용히 넘긴다
            if max(im.size) < MIN_EDGE:
                continue
            parts = _slices(im, Image)
            if len(out) + len(parts) > budget:
                if out:
                    break
                parts = parts[:budget]        # 첫 그림 하나가 상한보다 길 때만 자른다
            for i, part in enumerate(parts):
                tag = os.path.basename(name)
                if len(parts) > 1:
                    tag += f" (위에서 {i + 1}/{len(parts)})"
                out.append({"data": _encode(part, Image),
                            "media_type": "image/jpeg", "source": tag})
            if len(out) >= budget:
                break
    return out


def collect(paths):
    """문서 여러 개 → 이미지 목록. Pillow가 없으면 빈 목록(기능만 꺼진다)."""
    Image = _load_pil()
    if Image is None:
        return []
    out = []
    for p in paths:
        if not p or not os.path.exists(p):
            continue
        out.extend(from_docx(p, Image, MAX_IMAGES - len(out)))
        if len(out) >= MAX_IMAGES:
            break
    return out
