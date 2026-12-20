# -*- coding: utf-8 -*-
"""정량조사 설문지(.docx) 파서.

PART1(업체 기본정보) / PART2(브랜드 자산) / PART3(102문항)을 읽어
구조화 dict로 반환한다.

조사는 교수 5인이 나눠 진행하고, 각자 다른 방식으로 답을 표시한다. 실제로
확인된 것만도 이렇게 갈렸다.

    ③ V   /  v ⑤        원문자 옆에 마크를 덧씀
    ④■                  원문자 뒤에 네모를 덧씀
    ③ → ■  /  ③ → ✓     원문자를 마크로 갈아치움
    ④ → ❹               원문자를 까만 원문자로 갈아치움
    ④ → (빈칸)           원문자를 지움
    ③ (셀 음영)          칸 배경을 칠함
    ③ (형광펜)           글자에 형광을 입힘
    ③ (도형)             칸 안에 동그라미를 그림
    ⑤ + (기호문자)       Wingdings 체크를 w:sym 으로 덧씀 — 글자로 안 읽힌다

그래서 **'표시를 열거해서 찾는' 방식은 쓰지 않는다.** 표기 종류는 사람 수만큼
늘어나고, 새 표기를 만나면 조용히 0점이 된다. 대신 설문지 서식이 고정이라는
점을 쓴다 — 응답 칸은 언제나 ①②③④⑤ 다섯 개다. 그러니

    '원형(①~⑤)에서 벗어난 칸' = 응답자가 건드린 칸 = 선택

으로 읽는다. 갈아치우든 지우든 덧쓰든 전부 '벗어남'으로 잡힌다. 점수는 칸의
글자가 아니라 **칸의 위치**에서 온다(1번째 칸 = 1점). 원문자가 지워져도 점수를
잃지 않는 이유다.

글자를 건드리지 않는 표기(음영·형광·도형)는 벗어남으로 안 잡히므로 서식 신호를
따로 본다. 신호가 다섯 칸 중 넷 이상에서 켜지면 그건 응답이 아니라 표 서식이므로
버린다.

응답 칸을 아예 건드리지 않는 표기도 온다 — 칸은 ①~⑤ 그대로 두고 **문항 글 끝에
점수를 적는 것**('…알고 있다 - 3', 업체18). 이것만은 칸 밖에 있어 '벗어남'으로 잡을
길이 없으므로 신호 하나(`적음`)를 더 둔다. 문항 글이 숫자로 끝나는 설문지는 없지만
(46부 중 이 표기를 쓴 한 부만 걸린다) 우연에 기대지 않고, 과반 행에서 걸릴 때만
관습으로 인정한다.

한 행에 흔적이 둘 이상 남는 일이 잦은데(■ 를 찍다 옆 칸 글자가 딸려 지워짐),
어느 것이 답인지는 한 행만 봐서 알 수 없다. 그래서 **표 전체에서 그 문서의 표기
관습을 배운 뒤**(`_convention`) 행별로 판정한다. 응답 칸을 열 위치로 찾는 것과
같은 발상이다 — 한 행이 아니라 문서를 근거로 삼는다.

판정이 0개거나 2개 이상인 문항은 예외로 처리하지 않고 review 목록에 기록한다.

조사자가 설문지 끝 요약표에 손으로 채운 합계·평균은 `parse_part3_summary`가
읽어 **교차검증**에 쓴다. 점수는 코드가 정하고, 그 표는 대조용일 뿐이다.
"""
import re
import unicodedata
from collections import Counter
from .opendoc import open_docx
from docx.oxml.ns import qn
from docx.table import Table
from lxml import etree

from .constants import (
    CIRCLED, CIRCLED_CHARS, FILLED_CIRCLED, MARK_TOKENS,
    CHECKED_BOX, UNCHECKED_BOX,
    DIM_CODES, QUESTIONS_PER_DIM, SCALE_MAX,
)

QCODE_RE = re.compile(r"^\s*([A-Q])\s*([1-6])\s*$")

# 응답 칸의 원형. 위치가 곧 점수다.
SCALE_CHARS = [c for c, _ in sorted(CIRCLED.items(), key=lambda kv: kv[1])]

# 한 신호가 다섯 칸 중 이만큼에서 켜지면 응답이 아니라 표 서식으로 본다.
STYLE_NOISE_MIN = 4

# 응답 칸을 놔둔 채 문항 글 끝에 점수를 적는 표기(업체18). 구분자나 공백 뒤의
# 1~5 한 자리만 받는다 — 문항 글에 붙은 숫자('…3개월')를 답으로 읽지 않는다.
_WRITTEN_TAIL = re.compile(r"[\s\-–—~:]\s*([1-5])\s*$")

# 그 표기를 쓰는 문서인지는 한 행이 아니라 문서 전체에서 정한다. 문항 글이
# 숫자로 끝나는 설문지는 없으므로(46부 중 이 표기를 쓴 한 부만 걸린다) 과반이면
# 관습으로 보고, 못 미치면 신호를 통째로 끈다.
WRITTEN_MIN_RATIO = 0.5


def _iter_tables(doc):
    """문서 순서대로 모든 표를 반환."""
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:tbl"):
            yield Table(child, doc)


# 기호 문자(w:sym)의 자리표. Word는 Wingdings 체크처럼 폰트에 딸린 기호를
# 글자가 아니라 `<w:sym w:font="Wingdings" w:char="F0FC"/>` 로 넣는데,
# python-docx의 `cell.text`는 이것을 **통째로 무시한다**. 그래서 칸이 원형
# 그대로로 읽히고 조용히 0점이 된다(업체22는 102문항이 전부 이 방식이었다).
#
# 어떤 기호인지는 따지지 않는다 — 빈 서식에는 기호가 없으므로, 응답 칸에 있는
# 기호는 무엇이든 응답자가 넣은 것이다. 마크 하나로 치면 '찍음' 신호가 그대로
# 받는다. 기호 종류를 열거하기 시작하면 표기를 열거하는 실수로 되돌아간다.
SYM_MARK = "✓"


def _para_text(par):
    """문단의 글자. w:sym 은 마크 한 글자로 바꿔 넣는다."""
    out = []
    for el in par._p.iter():
        if el.tag == qn("w:t"):
            out.append(el.text or "")
        elif el.tag == qn("w:sym"):
            out.append(SYM_MARK)
        elif el.tag == qn("w:tab"):
            out.append("\t")
        elif el.tag in (qn("w:br"), qn("w:cr")):
            out.append("\n")
    return "".join(out)


def _run_text(run):
    """글자토막 하나의 글자. w:sym 을 마크로 바꾸는 규칙은 _para_text 와 같다.

    글자토막별 서식(형광·음영)을 함께 봐야 하는 자리에서 쓴다. 여기서 w:sym 을
    빠뜨리면 Wingdings 체크가 통째로 사라져 아무것도 안 고른 칸으로 읽힌다.
    """
    out = []
    for el in run.iter():
        if el.tag == qn("w:t"):
            out.append(el.text or "")
        elif el.tag == qn("w:sym"):
            out.append(SYM_MARK)
    return "".join(out)


# 눈에 보이지 않는데 글자로 남는 것들 — 이형자 선택자(◼︎ 의 U+FE0E)·폭 없는
# 공백. 업체16 설문지는 네모를 ◼︎ 로 바꿔 놓았는데, 걷어내지 않으면 선택
# 항목이 '︎ 법인'처럼 앞에 유령 글자를 달고 나온다.
_INVISIBLE = re.compile(r"[\ufe00-\ufe0f\u200b-\u200d\ufeff\u00ad]")


def _cell_text(cell):
    text = "\n".join(_para_text(p) for p in cell.paragraphs)
    return _INVISIBLE.sub("", text).replace("\xa0", " ").strip()


def _cell_shaded(cell):
    """칸에 배경색이 칠해져 있으면 True (흰색/자동 제외).

    칠하는 자리가 하나가 아니다. 셀 배경(`w:tcPr/w:shd` — 업체46·업체02)과
    **글자 배경**(`w:rPr/w:shd` — 업체04)이 따로 있고, 문단 배경
    (`w:pPr/w:shd`)도 가능하다. 눈으로는 똑같이 칠해져 보이고 뜻도 같으므로
    한 신호로 센다. 어느 자리든 채워졌으면 칠해진 것이다.

    글자 배경은 형광펜(`w:highlight`)과 다르다 — 형광은 정해진 색 이름
    (yellow·green…)을 쓰고 이쪽은 임의의 RGB다. 업체04가 `FFD700`이었는데
    셀 배경만 보던 때에는 102문항이 통째로 **미기입으로 읽혔다.**

    다섯 칸이 모두 칠해진 경우는 표 서식이므로 `_signals` 의 잡음 걸름이
    버린다 — 여기서는 따지지 않는다.
    """
    for shd in cell._tc.iter(qn("w:shd")):
        fill = (shd.get(qn("w:fill")) or "").upper()
        if fill not in ("", "AUTO", "FFFFFF"):
            return True
    return False


def _cell_highlighted(cell):
    """칸 안 어느 글자든 형광펜이 칠해져 있으면 True.

    업체34 설문지가 이 방식이었다. 셀 음영(w:shd)과 달리 글자 속성이라
    _cell_shaded 로는 잡히지 않는다.
    """
    for rpr in cell._tc.iter(qn("w:rPr")):
        h = rpr.find(qn("w:highlight"))
        if h is not None and (h.get(qn("w:val")) or "none") != "none":
            return True
    return False


def _cell_colored(cell):
    """칸 안 어느 글자든 검정이 아닌 색으로 칠해져 있으면 True.

    업체14 설문지가 이 방식이다 — 고른 칸의 원문자만 빨강으로 바꿔 두었다.
    글자도 셀 음영도 형광도 그대로라 다른 신호에는 걸리지 않는다. 색의 종류는
    따지지 않는다(빨강일 이유가 없다). 다섯 칸이 모두 색이면 표 서식이므로
    _signals 의 잡음 걸름에서 버려진다.

    **글자토막(w:r)의 색만 본다.** 문단 기호의 색(w:pPr/w:rPr/w:color)은 화면에
    안 보인다 — 지웠다 다시 칠한 자리에 옛 색이 남는다. 업체23 E4·H6·J3 이
    그 경우로, 고른 칸(②)은 빨강인데 옆 칸(③)은 글자를 검정으로 되돌려 놓고
    문단 기호만 빨강으로 남아 두 칸이 켜졌다. 조사자 요약표와 2점씩 어긋나
    치명으로 걸렸다. 보이지 않는 것은 근거가 될 수 없다(_INVISIBLE 과 같은 갈래).
    """
    for run in cell._tc.iter(qn("w:r")):
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            continue
        c = rpr.find(qn("w:color"))
        if c is None:
            continue
        val = (c.get(qn("w:val")) or "").upper()
        if val and val not in ("AUTO", "000000"):
            return True
    return False


def _run_face(run):
    """이 글자토막의 **눈에 보이는** 글자꼴.

    색·형광·음영은 각자 신호가 따로 있으니 뺀다. 겹쳐 켜지면 관습을 세는
    자리에서 서로 표를 나눠 가져 어느 쪽도 문서를 설명하지 못하게 된다.

    szCs(복합 스크립트 크기)도 뺀다 — 한글에는 적용되지 않아 값이 달라도
    화면에 티가 안 난다. 보이지 않는 차이는 판정의 근거가 될 수 없다.
    """
    rpr = run.find(qn("w:rPr"))
    if rpr is None:
        return (False, False, False, False, None, None)

    def on(tag):
        el = rpr.find(qn(tag))
        if el is None:
            return False
        return (el.get(qn("w:val")) or "1") not in ("0", "false", "none")

    sz = rpr.find(qn("w:sz"))
    fonts = rpr.find(qn("w:rFonts"))
    return (
        on("w:b"), on("w:i"), on("w:strike"), on("w:u"),
        sz.get(qn("w:val")) if sz is not None else None,
        (fonts.get(qn("w:eastAsia")) or fonts.get(qn("w:ascii"))
         if fonts is not None else None),
    )


def _cell_face(cell):
    """칸에 글자가 있으면 그 글자꼴들의 모둠, 글자가 없으면 None."""
    faces = set()
    for run in cell._tc.iter(qn("w:r")):
        if not "".join(n.text or "" for n in run.iter(qn("w:t"))).strip():
            continue
        faces.add(_run_face(run))
    return frozenset(faces) if faces else None


def _face_odd(cells):
    """글자꼴이 나머지와 다른 칸.

    업체09 설문지가 이 방식이다 — 원문자를 그대로 두고 고른 칸만
    **굵게, 글자 크기를 키워** 표시했다(원형은 6pt, 고른 칸은 기본 크기).
    글자도 색도 음영도 그대로라 다른 신호에는 하나도 걸리지 않아 102문항이
    통째로 0점이 됐다.

    특정 표기(굵게)를 찾지 않는다. 그러면 다음 사람이 기울임이나 밑줄, 다른
    글꼴을 쓸 때 또 조용히 0점이 된다. 응답 칸 다섯이 본래 한 서식이라는 점을
    써서 **'나머지와 꼴이 다른 칸 = 선택'** 으로 읽는다 — 글자를 두고 벗어남을
    보는 것과 같은 발상이며, 보는 곳만 글자에서 꼴로 옮긴 것이다.

    빈 칸은 셈에서 뺀다. 지운 칸까지 '꼴이 다르다'고 하면 이 신호가 '지움'의
    복사본이 돼 관습 셈에서 표를 나눠 갖는다. 지운 것은 '지움'이 맡는다.
    """
    faces = [_cell_face(c) for c in cells]
    inked = [f for f in faces if f is not None]
    if len(inked) < 3:
        return [False] * len(cells)
    common, n = Counter(inked).most_common(1)[0]
    if n * 2 <= len(inked):
        return [False] * len(cells)   # 과반이 없으면 '나머지'라 부를 기준이 없다
    return [f is not None and f != common for f in faces]


# 칸 안에 그림·도형이 들어 있는지. 업체50 설문지는 원문자 위에 동그라미를
# 그려서 표시했다 — 글자도 서식도 그대로라 다른 신호로는 안 잡힌다.
_SHAPE_TAGS = (qn("w:drawing"), qn("w:pict"),
               "{urn:schemas-microsoft-com:vml}shape",
               "{urn:schemas-microsoft-com:vml}oval")


def _cell_has_shape(cell):
    for el in cell._tc.iter():
        if el.tag in _SHAPE_TAGS:
            return True
    return False


def _has_mark(text):
    """셀 텍스트에서 원문자를 제외한 선택 마크가 있는지."""
    residue = "".join(ch for ch in text if ch not in CIRCLED_CHARS)
    return any(tok in residue for tok in MARK_TOKENS)


def _bare(text):
    """공백을 걷어낸 칸 글자."""
    return re.sub(r"\s+", "", text or "")


def _is_pristine(text, expect):
    """이 칸이 '아무도 건드리지 않은 원형'인가.

    expect 는 그 열에 있어야 할 원문자(①~⑤). 마크를 덧쓴 것('③ V')은
    원형이 아니다 — 덧쓴 것도 응답이기 때문이다.

    **그 칸 자신의 맨숫자**('⑤' 자리의 '5')도 원형으로 본다. 원문자가 서식을
    잃고 숫자만 남는 일이 있는데(업체43 L6 `['✓','②','③','④','5']`),
    이것은 응답 표시가 아니라 제 글자가 깨진 것이다. 표시로 세면 한 행에 답이
    둘이 된다. 판단 근거는 유니코드 호환 분해다 — `NFKC('⑤') == '5'`. 표기를
    열거하는 것이 아니라 '같은 글자의 다른 꼴'을 묻는 것이라 새 문서에도 선다.
    까만 원문자('❹')는 여기 걸리지 않는다 — 글자 자체가 다르기 때문이다.
    """
    b = _bare(text)
    return b == expect or b == unicodedata.normalize("NFKC", expect)


def _circled_in(text):
    for ch, v in CIRCLED.items():
        if ch in text:
            return ch, v
    return None, None


def _question_rows(table):
    """표에서 'A1' 같은 문항코드로 시작하는 행만 (코드, 칸목록)으로."""
    out = []
    for row in table.rows:
        cells = row.cells
        if len(cells) < SCALE_MAX + 1:
            continue
        m = QCODE_RE.match(_cell_text(cells[0]))
        if m:
            out.append((m.group(1) + m.group(2), cells))
    return out


def _answer_window(rows_cells):
    """응답 칸 다섯 개가 시작하는 열 번호를 찾는다.

    한 행만 보면 알 수 없다 — 그 행에서 답한 칸은 원문자가 지워졌을 수도 있기
    때문이다. 그래서 **표 전체**를 놓고 ①②③④⑤ 서식과 가장 잘 맞는 다섯 열을
    고른다. 응답자가 한 칸에 몰아서 답해도(설문 특성상 흔하다) 나머지 네 열이
    받쳐주므로 흔들리지 않는다.

    못 찾으면 None — 서식이 바뀐 것이므로 조용히 넘어가지 않고 호출부가 기록한다.
    """
    if not rows_cells:
        return None
    width = min(len(cells) for cells in rows_cells)
    best, best_score = None, 0
    for start in range(1, width - SCALE_MAX + 1):
        score = 0
        for cells in rows_cells:
            for k, expect in enumerate(SCALE_CHARS):
                if _is_pristine(_cell_text(cells[start + k]), expect):
                    score += 1
        if score > best_score:
            best, best_score = start, score
    # 다섯 열 × 행수 중 최소 30%는 원형이어야 응답 칸으로 인정한다.
    if best is None or best_score < 0.3 * len(rows_cells) * SCALE_MAX:
        return None
    return best


SIGNAL_NAMES = ("찍음", "지움", "음영", "형광", "도형", "글자색", "글자꼴", "적음")


def _written_value(label):
    """문항 글 끝에 적힌 점수(1~5). 없으면 None."""
    m = _WRITTEN_TAIL.search(label or "")
    return int(m.group(1)) if m else None


def _signals(cells, written=None):
    """응답 칸 다섯 개에 대해 신호별로 '켜진 칸' 목록을 만든다.

      찍음 — 칸에 원형 아닌 내용이 있다 (■ ✓ ❹ '③ V' …)
      지움 — 원문자를 지워 칸이 비었다
      음영·형광·도형·글자색·글자꼴 — 글자는 그대로고 서식만 다르다
      적음 — 칸은 원형 그대로 두고 문항 글 끝에 점수를 적었다 (written)

    어느 신호든 다섯 칸 중 넷 이상에서 켜지면 응답이 아니라 표 서식이므로 버린다.
    """
    texts = [_cell_text(c) for c in cells]
    bare = [_bare(t) for t in texts]
    fresh = [not _is_pristine(t, e) for t, e in zip(texts, SCALE_CHARS)]

    raw = {
        "찍음": [f and bool(b) for f, b in zip(fresh, bare)],
        "지움": [f and not b for f, b in zip(fresh, bare)],
        "음영": [_cell_shaded(c) for c in cells],
        "형광": [_cell_highlighted(c) for c in cells],
        "도형": [_cell_has_shape(c) for c in cells],
        "글자색": [_cell_colored(c) for c in cells],
        "글자꼴": _face_odd(cells),
        "적음": [written == v + 1 for v in range(SCALE_MAX)],
    }
    out = {}
    for name, flags in raw.items():
        if sum(flags) >= STYLE_NOISE_MIN:
            continue                      # 표 서식이지 응답이 아니다
        out[name] = [i for i, f in enumerate(flags) if f]
    return out


def _convention(rows_signals):
    """이 문서가 쓰는 표기 관습을 표 전체에서 배운다.

    한 행만 보고 신호에 고정 우선순위를 주면 틀린다. 실제로 이렇게 겹친다.

        업체25 A2  ['①', '', '■', '④', '⑤']   → 답은 ■(③)
        업체43 L6  ['', '②', '③', '④', '5']   → 답은 지워진 ①

    둘 다 '찍음'과 '지움'이 함께 켜지는데 정답이 반대다. 업체25는 ■ 를 찍는
    관습이라 옆 칸이 딸려 지워진 것이고, 업체43는 지우는 관습이라 ⑤가 평문
    '5'로 깨진 것이다. 한 행 안에서는 구별할 방법이 없다.

    그래서 **102행 전체**를 놓고 어느 신호가 한 칸씩 딱 떨어지게 설명하는지 센다.
    가장 많이 설명하는 신호가 그 문서의 관습이다. 응답 칸을 열 위치로 찾는 것과
    같은 발상이다 — 한 행이 아니라 문서를 근거로 삼는다.

    (업체43는 '지움'이 101행, '찍음'이 1행. 업체21은 '찍음'(❹)이 102행.)
    """
    cover = {name: 0 for name in SIGNAL_NAMES}
    for sig in rows_signals:
        for name, picks in sig.items():
            if len(picks) == 1:
                cover[name] += 1
    return sorted(SIGNAL_NAMES, key=lambda n: -cover[n]), cover


def _resolve(sig, order):
    """문서의 관습 순서대로 훑어 한 칸으로 떨어지는 첫 신호를 쓴다."""
    for name in order:
        picks = sig.get(name)
        if picks and len(picks) == 1:
            return picks[0], name
    # 한 칸으로 안 떨어진다 — 어느 신호든 켜진 칸을 모아 검수로 넘긴다.
    allp = sorted({i for picks in sig.values() for i in picks})
    fired = [n for n in order if sig.get(n)]
    return None, (allp, fired)


def parse_part3(doc):
    """PART3 102문항 채점.

    Returns: (answers, review, convention)
      answers:    {"A1": 3, "A2": 3, ...}  (판정된 문항만; 미판정은 없음)
      review:     [{"code","reason","cells","picked"}]  검수 필요 목록
      convention: 이 문서가 쓴 표기 관습 (어느 신호가 몇 행을 설명했는가)
    """
    answers = {}
    review = []
    seen = set()
    windows = []

    for table in _iter_tables(doc):
        rows = _question_rows(table)
        if not rows:
            continue
        start = _answer_window([cells for _, cells in rows])
        for code, cells in rows:
            if code in seen:
                continue  # 병합/중복 행 방지
            seen.add(code)
            if start is None:
                # 예전에는 여기서 조용히 넘어갔다. 그 결과 102문항이 통째로
                # 사라졌는데 검수 목록은 비어 있었다. 이제는 남긴다.
                review.append({"code": code, "reason": "응답칸을 찾지 못함",
                               "cells": [_cell_text(c) for c in cells[1:]],
                               "picked": []})
                continue
            label = " ".join(_cell_text(c) for c in cells[1:start])
            windows.append((code, cells[start:start + SCALE_MAX], label))

    # 문항 글에 점수를 적는 표기인지 문서 전체에서 먼저 정한다. 과반에 못 미치면
    # 신호를 끈다 — 다른 문서에서 우연히 걸린 한두 행이 답 행세를 하지 않도록.
    written = [_written_value(lab) for _, _, lab in windows]
    if sum(v is not None for v in written) < WRITTEN_MIN_RATIO * len(windows):
        written = [None] * len(windows)

    # 표기 관습을 먼저 배우고(문서 전체), 그 다음에 행별로 판정한다.
    sigs = [_signals(w, v) for (_, w, _), v in zip(windows, written)]
    order, cover = _convention(sigs)
    for (code, window, _), sig in zip(windows, sigs):
        picked, how = _resolve(sig, order)
        if picked is not None:
            answers[code] = picked + 1      # 점수는 글자가 아니라 위치에서
        else:
            allp, fired = how
            review.append({
                "code": code,
                "reason": "미표기" if not allp else "복수표기",
                "cells": [_cell_text(c) for c in window],
                "picked": [p + 1 for p in allp],
                "signals": fired,
            })
    return answers, review, {"order": order, "coverage": cover}


def parse_part1(doc):
    """PART1 업체 기본정보 → {라벨: 값text}. 표에서 '① 업체명' 형태의 행 수집."""
    info = {}
    label_re = re.compile(r"^\s*[①②③④⑤⑥⑦⑧⑨⑩]\s*(.+)$")
    for table in _iter_tables(doc):
        for row in table.rows:
            cells = row.cells
            if len(cells) < 2:
                continue
            lm = label_re.match(_cell_text(cells[0]))
            if not lm:
                continue
            label = lm.group(1).strip()
            value = _cell_text(cells[1])
            # 체크박스형이면 선택된 항목만 추출.
            # 강조로 고른 경우가 있어 글자만이 아니라 서식까지 본다.
            selected = checked_options(cells[1])
            info[label] = {"raw": value, "selected": selected}
    return info


# 응답자가 네모를 칠하는 대신 네모 '앞'에 표시를 찍은 설문지가 있다.
#   'v □ 개인  □ 법인'  ·  '□ 식품·제조 v □ 외식'
# 이 형태를 못 읽으면 선택지가 하나도 안 잡혀 원문 전체가 값이 되고, 그 긴 칸이
# 표를 지면 밖으로 밀어 Chrome이 문서 전체를 축소한다(표지까지 작아진다).
# 표시는 홀로 선 글자일 때만 인정한다 — 항목명 안의 글자를 체크로 오인하지 않도록.
_PRE_MARK = re.compile(r"(?<![가-힣A-Za-z])[vV✓✔√∨]\s*□")

# 표시를 네모 '뒤'에 붙여 찍기도 한다 — 그것도 공백 없이 붙여서.
#   '□V 개인  □ 법인'  ·  '□V 식품·제조 □ 외식'   ← 업체44
# 공백을 두고 찍었으면(`□ V 법인`) 아래 _LONE_MARK 가 이미 잡지만, 붙여 찍으면
# 홀로 선 글자가 아니라 어느 사다리에도 걸리지 않아 PART1 두 칸이 통째로
# 미선택이 됐다. 앞의 _PRE_MARK 와 좌우가 뒤집힌 같은 규칙이므로 대칭으로 둔다.
# 마크 뒤에 글자가 이어지면(`□ VIP`) 항목명의 첫 글자이므로 표시가 아니다.
_POST_MARK = re.compile(r"□\s*(?:[✓✔√∨]|[vV](?![가-힣A-Za-z]))")

# 네모를 지우고 그 자리에 마크만 남긴 표기 — 업체14이 이 방식이다.
#   '□ 1~3년 v 3~7년 □ 7년 이상'   ← '3~7년'의 네모가 v 로 바뀌었다
# 앞이 공백(또는 칸 머리)인 마크만 본다. 항목명 안의 글자를 마크로 잘못 읽지
# 않기 위해서다. 네모가 하나도 없는 칸(자유기재)에는 쓰지 않는다.
# 마크를 항목명에 **붙여** 찍기도 한다 — '□ 3억~5억  v5억 이상'(업체05).
# 뒤에 숫자·한글이 붙으면 마크로 본다. 라틴 글자가 이어질 때만(`VIP`) 항목명의
# 첫 글자다. ✓✔√ 는 글자가 될 수 없으니 무엇이 붙든 마크다.
# ∨(U+2228, 논리합 기호)도 체크로 쓴다 — 자판의 v 대신 기호표에서 고른 것(업체35).
_LONE_MARK = re.compile(r"(?:(?<=\s)|^)(?:[✓✔√∨]|[vV](?![A-Za-z]))")

# 칠한 네모 뒤에 마크를 **덧찍기도** 한다 — '▣∨ 있음'(업체35).
# 네모가 이미 골랐으니 마크는 군더더기인데, 그대로 두면 항목명이 '∨ 있음'이 되어
# 3장 보유 자산 집계('있음'·'등록'·'출원중')에서 빠진다. 항목명 머리의 마크를 걷는다.
# 규칙은 _LONE_MARK 와 같다 — 라틴 글자가 이어지면(`VIP`) 항목명의 첫 글자다.
_MARK_HEAD = re.compile(r"^(?:[✓✔√∨]|[vV](?![A-Za-z]))\s*")

# 네모를 칠하는 대신 다른 글자로 갈아 끼운 경우. PART3와 같은 갈래다.
_ALT_CHECKED = "☑☒▣◼◾●◉■✔✓"


def _run_marked(run):
    """이 글자토막이 형광·음영으로 강조돼 있는가.

    업체46는 고른 네모에 음영을, 업체34는 형광을 입혔다. 둘 다 '□' 글자
    자체는 그대로라 글자만 읽으면 아무것도 안 골라진 것처럼 보인다.
    """
    rpr = run.find(qn("w:rPr"))
    if rpr is None:
        return False
    h = rpr.find(qn("w:highlight"))
    if h is not None and (h.get(qn("w:val")) or "none") != "none":
        return True
    shd = rpr.find(qn("w:shd"))
    if shd is not None:
        fill = (shd.get(qn("w:fill")) or "").upper()
        if fill not in ("", "AUTO", "FFFFFF"):
            return True
    return False


def _checkbox_text(cell):
    """체크박스 칸을 '■/□만 남은 평문'으로 정규화해서 돌려준다.

    강조(형광·음영)된 네모는 칠해진 네모로 바꿔 놓는다. 이렇게 해두면 아래
    _extract_checked 는 표기 방식을 몰라도 된다.
    """
    parts = []
    for run in cell._tc.iter(qn("w:r")):
        txt = _run_text(run)
        if txt and _run_marked(run):
            txt = txt.replace(UNCHECKED_BOX, CHECKED_BOX)
        parts.append(txt)
    return _INVISIBLE.sub("", "".join(parts)).replace("\xa0", " ")


# ── 도형으로 표시한 칸 ────────────────────────────────────────────
# 업체50 설문지는 네모를 칠하는 대신 그 위에 동그라미를 그렸다. 글자도 서식도
# 그대로라 앞의 방법으로는 아무것도 안 잡힌다. 도형은 문단 맨 앞에 매달려 있어
# 글자 위치로도 알 수 없고, 남는 단서는 절대 좌표(margin-left)뿐이다.
#
# 그래서 네모들의 x좌표를 글자 폭으로 추정해 가장 가까운 네모에 붙인다. 추정이
# 섞이므로 **확실할 때만** 쓴다 — 2순위 네모보다 이만큼 더 가깝지 않으면 포기하고
# 검수로 넘긴다. 틀린 값이 조용히 실리는 것보다 빈칸이 낫다.
SHAPE_MARGIN_PT = 8.0

_MARGIN_LEFT_RE = re.compile(r"margin-left:([-\d.]+)pt")


def _run_font_pt(run, default=10.0):
    rpr = run.find(qn("w:rPr"))
    if rpr is not None:
        sz = rpr.find(qn("w:sz"))
        if sz is not None:
            try:
                return float(sz.get(qn("w:val"))) / 2.0
            except (TypeError, ValueError):
                pass
    return default


def _box_positions(cell):
    """칸 안 네모들의 (추정 x좌표, 글자순번). 전각은 한 칸, 반각은 반 칸으로 센다."""
    x, pos = 0.0, []
    idx = 0
    for run in cell._tc.iter(qn("w:r")):
        sz = _run_font_pt(run)
        for node in run.iter(qn("w:t")):
            for ch in (node.text or ""):
                if ch in (UNCHECKED_BOX, CHECKED_BOX):
                    pos.append((x, idx))
                x += sz if unicodedata.east_asian_width(ch) in ("W", "F") else sz * 0.5
                idx += 1
    return pos


def _shape_x(cell):
    """칸에 그려진 도형의 x좌표(pt). 없으면 None."""
    m = _MARGIN_LEFT_RE.search(etree.tostring(cell._tc).decode())
    return float(m.group(1)) if m else None


def _checked_by_shape(cell, text):
    """도형이 가리키는 항목명. 특정할 수 없으면 None."""
    sx = _shape_x(cell)
    if sx is None:
        return None
    pos = _box_positions(cell)
    if len(pos) < 2:
        return None
    dist = sorted((abs(px - sx), i) for i, (px, _) in enumerate(pos))
    if dist[1][0] - dist[0][0] < SHAPE_MARGIN_PT:
        return None                      # 두 네모 사이 — 어느 쪽인지 못 정한다
    opts = re.findall(r"[□■]\s*([^□■]*)", text)
    k = dist[0][1]
    if k >= len(opts):
        return None
    name = opts[k].strip()
    return name or None


def _extract_checked(text):
    """'■ 개인  □ 법인' → ['개인'] 형태로 선택 항목 리스트 추출.
    체크박스가 없으면 [] (자유기재)."""
    text = _PRE_MARK.sub(CHECKED_BOX, text or "")
    text = _POST_MARK.sub(CHECKED_BOX, text)
    for ch in _ALT_CHECKED:
        text = text.replace(ch, CHECKED_BOX)
    if UNCHECKED_BOX in text:            # 네모가 있는 칸에서만 (자유기재 제외)
        text = _LONE_MARK.sub(CHECKED_BOX, text)
    if UNCHECKED_BOX not in text and CHECKED_BOX not in text:
        return []

    tokens = re.findall(r"([□■])\s*([^□■]*)", text)
    out = []
    for box, name in tokens:
        name = _MARK_HEAD.sub("", name.strip()).strip()
        if box == CHECKED_BOX and name:
            out.append(name)
    if out:
        return out

    # 칠해진 네모가 없다 → 고른 항목의 네모를 아예 지운 경우일 수 있다.
    #   '개인  □ 법인  □ 예비창업자(미창업)'   ← '개인'의 네모가 사라졌다
    # 네모 없이 홀로 남은 항목명을 선택으로 읽는다. 두 칸 이상 벌어진 자리에서만
    # 끊어 항목명 안의 공백을 잘못 쪼개지 않는다.
    orphans = []
    head = text.split(UNCHECKED_BOX, 1)[0].strip()
    if head:
        orphans.append(head)
    for _, name in tokens:
        orphans += _split_gaps(name)[1:]
    return [o for o in orphans if _WORDY.search(o)]


# 항목명은 글자나 숫자를 품는다. 괄호짝·밑줄만 남은 조각은 항목이 아니다.
_WORDY = re.compile(r"[0-9A-Za-z가-힣]")

_OPEN, _CLOSE = "([{（［〔", ")]}）］〕"


def _split_gaps(name):
    """두 칸 이상 벌어진 자리에서 끊는다. 다만 **괄호 안은 끊지 않는다.**

    '□ 기타(                    )' 의 밑줄 빈칸은 항목이 갈린 자리가 아니라
    적어 넣으라고 비워 둔 자리다. 여기서 끊으면 닫는 괄호 하나가 고른 항목으로
    올라온다(업체17 업종). 서식에 적어 넣는 칸이 있는 한 어느 업체에서도 난다.
    """
    out, buf, depth = [], [], 0
    i, n = 0, len(name)
    while i < n:
        ch = name[i]
        if ch in _OPEN:
            depth += 1
        elif ch in _CLOSE:
            depth = max(0, depth - 1)
        if depth == 0 and ch.isspace():
            j = i
            while j < n and name[j].isspace():
                j += 1
            if j - i >= 2:
                out.append("".join(buf))
                buf, i = [], j
                continue
        buf.append(ch)
        i += 1
    out.append("".join(buf))
    return [c.strip() for c in out if c.strip()]


def checked_options(cell):
    """체크박스 칸 → 선택된 항목 리스트. 표기 방식을 순서대로 훑는다.

        1) 칠한 네모(■ ☑ …) · 네모 앞 표시(v □) · 네모를 지운 항목
        2) 강조(형광·음영)한 네모
        3) 네모 위에 그린 도형 — 확실할 때만

    PART1(업체 정보)과 PART2(브랜드 자산 보유)가 같은 서식이라 같은 사다리를 쓴다.
    """
    text = _checkbox_text(cell)          # 강조 네모를 ■ 로 바꿔 온다 (1·2단계)
    sel = _extract_checked(text)
    if sel:
        return sel
    name = _checked_by_shape(cell, text)  # 3단계
    return [name] if name else []


def parse_part2(doc):
    """PART2 브랜드 자산 → [{asset, owned(bool/str), usage(int|None)}].
    행 예: '브랜드 스토리·핵심 메시지 | ■ 있음 □ 없음 | ①..⑤(③V)'"""
    assets = []
    for table in _iter_tables(doc):
        # 헤더에 '보유 여부'가 있는 표만 대상
        header = " ".join(_cell_text(c) for c in table.rows[0].cells) if table.rows else ""
        if "보유" not in header and "활용" not in header:
            continue
        rows = []
        for row in table.rows[1:]:
            cells = row.cells
            if len(cells) < 2:
                continue
            asset = _cell_text(cells[0])
            if not asset or "브랜드 자산" in asset:
                continue
            rows.append((asset, cells))
        # 활용 수준 칸도 PART3와 똑같은 ①~⑤ 다섯 칸이다 — 같은 규칙으로 읽는다.
        # 관습도 같은 방식으로 배운다. 다만 10행뿐이라 PART3만큼 표본이 크지 않다.
        start = _answer_window([c for _, c in rows if len(c) >= SCALE_MAX + 1])
        wins = [cells[start:start + SCALE_MAX]
                if start is not None and len(cells) >= start + SCALE_MAX else None
                for _, cells in rows]
        sigs = [_signals(w) if w else {} for w in wins]
        order, _ = _convention([s for s in sigs if s])
        for (asset, cells), sig, w in zip(rows, sigs, wins):
            owned_sel = checked_options(cells[1])
            usage = None
            if w:
                picked, _how = _resolve(sig, order or list(SIGNAL_NAMES))
                if picked is not None:
                    usage = picked + 1
            assets.append({
                "asset": asset,
                "owned": owned_sel[0] if owned_sel else None,
                "usage": usage,
            })
    return assets


_SUMMARY_DIM = re.compile(r"^([A-Q])\.\s")
_SUMMARY_NUM = re.compile(r"^\d+(?:\.\d+)?$")


def parse_part3_summary(doc):
    """조사자가 직접 채운 채점 요약표를 읽는다.

    설문지 끝에 '영역 | 차원 | 합계(30) | 평균(5) | 강·약점' 표가 있고, 조사자가
    손으로 채워 넣는다. 두 가지에 쓴다.

    1) **'미응답' 선언.** 업체06는 I·L·P·Q 네 차원을 의도적으로 비우고
       요약표에 '미응답'이라고 적었다. 이것이 있으면 파싱 실패가 아니다 —
       검증이 치명으로 막지 않아야 한다. 빈칸은 선언으로 보지 않는다.
       기존 3개 업체는 요약표를 아예 안 채웠고, 그것을 미응답으로 오인하면 안 된다.

    2) **교차검증.** 조사자 손계산과 코드 채점을 맞춰본다. 실제로 이 대조가
       업체43 L차원 오독(합계 21 vs 17)을 잡아냈다. 50부에서 눈으로 못 보는
       판독 오류를 걸러내는 유일한 외부 근거다.

    **점수는 여기서 가져오지 않는다.** 점수는 코드가 정한다(CLAUDE.md 절대 규칙).
    이 표는 대조용일 뿐이다.
    """
    for table in _iter_tables(doc):
        header = [_cell_text(c) for c in table.rows[0].cells] if table.rows else []
        if not (any("합계" in h for h in header) and any("평균" in h for h in header)):
            continue
        declared_blank, declared = [], {}
        for row in table.rows[1:]:
            cs = [_cell_text(c) for c in row.cells]
            if len(cs) < 4:
                continue
            m = _SUMMARY_DIM.match(cs[1] or "")
            if not m:
                continue
            code = m.group(1)
            if any("미응답" in c for c in cs):
                declared_blank.append(code)
            elif _SUMMARY_NUM.match(cs[2] or "") and _SUMMARY_NUM.match(cs[3] or ""):
                declared[code] = {"total": int(float(cs[2])), "avg": float(cs[3])}
        return {"declared_blank": declared_blank, "declared": declared}
    return {"declared_blank": [], "declared": {}}


def parse_survey(path):
    doc = open_docx(path)
    answers, review, convention = parse_part3(doc)
    summary = parse_part3_summary(doc)

    # 조사자가 '미응답'이라고 적은 차원의 문항은 검수 목록에서 뺀다.
    # 안 쓴 것을 문항마다 '미표기'로 24건 늘어놓으면, 정작 봐야 할 검수 항목이
    # 묻힌다. 미응답 사실 자체는 verify.py가 한 줄로 알린다.
    blank = set(summary.get("declared_blank") or [])
    if blank:
        review = [r for r in review if r["code"][0] not in blank]

    return {
        "part1_info": parse_part1(doc),
        "part2_assets": parse_part2(doc),
        "part3_answers": answers,
        "part3_review": review,
        "part3_convention": convention,
        "part3_summary": summary,
    }


if __name__ == "__main__":
    import sys, json
    r = parse_survey(sys.argv[1])
    print(f"PART3 채점: {len(r['part3_answers'])}/102, 검수필요 {len(r['part3_review'])}건")
    print(json.dumps(r["part3_review"], ensure_ascii=False, indent=2))
