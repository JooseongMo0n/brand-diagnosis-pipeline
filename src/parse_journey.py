# -*- coding: utf-8 -*-
"""정성조사 고객여정지도(.docx) 파서.

표가 두 종류다. 교수 5인이 서식을 나눠 쓰면서 갈렸다.

A-type — 여정 격자
    구분 | Pre Pre Pre | During During During | Post Post ...
    고객 행동 / 터치포인트 / 고객 감정 / 불편한 점 / 개선 아이디어
    감정은 네 줄에 걸친 '밴드'로 그려지고 칸마다 맨숫자가 하나 적힌다.
    단계마다 열이 하나씩이라 이것이 곧 감정 곡선이다.
    A-type이 여러 개면 여정도 여러 개다(업체49 — 1회 체험·개인·그룹).
    A-type을 구간별로 쪼개 여러 표에 담은 문서도 있다(업체01).
    전체 격자 한 표 **와** 그것을 구간별로 쪼갠 표를 함께 실은 문서도 있다
    (업체42·업체02·researcher_b 서식). 여정은 하나다.

    되풀이한 표가 늘 같은 글자인 것은 아니다. 격자에 한 줄로 적고 구간별
    표에서 같은 구간을 열 배 길이의 산문으로 다시 쓴 문서가 있고(업체20),
    아예 채우지 않고 라벨만 남긴 문서도 있다(업체11). 글자로 대조하면
    같은 여정이 '여정1·여정2'로 두 번 실린다 — 그래서 모양으로도 가른다.
    아래 `_merge_tables` 참고.

B-type — 구간 심화
    구분 | Pre            (한 열)
    고객 행동·터치포인트가 불릿 목록이고, 감정 자리에 네 줄의 산문이 들어간다.
        감정(가설): 3/5 — …
        진단 근거: 설문 L 3.0(L1=4), M 2.2 / 인터뷰 3-1…
        내부 진단: …
        검증 필요: …
    이것은 **여정이 아니라 A-type 한 구간의 해설**이다. 곡선을 새로 그리면
    같은 여정이 두 번 실린다.

두 유형을 가르는 기준
---------------------
행 라벨은 믿을 수 없다. 여덟 문서는 '고객 감정'인데 한 문서는 '진단·검증'이다.
대신 **칸 안의 산문 라벨**('감정:' '진단 근거:' '내부 진단:' '검증 필요:')을 본다.
이것은 B-type에만 있고, 행 라벨과 열 수에 상관없이 붙어 있다.

감정을 읽는 법도 유형마다 다르다
-------------------------------
A-type은 맨숫자를 읽는다. B-type은 **'감정'으로 시작하는 줄에서만** 읽는다.
예전에는 감정 라벨이 붙은 네 줄을 모두 훑어 마지막 숫자를 취했는데, 그러면
'진단 근거: 설문 P 2.2, Q 1.0' 같은 해설의 **설문 점수를 감정으로 집어간다.**
업체50이 실제로 Pre 3·During 4·Post 4 인데 4·2·2 로 읽혔다.

감정 칸을 아예 산문으로 적는 서식이 오히려 다수다(researcher_a·researcher_b). 그 문장
안의 수량도 점수로 집힌다 — '3대째라 궁금하다' 같은 문장의 3, '3번째 조각에서'의 3.
점수는 홀로 서고 수량에는 단위가 붙으므로, **글자가 붙은 숫자는 읽지 않는다.**
"""
import re
from docx.oxml.ns import qn
from .opendoc import open_docx
from docx.table import Table
from docx.text.paragraph import Paragraph

# B-type 심화표의 산문 라벨. 이것이 유형을 가르는 표지다.
_B_LABEL = re.compile(r"^(감정|진단\s*근거|내부\s*진단|검증\s*필요)\s*[:：(]")

# '감정(대표자 관찰 기반 가설): 3/5 — …' 에서 3을 꺼낸다.
# 'N/5' 꼴을 먼저 찾고, 없으면 콜론 뒤 첫 숫자를 쓴다
# ('감정(가설): 구매·배송 3 → 제품 사용 4' 처럼 /5 없이 쓴 문서가 있다).
_EMO_DECL = re.compile(r"^감정[^:：]*[:：]\s*(?:.*?([1-5])\s*/\s*5|.*?([1-5])(?!\d))")

# A-type 밴드의 맨숫자. 'M4=1' 이나 'B 2.2' 같은 코드·소수점에 붙은 숫자는 뺀다.
#
# **글자가 붙은 숫자도 점수가 아니다.** 감정 칸을 산문으로 적는 서식이 있고
# (researcher_a·researcher_b), 그 문장 안의 수량이 점수로 집힌다 — 업체11은
# 인용문 속 '3대째'의 3이 Pre 감정 3점이 되어, 나머지 두 구간이 비었는데도
# 곡선의 근거가 있는 것처럼 보였다. 점수는 홀로 서고 수량에는 단위가 붙는다
# ('3대째'·'3번째'·'1호점'). 인용문 끝에 점수를 적는 문서(업체01
# '"좋다." 4')는 숫자 앞뒤가 공백이라 그대로 읽힌다.
_BARE_SCORE = re.compile(r"(?<![\w=.])([1-5])(?![\w.])")

_NOTE_KEYS = ("감정", "진단 근거", "내부 진단", "검증 필요")


# 서식이 칸 앞에 박아 둔 안내 라벨만 남은 줄('오프라인:' · '온라인 :').
# 조사자가 적은 내용이 아니므로 '비었는가'를 볼 때 걷어낸다.
_LABEL_ONLY = re.compile(r"^[^:：\n]{0,12}[:：]\s*$", re.M)


def _blank(stage):
    """내용이 한 글자도 없는 구간.

    서식을 받아만 두고 채우지 않은 표가 온다 — 업체11은 구간별 표 셋이
    전부 '오프라인:' 라벨뿐이었고, 그것이 빈 여정 하나로 지면에 실렸다.
    """
    for k in ("action", "touchpoint", "pain", "idea"):
        if re.sub(r"\s+", "", _LABEL_ONLY.sub("", str(stage.get(k) or ""))):
            return False
    return True



def _txt(cell_or_par):
    return cell_or_par.text.replace("\xa0", " ").replace("\n", " ").strip()


def _row_label(row):
    return _txt(row.cells[0])


# 표준 행 라벨. 39개 문서에서 센 것이다 — '고객의 불편한 점' 126행,
# '터치포인트 (접점)' 126행, '고객 행동'·'개선 아이디어' 각 127행, '고객 감정' 306행.
_STD_LABELS = ("구분", "고객행동", "터치포인트(접점)", "고객의불편한점",
               "개선아이디어", "고객감정", "고객감정(가설)")


def _norm(s):
    return s.replace(" ", "").replace("\n", "")


def _blocks_of(table):
    """행을 '구획'으로 묶는다. 대개 한 행이 한 구획이다.

    라벨을 한 칸에 다 적지 않고 **두 행에 나눠 적은** 문서가 있다. 업체33
    여정지도는 '고객의 불편한 점'을 '고객의' / '불편한 점' 으로 끊고 항목도
    한 행에 하나씩 담았다. 행 하나만 집으면 둘째 항목만 남는다.

    이어 붙인 라벨이 표준 라벨과 **꼭 같을 때만** 묶는다. 느슨하게 두면
    '핵심 질문'(127행)이 뒤따르는 '고객 행동'에 딸려 들어가 38부가 함께
    망가진다 — 표기를 열거하지 않는 것과 같은 갈래로, 근거는 그 문서가 아니라
    39개 문서에서 센 표준 라벨이다.
    """
    rows = list(table.rows)
    out, i = [], 0
    while i < len(rows):
        lab = _norm(_row_label(rows[i]))
        if (i + 1 < len(rows) and lab and lab not in _STD_LABELS
                and _norm(lab + _row_label(rows[i + 1])) in _STD_LABELS):
            out.append(rows[i:i + 2])
            i += 2
        else:
            out.append([rows[i]])
            i += 1
    return out


def _find_block(table, keyword):
    """라벨에 keyword 가 든 구획. 구획이 한 행이면 예전 _find_row 와 같다."""
    for blk in _blocks_of(table):
        if keyword in _norm("".join(_row_label(r) for r in blk)):
            return blk
    return None


def _lines(cell):
    """칸의 줄 구조를 살린 글자.

    원본은 한 칸에 여러 줄을 불릿처럼 적는다('… 정보를 검색함' / '원료와 전 성분을
    확인함' / …). 한 줄로 이어 붙이면 문장 경계가 사라져 읽을 수 없는 덩어리가
    된다. 판정에 쓰는 값은 여전히 `_txt`(한 줄)로 읽는다 — 줄바꿈이 섞이면
    행 라벨 대조('고객감정')가 어긋난다."""
    out = []
    for par in cell.paragraphs:
        t = par.text.replace("\xa0", " ").strip()
        if t:
            out.append(t)
    return "\n".join(out)


def _row_values(row, ncols, lines=False):
    """1열(라벨) 이후의 값들을 ncols 개수만큼 반환. 행 하나를 볼 때 쓴다."""
    read = _lines if lines else _txt
    vals = [read(c) for c in row.cells[1:1 + ncols]]
    while len(vals) < ncols:
        vals.append("")
    return vals


def _block_values(block, ncols, lines=False):
    """구획의 1열(라벨) 이후 값들을 ncols 개수만큼. 여러 행이면 줄로 잇는다."""
    read = _lines if lines else _txt
    vals = []
    for k in range(ncols):
        parts = []
        for row in block:
            cells = row.cells[1:1 + ncols]
            if k < len(cells):
                t = read(cells[k]).strip()
                if t:
                    parts.append(t)
        vals.append("\n".join(parts))
    return vals


def _table_kind(table):
    """A(여정 격자) / B(구간 심화) 판정."""
    for row in table.rows:
        for cell in row.cells:
            if _B_LABEL.match(_txt(cell)):
                return "B"
    return "A"


def _emotions_A(table, ncols):
    """A-type: '고객 감정' 밴드의 맨숫자를 열별로 취합."""
    emotions = [None] * ncols
    for row in table.rows:
        if "고객감정" not in _row_label(row).replace(" ", ""):
            continue
        for i, v in enumerate(_row_values(row, ncols)):
            hits = _BARE_SCORE.findall(v)
            if hits:
                emotions[i] = int(hits[-1])
    return emotions


def _notes_B(table, ncols):
    """B-type: 산문 라벨별로 칸을 모은다. 감정은 '감정' 줄에서만 읽는다."""
    notes = [{} for _ in range(ncols)]
    emotions = [None] * ncols
    for row in table.rows:
        for i, v in enumerate(_row_values(row, ncols)):
            m = _B_LABEL.match(v)
            if not m:
                continue
            key = m.group(1).replace(" ", "")
            key = next((k for k in _NOTE_KEYS if k.replace(" ", "") == key), key)
            notes[i][key] = v
            if key == "감정":
                em = _EMO_DECL.match(v)
                if em:
                    emotions[i] = int(em.group(1) or em.group(2))
    return emotions, notes


def _clean(x):
    return "" if x.strip() in ("-", "") else x.strip()


# 격자의 '꼬리' 행들. 고객 행동 없이 이것만 든 표는 쪼개진 격자의 뒤쪽이다.
_TAIL_KEYS = ("고객감정", "터치포인트", "접점", "불편", "개선")


def _read_tail(table, ncols):
    """표에서 접점·불편·개선·감정만 읽는다. 격자와 이어붙일 때도 쓴다."""
    touch = _find_block(table, "터치포인트") or _find_block(table, "접점")
    pain = _find_block(table, "불편")
    idea = _find_block(table, "개선")
    kind = _table_kind(table)
    if kind == "B":
        emotions, notes = _notes_B(table, ncols)
    else:
        emotions, notes = _emotions_A(table, ncols), [{} for _ in range(ncols)]
    return {
        "touchpoint": _block_values(touch, ncols, lines=True) if touch else [""] * ncols,
        "pain": _block_values(pain, ncols, lines=True) if pain else [""] * ncols,
        "idea": _block_values(idea, ncols, lines=True) if idea else [""] * ncols,
        "emotion": emotions,
        "notes": notes,
        "kind": kind,
    }


def _is_continuation(table, ncols):
    """격자가 두 표로 쪼개진 문서의 **뒤 표**인가.

    업체33 여정지도는 구분·핵심질문·고객행동·터치포인트를 한 표에, 고객감정·
    고객의 불편한 점·개선 아이디어를 그 다음 표에 담았다. 뒤 표에는 '고객 행동'
    행이 없어 통째로 버려졌고, 감정·불편·개선 세 칸이 **소리 없이 비어 나갔다.**
    쪽이 넘어가는 자리에서 표를 끊으면 생기는 모양이라 남은 배치에서도 나온다.

    직전 표와 **열 수가 같을 때만** 이어 붙인다. 여정 안내표('5단계 정의')처럼
    우연히 '접점'이 든 표를 끌어오지 않기 위해서다. 대조를 직전 것으로 한정하는
    규율은 되풀이 판정과 같은 갈래다.
    """
    if _find_block(table, "고객행동") is not None:
        return False
    if not table.rows or len(table.rows[0].cells) - 1 != ncols:
        return False
    return any(_find_block(table, k) is not None for k in _TAIL_KEYS)


def _absorb_tail(stages, notes, table):
    """쪼개진 격자의 뒤 표를 직전 격자의 구간에 채워 넣는다."""
    tail = _read_tail(table, len(stages))
    for i, st in enumerate(stages):
        for key in ("touchpoint", "pain", "idea"):
            add = _clean(tail[key][i])
            if add:
                st[key] = _merge_cell(st.get(key), add)
        if st.get("emotion") is None and tail["emotion"][i] is not None:
            st["emotion"] = tail["emotion"][i]
    for i, nt in enumerate(tail["notes"]):
        if nt and i < len(notes):
            notes[i] = {**(notes[i] or {}), **nt}


def _read_table(table):
    """표 하나 → (kind, stages, notes). 여정 표가 아니면 None."""
    action = _find_block(table, "고객행동")
    if action is None:
        return None
    steps = [_lines(c) for c in action[0].cells[1:]]
    while steps and steps[-1] == "":
        steps.pop()
    ncols = len(steps)
    if ncols == 0:
        return None
    if len(action) > 1:                      # 라벨이 두 행에 걸친 경우
        steps = _block_values(action, ncols, lines=True)

    phase = _find_block(table, "구분")
    phases = _block_values(phase, ncols) if phase else [""] * ncols
    tail = _read_tail(table, ncols)

    stages = []
    for i in range(ncols):
        stages.append({
            "phase": phases[i],
            "action": steps[i],
            "touchpoint": _clean(tail["touchpoint"][i]),
            "emotion": tail["emotion"][i],
            "pain": _clean(tail["pain"][i]),
            "idea": _clean(tail["idea"][i]),
        })
    return tail["kind"], stages, tail["notes"]


# 나열을 끊는 기호. 지문을 만들 때 여기서 항목을 가른다.
#
# 같은 여정을 격자에 한 번, 구간별 표에 한 번 적으면서 **나열 표기와 차례가
# 어긋난** 문서가 있다(업체09).
#
#   격자    ●리뷰 작성 ●인스타그램에 공유/태그 ●사용 후 변화 체감 후 …
#   쪼갠 표  리뷰 작성, 인스타그램에 공유/태그, 사용 후 변화 체감 후 …
#
#   격자    네이버 쇼핑 검색광고, 인스타그램 피드/릴스, …
#   쪼갠 표  인스타그램 피드/릴스, 네이버 쇼핑 검색광고, …
#
# 낱말은 하나도 다르지 않은데 지문이 갈려 중복이 걸러지지 않았고, 7장에 똑같이
# 생긴 감정 그림과 판독 문장이 두 번 실렸다. 나열 기호와 차례는 내용이 아니다.
#
# `·` 와 `/` 는 여기 넣지 않는다 — '사용·체감', '피드/릴스'처럼 **낱말 안**에
# 쓰인다. 그것으로 끊으면 항목이 부스러져 서로 다른 칸이 같아 보일 수 있다.
_LISTSPLIT = re.compile(r"[●○◦•,、;]+|\n+")


def _sig(stage):
    """구간의 내용 지문 — 같은 구간이 두 번 실렸는지 보는 데만 쓴다.

    칸마다 나열을 항목으로 끊고 **모둠**으로 본다. 공백과 나열 기호, 적은
    차례는 표기이지 내용이 아니기 때문이다.

    지문은 대조에만 쓴다 — 원문은 건드리지 않는다. 보고서에는 대표가 적은
    그대로, 적은 차례대로 실린다.
    """
    parts = []
    for k in ("phase", "action", "touchpoint", "pain", "idea"):
        items = _LISTSPLIT.split(str(stage.get(k) or ""))
        items = [re.sub(r"\s+", "", it) for it in items]
        parts.append("+".join(sorted(it for it in items if it)))
    return "|".join(parts)


# 합치기 판정에서만 쓰는 구분자. `_LISTSPLIT` 에 **여러 칸 띄어쓰기**를 더했다.
#
# 줄바꿈이 유실된 채로 온 칸이 있다. 업체09 구간 표의 접점은
# '인스타그램 피드/릴스        네이버 쇼핑검색광고        스마트스토어 상세페이지'
# 처럼 공백만으로 나열돼 있어 한 항목으로 읽혔고, 그래서 격자와 다른 내용으로
# 판정돼 같은 접점이 두 번 실렸다. 낱말 사이의 한 칸과 구분되도록 셋 이상만 본다.
#
# 지문(`_sig`)에는 넣지 않는다 — 그쪽은 되풀이 여부를 가르는 자리라 기준이
# 흔들리면 안 되고, 이 완화는 '합쳐도 되는가'를 볼 때만 필요하다.
_ITEMSPLIT = re.compile(r"[●○◦•,、;]+|\n+|[ \t\u3000]{3,}")


def _items(text):
    """칸의 나열을 항목 모둠으로 — 표기와 차례를 뺀 '적힌 것'만 남긴다."""
    return {re.sub(r"\s+", "", it) for it in _ITEMSPLIT.split(str(text or ""))
            if it.strip()}


def _merge_cell(cur, add):
    """같은 구간의 두 칸을 합친다. 조사자가 적은 것을 하나도 잃지 않는 것이 기준.

    격자와 구간별 표는 되풀이이면서 **보완 관계**다. 조사자가 한쪽에만 적은
    칸이 있고(업체20 Pre의 접점·개선), 같은 칸에 서로 다른 것을 적기도
    한다(업체03 During — 격자는 '대기 시간', 구간 표는 '포장 가격').

    처음에는 **빈 칸만** 메웠는데, 그러면 격자가 차 있을 때 구간 표의 다른
    내용이 통째로 버려졌다. 업체03의 포장 문제와 그 개선안,
    업체48의 응대 부담이 그렇게 사라졌다. 되풀이를 지우려다
    조사자가 적은 것을 지우는 것은 앞뒤가 바뀐 일이다.

    - 새 것이 이미 다 들어 있으면 그대로 둔다. 업체48 Pre 접점이 그 경우다
      ('네이버 스마트플레이스' / '네이버 스마트 플레이스' — 띄어쓰기만 다르다).
      항목 모둠으로 보므로 나열 기호·차례·공백 차이는 같은 것으로 읽힌다.
    - 새 것이 더 넓으면 그것으로 바꾼다. 덮는 것이 아니라 넓히는 것이라 잃는
      말이 없다.
    - 둘 다 상대에 없는 말이 있으면 **이어 싣는다.** 어느 쪽이 맞는지 코드가
      정할 수 없으니 둘 다 남기고, 판단은 읽는 사람에게 맡긴다.

    어느 경우에도 낱말을 고르거나 다시 쓰지 않는다 — 대표가 적은 그대로,
    적은 차례대로 실린다.
    """
    cur, add = str(cur or "").strip(), str(add or "").strip()
    if not add:
        return cur
    if not cur:
        return add
    ci, ai = _items(cur), _items(add)
    if ai <= ci:
        return cur
    if ci <= ai:
        return add
    return cur + "\n" + add


def _fill_blanks(journey, stage):
    """되풀이 표의 값을 격자의 같은 구간에 합친다 — `_merge_cell` 참고."""
    for st in journey["stages"]:
        if st["phase"] != stage["phase"]:
            continue
        for k in ("action", "touchpoint", "pain", "idea"):
            st[k] = _merge_cell(st.get(k), stage.get(k))
        if st.get("emotion") is None and stage.get("emotion") is not None:
            st["emotion"] = stage["emotion"]


def _merge_tables(blocks):
    """표 단위로 읽은 결과를 '여정' 단위로 묶는다.

    A-type만 여정이 된다.
      · 제목이 있는 A-type       → 새 여정 (업체49)
      · 제목 없는 A-type         → 직전 여정에 이어 붙인다. 단 이미 쓰인
                                  구간과 겹치면 별개 여정으로 본다(업체01는
                                  Pre·During·Post 표가 겹치지 않아 하나로 합쳐진다)
      · B-type                   → 여정이 아니다. 직전 여정의 phase_notes 로 붙인다.

    B-type만 있고 A-type이 없는 문서가 온다면 그때는 B를 여정으로 쓴다 —
    곡선이 없는 것보다 낫고, 감정도 '감정' 줄에서 제대로 읽어 두었다.
    """
    journeys = []
    pending_notes = []

    for title, kind, stages, notes in blocks:
        # 서식만 받아 두고 한 칸도 채우지 않은 표는 여정이 아니다.
        if not stages or all(_blank(st) for st in stages):
            continue
        if kind == "B":
            for st, nt in zip(stages, notes):
                pending_notes.append({**st, "notes": nt})
            continue
        phases = {s["phase"] for s in stages if s["phase"]}
        if title is None and journeys:
            prev = journeys[-1]
            # 직전 여정에 이미 실린 것과 **칸의 내용까지 같은** 표는 새 여정이
            # 아니라 같은 여정을 한 번 더 실은 것이다. 전체 격자를 싣고 같은
            # 내용을 구간별 표로 되풀이한 서식이 있다(업체42·업체02).
            # 모양으로는 구별할 수 없다 — 쪼개 담은 업체01와 똑같이 생겼다.
            #
            # 대조는 **직전 여정 안에서만** 한다. 문서 전체와 대조하면 여정이
            # 여러 개인 문서가 깨진다. 업체49는 '방문/입구', '소지품
            # 보관'이 1회 체험·개인·그룹에 똑같은 문구로 들어 있어서,
            # 전체 대조로는 뒤 여정의 구간이 통째로 지워진다.
            if all(_sig(st) in prev["_sigs"] for st in stages):
                continue
            # 되풀이한 표는 **글자를 늘려 다시 쓰기도 한다.** researcher_b 서식이
            # 그렇다 — 격자에 '고객이 맛집을 검색하고 …'라 적고, 같은
            # 구간을 구간별 표에서 열 배 길이의 산문으로 다시 썼다. 낱말이
            # 다르니 위의 지문 대조로는 걸리지 않고, 같은 여정이 '여정1·여정2'로
            # 두 번 실린다(업체20·업체45, 이미 나간 넷도 그렇다).
            #
            # 그래서 **모양**으로 가른다. 여러 구간을 한 표에 담은 격자로
            # 시작한 여정에, 한 구간짜리 표가 **이미 있는 구간**을 다시 적으면
            # 그것은 새 여정이 아니라 그 구간의 되풀이다. 쪼개 담기만 하고
            # 격자가 없는 문서(업체01)는 첫 표부터 한 구간이라 여기
            # 걸리지 않고, 여정이 여럿인 문서(업체49)는 여정마다 제목이
            # 붙어 위쪽 가지에서 갈린다.
            if len(stages) == 1 and prev["_grid"] and stages[0]["phase"] in prev["_phases"]:
                _fill_blanks(prev, stages[0])
                continue
            if prev["_title"] is None and not (prev["_phases"] & phases):
                prev["stages"].extend(stages)
                prev["_phases"] |= phases
                prev["_sigs"].update(_sig(st) for st in stages)
                continue
        journeys.append({"name": title, "stages": stages, "phase_notes": [],
                         "_title": title, "_phases": set(phases),
                         "_grid": len(stages) > 1,
                         "_sigs": {_sig(st) for st in stages}})

    if pending_notes:
        if journeys:
            # 구간 해설은 그 문서의 여정에 붙인다. 여정이 여러 개인 문서에
            # B-type이 섞인 사례는 아직 없으므로 첫 여정에 붙인다.
            journeys[0]["phase_notes"] = pending_notes
        else:
            journeys.append({"name": None,
                             "stages": [{k: v for k, v in n.items() if k != "notes"}
                                        for n in pending_notes],
                             "phase_notes": pending_notes,
                             "_title": None, "_phases": set(), "_grid": False,
                             "_sigs": set()})

    untitled = [j for j in journeys if j["_title"] is None]
    for i, j in enumerate(journeys, 1):
        if j["name"] is None:
            j["name"] = "고객여정" if len(untitled) == 1 else f"여정{i}"
        del j["_title"], j["_phases"], j["_grid"], j["_sigs"]
    return journeys


def parse_journey(path):
    doc = open_docx(path)
    blocks = []
    last_title = None
    prev = None            # 바로 앞에서 읽은 격자 (쪼개진 뒤 표를 이어 붙일 자리)

    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            t = _txt(Paragraph(child, doc))
            # 여정 제목 문단만 인정한다. 문서 상단의 안내 문단
            # ('… 1회차 사전진단 – 정성 조사 도구(Customer Journey Map)')이
            # 여정명으로 오인되지 않도록 '고객여정지도'를 포함한 문단으로 한정.
            if "고객여정지도" in t.replace(" ", "") and re.search(r"[–\-]", t):
                tail = re.split(r"[–\-]", t)[-1].strip()
                # 괄호 설명만 남는 경우(여정명 없음)는 제목 없음으로 처리
                # 문서 대제목('브랜드 경험 - 고객 여정 지도')처럼 꼬리가 다시
                # 도구 이름인 경우도 여정명이 아니다.
                norm = tail.replace(" ", "")
                if not tail or "고객여정지도" in norm or "CustomerJourneyMap" in norm:
                    tail = ""
                last_title = tail or None
        elif child.tag == qn("w:tbl"):
            table = Table(child, doc)
            read = _read_table(table)
            if read is None:
                # 쪼개진 격자의 뒤 표는 **바로 앞 표에** 이어 붙인다. 한 칸
                # 건너뛴 표까지 끌어오면 관계없는 표가 섞이므로 인접만 인정한다.
                if prev is not None and _is_continuation(table, len(prev[2])):
                    _absorb_tail(prev[2], prev[3], table)
                else:
                    prev = None
                continue
            kind, stages, notes = read
            prev = (last_title, kind, stages, notes)
            blocks.append(prev)
            last_title = None
    return _merge_tables(blocks)


if __name__ == "__main__":
    import sys, json
    r = parse_journey(sys.argv[1])
    print(json.dumps(r, ensure_ascii=False, indent=1))
