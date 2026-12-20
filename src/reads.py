# -*- coding: utf-8 -*-
"""그림 판독 한 줄.

그림 밑에 붙는 문장을 만든다. 지금까지 캡션은 '3대 영역 평균 (5.00 만점)'처럼
**무엇을 그린 그림인지**만 말했다. 그림이 **무엇을 말하는지**는 어디에도 없었고,
독자가 스스로 읽어내야 했다. 이 보고서의 독자는 대부분 고령의 소상공인이며
긴 글을 끝까지 읽지 않는다 — 문단마다 제목을 단 것과 같은 이유로, 그림에도
읽어낸 결과를 한 줄 붙인다.

문장은 AI가 아니라 데이터에서 조립한다.
  · 50개 보고서에서 같은 판독 규칙이 적용된다
  · 그림과 문장이 어긋날 수 없다 (같은 숫자를 쓰므로)
  · 비용이 들지 않는다
해석은 본문이 맡는다. 여기서는 그림에 보이는 사실만 말한다.

문체는 본문과 같다 — 평서체(~이다).
"""
import re

from .constants import DIM_CODES

BASELINE = 3.0          # 영역 판정 기준
MAX_NAMES = 3           # 동점이 많을 때 나열 한도


def _join(names):
    """이름 나열. 너무 길어지면 잘라내고 '등'을 붙인다."""
    if len(names) > MAX_NAMES:
        return " · ".join(names[:MAX_NAMES]) + " 등"
    return " · ".join(names)


# 소수점 아래는 한 자리씩 읽으므로 조사는 끝자리 하나가 정한다.
# 영·일·삼·육·칠·팔은 받침이 있고 이·사·오·구는 없다.
_DIGIT_BATCHIM = set("013678")


def _eul(num):
    """숫자 뒤 '을/를'. 끝자리를 읽은 소리의 받침으로 고른다.

    평균은 코드가 고를 수 없는 값인데 판독 문장이 '을'을 박아 두어,
    '전체 평균 3.54을 밑돈다'가 나갔다(업체35 보완본). 끝자리가
    2·4·5·9면 틀리므로 50부 중 20부가 여기 걸린다 — 업체명 뒤 '는'과
    같은 자리다(render._eun)."""
    return "을" if num[-1:] in _DIGIT_BATCHIM else "를"


def area(score):
    """3대 영역 막대 — 기준선을 충족한 영역과 가장 낮은 영역.

    **'넘는다'가 아니라 '이상'이다.** 판정은 `>= 3.0`으로 가르므로(score.py)
    평균이 기준선과 **정확히 같은** 영역도 충족 쪽에 든다. 그런데 문장이
    '넘는다'라고 쓰면 괄호 안의 숫자가 바로 옆에서 그것을 부정한다 —
    `Ⅲ. 브랜드 실행(3.00)`을 두고 '3.00을 넘으며'라고 읽히는 식이다.
    43부 중 넷이 여기에 걸린다(업체07·업체33·업체38 영역Ⅲ,
    업체21 영역Ⅰ). 기준선에 딱 걸린 영역은 판정이 갈리는 자리라 오히려
    또렷해야 하는 지면이다.
    """
    areas = [score["areas"][k] for k in ("I", "II", "III")]
    if not any(a.get("avg") for a in areas):
        return ""
    tag = lambda a: f"{a['no']}. {a['name']}({a['avg']:.2f})"
    over = [a for a in areas if (a["avg"] or 0) >= BASELINE]
    low = min(areas, key=lambda a: a["avg"] or 0)

    if len(over) == len(areas):
        return f"세 영역 모두 판정 기준 {BASELINE:.2f} 이상이며, 가장 낮은 축은 {tag(low)}이다."
    if not over:
        return f"판정 기준 {BASELINE:.2f} 이상인 영역은 없으며, 가장 낮은 축은 {tag(low)}이다."
    head = (tag(over[0]) + "뿐" if len(over) == 1
            else " · ".join(tag(a) for a in over))
    return (f"판정 기준 {BASELINE:.2f} 이상인 영역은 {head}이며, "
            f"가장 낮은 축은 {tag(low)}이다.")


def radar(score):
    """17개 차원 레이더 — 전체 평균을 밑도는 차원 수와 최저 차원."""
    dims = score.get("dimensions") or {}
    vals = [(c, dims[c]["avg"]) for c in DIM_CODES
            if dims.get(c) and dims[c].get("avg") is not None]
    if not vals:
        return ""
    mean = score["overall"]["avg"]
    below = [c for c, v in vals if v < mean]
    low = min(v for _, v in vals)
    lows = [c for c, v in vals if v == low]
    m = f"{mean:.2f}"
    return (f"{len(vals)}개 차원 중 {len(below)}개가 전체 평균 {m}{_eul(m)} 밑돈다. "
            f"가장 낮은 축은 {_join(lows)}({low:.2f})이다.")


# 라벨 앞머리의 항목 번호·불릿. 대조표는 코드가 ①②③을 **새로 매기는** 자리라
# 원문의 번호가 남아 있으면 두 번호가 겹쳐 읽힌다.
_LEAD_MARK = re.compile(r"^\s*(?:[\u2460-\u2473]|[\u25cf\u25cb\u25e6\u2022\u25aa\u2023\u00b7]"
                        r"|\d{1,2}\s*[.)]|[-\u2013\u2014])\s*")

STAGE_LABEL_MAX = 34    # 판독 문장 안에서 단계 이름 하나가 차지할 상한


def stage_label(action, limit=None):
    """'고객 행동' 칸 → 그 구간을 **가리키는 이름** 한 줄.

    이 칸은 한 구간에서 고객이 하는 일의 **목록**인 경우가 많다 — 지금 자료
    31개 업체의 칸이 줄바꿈으로 여러 항목을 담고 있다. 그런데 그림 밑 대조표와
    감정 판독 문장은 단계를 가리킬 **이름**이 필요한 자리다. 목록을 통째로
    눌러 담으면 이름이 아니라 문단이 되고, 원문의 항목 번호가 대조표 번호와
    겹쳐 읽힌다 — 업체30 대조표에 이렇게 실렸다.

        ② ⑤ 구성 선택 · 네이버페이 결제 ⑥ 발송 알림 확인 후 배송 대기 ⑦…

    구간이 적을수록 라벨 예산이 커져 더 크게 드러난다. Pre·During·Post 세
    구간짜리 서식이 researcher_a·researcher_b 20부라 드러날 자리가 넓다.

    **떼는 것은 번호뿐이다.** 한때 첫 줄만 남겨 보았으나 그것은 회귀였다 —
    줄바꿈이 항목 구분이라는 보장이 없기 때문이다. 지금 자료에만 세 가지가
    섞여 있다.

    | 줄바꿈의 뜻 | 예 |
    |---|---|
    | 항목 구분 | 업체30 `⑤ 구성 선택` + `⑥ 발송 알림 확인` |
    | 한 구절이 접힘 | 업체26 `매장 검색,` + `주차 가능 여부 확인` |
    | 이름 + 내용 | 업체06 `인지(Aware)` + `SNS·팝업에서 발견` |

    첫 줄만 쓰면 뒤엣것 둘이 무너진다. 업체26은 `식사 장소`에서 끊기고,
    9구간 서식(업체06·업체08·업체21·업체25·업체34)은 `④ 질문(Ask)`
    가 두 번, `⑤⑥ 행동(Act)`가 두 번 나와 **구간을 구별할 수 없게 된다.**
    줄을 가르는 규칙은 50부에 통하지 않는다.

    길이를 줄이는 일은 부르는 쪽의 예산이 맡는다 — 구간이 적은 여정에서 라벨이
    길어지는 것은 그 예산의 설계대로다(`STEP_CAPTION_BUDGET`).

    원문은 건드리지 않는다. 여정 표도 프롬프트도 목록 전부를 그대로 받는다.
    """
    lines = []
    for line in (action or "").splitlines():
        t = _LEAD_MARK.sub("", " ".join(line.split()))
        if t:
            lines.append(t)
    pick = " ".join(lines)
    if limit and len(pick) > limit:
        pick = pick[:limit].rstrip() + "…"
    return pick


def journey(j):
    """여정 감정 곡선 — 저점과 최고점이 어느 단계인가."""
    st = [s for s in j.get("stages", []) if s.get("emotion") is not None]
    # **점이 하나면 판독하지 않는다.** 감정을 한 구간에만 적어 낸 여정이 있는데
    # (업체09: Pre 없음 · During 3 · Post 없음), 그때 최저와 최고가
    # 같아져 "전 단계의 감정이 3점으로 같다"가 나왔다. 비교할 단계가 없으므로
    # 사실과 다른 문장이다. 그림은 그대로 싣는다 — 어느 구간만 기록됐는지는
    # 점의 자리가 이미 보여 준다. 없는 것을 말로 설명하지는 않는다.
    if len(st) < 2:
        return ""
    lo = min(s["emotion"] for s in st)
    hi = max(s["emotion"] for s in st)
    if lo == hi:
        return f"전 단계의 감정이 {lo}점으로 같다."
    lab = lambda s: stage_label(s["action"], STAGE_LABEL_MAX)
    lows = _join([lab(s) for s in st if s["emotion"] == lo])
    his = _join([lab(s) for s in st if s["emotion"] == hi])
    return f"감정 저점은 {lows}({lo}점), 최고점은 {his}({hi}점)이다."


def _peak_contrast(fig, unit):
    """유동인구 최다 구간과 매출 최다 구간이 같은가 다른가."""
    bins, flow, sales = fig["bins"], fig["flow"], fig["sales"]
    i = flow.index(max(flow))
    j = sales.index(max(sales))
    if i == j:
        return (f"유동인구와 매출 모두 {bins[i]}에 가장 많다"
                f"(유동 {flow[i]:.1f}% · 매출 {sales[j]:.1f}%).")
    return (f"유동인구는 {bins[i]}({flow[i]:.1f}%)가 가장 많으나, "
            f"매출은 {bins[j]}({sales[j]:.1f}%)에 가장 많이 발생한다.")


def market_age(fig):
    return _peak_contrast(fig, "연령대")


def market_time(fig):
    return _peak_contrast(fig, "시간대")
