# -*- coding: utf-8 -*-
"""차트 생성 (matplotlib) → base64 PNG data URI.

- radar:   17개 차원 성숙도 레이더
- bars:    3대 영역 균형도 막대
- journey: 여정별 단계 감정 곡선

모든 차트는 자체완결형 data URI로 반환되어 HTML/PDF에 그대로 인라인된다.
"""
import base64
import glob
import io
import math
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager, rcParams

from .constants import DIM_CODES, AREAS
from . import reads

# 서체 — 본문(styles.css의 --font)과 같은 것을 쓴다. 차트만 다르면 지면이 갈라진다.
# Graphik은 한글 글리프가 없어 쓰지 않는다(styles.css 주석 참고).
# matplotlib은 폰트 목록을 캐시하므로 새로 설치한 Pretendard가 바로 안 잡힌다.
# 캐시 재생성(느리고 private API) 대신 파일을 직접 등록한다.
for _f in glob.glob(os.path.expanduser("~/Library/Fonts/Pretendard-*.otf")):
    try:
        font_manager.fontManager.addfont(_f)
    except Exception:
        pass

_installed = {f.name for f in font_manager.fontManager.ttflist}
_stack = [n for n in ("Pretendard", "Apple SD Gothic Neo", "AppleGothic",
                      "Nanum Gothic", "Malgun Gothic") if n in _installed]
if _stack:
    rcParams["font.family"] = _stack
rcParams["axes.unicode_minus"] = False

# 팔레트 — templates/styles.css 와 동일 (Pages "Notetaking Colorful Paper" 추출값)
INK = "#212121"
INK_2 = "#54544F"
INK_3 = "#8C8C86"
ACCENT = "#E07400"      # 주황
ACCENT_W = "#FFEAC1"    # 크림
OLIVE = INK             # 강점 = 중립 잉크. 템플릿 램프에 한색이 없어 굵기로 구분한다.
RULE = "#D6D3CC"
RULE_2 = "#EAE7E0"
TINT = "#FAF7F1"

# 계열 색 — docs/Untitled.pdf 차트에서 등장 순서대로 추출한 Apple 팔레트.
# 낮은 점수일수록 뜨거운 색이 되도록 그대로(연한→진한) 매핑해 쓴다.
SERIES = ["#FFF2BB", "#FCE36B", "#FFC480", "#FF9E3E", "#F74646", "#C23931"]

rcParams["text.color"] = INK
rcParams["axes.labelcolor"] = INK_2
rcParams["xtick.color"] = INK_2
rcParams["ytick.color"] = INK_3


def _to_data_uri(fig, dpi=150):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight",
                facecolor="white")
    plt.close(fig)
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    return "data:image/png;base64," + b64


def radar_chart(dims):
    """17개 차원 평균 레이더.

    축 라벨은 차원명이 아니라 코드(A~Q)만 쓴다. 한글 차원명은 길어서
    ('N. 콘텐츠·마케팅 커뮤니케이션') 좌우 라벨이 지면 폭의 대부분을 먹고
    정작 도형은 작아진다. 그림을 줄이려면 라벨부터 줄여야 한다.
    이름은 바로 아래 '차원별 점수' 표에 같은 코드로 실려 있다."""
    labels = list(DIM_CODES)
    values = [dims[c]["avg"] or 0 for c in DIM_CODES]
    n = len(labels)
    angles = [i / n * 2 * math.pi for i in range(n)]
    angles += angles[:1]
    vals = values + values[:1]

    fig, ax = plt.subplots(figsize=(4.8, 4.8), subplot_kw=dict(polar=True))
    ax.set_theta_offset(math.pi / 2)
    ax.set_theta_direction(-1)
    ax.set_ylim(0, 5)
    ax.set_yticks([1, 2, 3, 4, 5])
    ax.set_yticklabels(["1", "2", "3", "4", "5"], color=INK_3, size=9)
    ax.set_xticks(angles[:-1])
    # 축 라벨은 눈금 라벨로 두지 않고 직접 찍는다.
    #
    # 17축이라 아래쪽 두 축(I·J)이 거의 같은 높이에 온다. 좌우 정렬만 주면
    # 둘 다 왼쪽으로 뻗어 글자가 겹친다(실제로 'J. 톤앤매너·일관성' 위에
    # 'I. 패키지·공간·인쇄물'이 포개졌다). 화면 좌표를 계산해 좌우·상하 정렬을
    # 함께 주면 아래쪽 라벨이 서로 반대편으로 갈라진다.
    #
    # theta_offset=π/2, theta_direction=-1 이므로 화면 좌표는
    #   x = sin(각), y = cos(각)   (오른쪽 +x, 위쪽 +y)
    ax.set_xticklabels([])
    for lbl, ang in zip(labels, angles[:-1]):
        x, y = math.sin(ang), math.cos(ang)
        ha = "left" if x > .15 else ("right" if x < -.15 else "center")
        va = "bottom" if y > .15 else ("top" if y < -.15 else "center")
        ax.text(ang, 5.5, lbl, ha=ha, va=va, size=14.5, color=INK_2)
    # 면은 크림으로 채운다. 템플릿의 색 규칙이 '강조는 주황, 면은 크림'인데
    # 여기만 먹을 흐려 쓴 회색이라 지면에서 이 그림만 색이 빠져 보였다.
    # 크림은 판정이 아니라 면이므로, 점수가 좋든 나쁘든 같은 색으로 칠해도
    # 아무 뜻도 덧붙이지 않는다 — 형태만 읽히면 된다.
    ax.plot(angles, vals, color=INK, linewidth=1.6, zorder=3)
    ax.fill(angles, vals, color=ACCENT_W, alpha=0.75, zorder=2)
    # 전체 평균 기준선
    mean = sum(values) / len(values)
    ax.plot(angles, [mean] * len(angles), color=ACCENT, linewidth=1,
            linestyle=(0, (4, 3)), zorder=4)
    ax.grid(color=RULE_2, linewidth=0.8)
    ax.spines["polar"].set_color(RULE)
    return _to_data_uri(fig)


def area_bar_chart(areas):
    """3대 영역 균형도 막대."""
    keys = ["I", "II", "III"]
    labels = [f"{areas[k]['no']}. {areas[k]['name']}" for k in keys]
    values = [areas[k]["avg"] or 0 for k in keys]
    # 색은 판정 하나만 말한다 — 기준선 3.00에 미치는가 아닌가.
    # 예전에는 네 단계 난색 램프(주황→빨강)를 썼는데, 그러면 세 막대가 서로
    # 다른 색이 되어 '값의 차이'를 색으로 한 번 더 말하게 된다. 값의 차이는
    # 막대 길이가 이미 말한다. 게다가 그 램프의 빨강은 보고서 어디에도 쓰지
    # 않는 색이라, 주황을 판정·경고에만 쓴다는 규칙과도 어긋났다.
    # 기준값은 판독 문장(reads.area)과 같은 것을 쓴다 — 그림과 문장이
    # 서로 다른 기준으로 같은 막대를 말하는 일이 없어야 한다.
    colors = [ACCENT if v < reads.BASELINE else INK for v in values]

    # 가로 막대로 둔다. 세로 막대는 지면 폭의 절반짜리 그림이 되어 축 라벨이
    # 본문보다 작아지고, 한글 영역명이 축에서 좁게 눌린다. 가로로 눕히면
    # 지면 전폭을 쓰면서 라벨이 본문과 같은 방향으로 읽힌다 —
    # 종합 요약의 영역별 막대, 상권 대조 막대와 같은 언어이기도 하다.
    ys = [2, 1, 0]                      # Ⅰ이 위로
    fig, ax = plt.subplots(figsize=(6.0, 1.75))
    bars = ax.barh(ys, values, color=colors, height=0.42, zorder=3)
    for b, v in zip(bars, values):
        ax.text(v + 0.08, b.get_y() + b.get_height() / 2, f"{v:.2f}",
                va="center", ha="left", size=12, color=INK)
    ax.axvline(reads.BASELINE, color=INK_3, linewidth=0.9,
               linestyle=(0, (4, 3)), zorder=4)
    ax.text(reads.BASELINE, 2.6, f" 판정 기준 {reads.BASELINE:.2f}",
            color=INK_3, size=8.5, va="center", ha="left")
    ax.set_ylim(-0.6, 2.85)
    ax.set_yticks(ys)
    ax.set_yticklabels(labels, size=10, color=INK_2)
    ax.set_xlim(0, 5)
    ax.set_xticks([1, 2, 3, 4, 5])
    ax.grid(axis="x", color=RULE_2, linewidth=0.8, zorder=0)
    for s in ["top", "right", "bottom"]:
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color(RULE)
    ax.tick_params(length=0, labelsize=9)
    return _to_data_uri(fig)


CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"


# 대조표 한 줄의 글자 예산. 단계 수로 나눠 라벨 하나의 상한을 정한다.
#
# '고객 행동' 칸을 단어로 쓰는 문서(업체50 '방문·주문')와 문장 여러 줄로 쓰는
# 문서(업체42 '○○ 정보를 검색함 / 제품 원료와 …',
# 124자)가 섞여 온다. 자르지 않으면 대조표가 깨알 글씨로 몇 줄씩 흐르고,
# 더 길면 지면을 넘겨 Chrome이 문서 전체를 축소한다(표지까지 작아진다).
#
# 라벨마다 같은 상한을 두면 단계가 적은 여정에서 공연히 잘린다. 그래서
# **전체 예산**을 나눈다 — 지금 문서들은 합계 45~173자이고 예산 안에 들어
# 그대로 실린다. 하한은 번호만 남지 않을 만큼(14자), 상한은 한 라벨이 줄을
# 독차지하지 않을 만큼(40자)이다.
STEP_CAPTION_BUDGET = 220
STEP_LABEL_MIN, STEP_LABEL_MAX = 14, 40


def _step_label(text, limit=STEP_LABEL_MAX):
    # 목록으로 적힌 칸에서 이름 한 줄을 고르는 일은 reads가 맡는다 — 그림 밑
    # 대조표와 감정 판독 문장이 **같은 이름**을 가리켜야 하기 때문이다.
    return reads.stage_label(text, limit)


def journey_step_index(journey):
    """가로축 번호와 단계 이름의 대조표 — 그림 아래 한 줄로 싣는다."""
    stages = journey["stages"][:len(CIRCLED)]
    if not stages:
        return ""
    limit = max(STEP_LABEL_MIN,
                min(STEP_LABEL_MAX, STEP_CAPTION_BUDGET // len(stages)))
    return " · ".join(f"{CIRCLED[i]} {_step_label(s['action'], limit)}"
                      for i, s in enumerate(stages))


def journey_emotion_chart(journey):
    """단일 여정 감정 곡선.

    가로축에는 단계 이름 대신 번호(①②③)만 둔다. '담당자 배정',
    '상담 후 등록 결정'처럼 긴 이름을 28도로 눕혀 늘어놓으면 라벨이 두 단으로
    어긋나 어느 이름이 어느 점인지 읽히지 않았다. 이름은 그림 밑 대조표가 맡는다
    (journey_step_index). 축이 가벼워진 만큼 그림 자체도 낮게 그린다.
    """
    stages = journey["stages"]
    xs, ys = [], []
    for i, s in enumerate(stages):
        if s["emotion"] is not None:
            xs.append(i)
            ys.append(s["emotion"])

    # 지면에서 74% 폭으로 줄여 싣는다. 그림을 작게 하되 축 라벨이 본문보다
    # 작아지면 안 되므로, 그림 자체를 좁게 그리고 활자는 키운다.
    fig, ax = plt.subplots(figsize=(5.6, 1.35))
    ax.plot(xs, ys, color=INK, linewidth=1.4, marker="o",
            markersize=6, markerfacecolor="white", markeredgewidth=1.4,
            markeredgecolor=INK, zorder=3)
    # 저점과 최고점에 모두 값을 적는다. 판독 한 줄이 둘 다 말하는데 그림에는
    # 저점만 적혀 있으면, 문장과 그림이 같은 것을 보고 있지 않게 된다.
    # 저점은 판정(불만 구간)이므로 주황, 최고점은 사실이므로 먹색이다.
    top = max(ys) if ys else 0
    for x, y in zip(xs, ys):
        if y <= 2:
            ax.plot(x, y, marker="o", markersize=6, color=ACCENT,
                    markeredgecolor=ACCENT, zorder=4)
            ax.annotate(str(y), (x, y), textcoords="offset points", xytext=(0, -14),
                        ha="center", size=9, color=ACCENT)
        elif y == top:
            ax.annotate(str(y), (x, y), textcoords="offset points", xytext=(0, 7),
                        ha="center", size=9, color=INK_2)
    ax.set_ylim(0.5, 5.6)
    ax.set_yticks([1, 2, 3, 4, 5])
    ax.set_yticklabels(["1 매우 불만", "2", "3 보통", "4", "5 매우 만족"], size=9)
    ax.set_xticks(range(len(stages)))
    ax.set_xticklabels([CIRCLED[i] if i < len(CIRCLED) else str(i + 1)
                        for i in range(len(stages))], size=10, color=INK_2)
    # 구간(phase) 구분
    _shade_phases(ax, stages)
    ax.grid(axis="y", color=RULE_2, linewidth=0.8, zorder=0)
    for s in ["top", "right", "left"]:
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color(RULE)
    ax.tick_params(length=0)
    return _to_data_uri(fig)


def _shade_phases(ax, stages):
    """Pre/During/Post 구간을 옅은 지면톤과 경계선으로 구분한다."""
    start = 0
    cur = stages[0]["phase"] if stages else ""
    band = 0
    for i in range(1, len(stages) + 1):
        p = stages[i]["phase"] if i < len(stages) else None
        if p != cur:
            if band % 2 == 0:
                ax.axvspan(start - 0.5, i - 0.5, color=TINT, zorder=0)
            if start > 0:
                ax.axvline(start - 0.5, color=RULE, linewidth=0.8, zorder=1)
            mid = (start + i - 1) / 2
            ax.text(mid, 5.45, cur.upper(), ha="center", va="top", size=8.5,
                    color=INK_3, fontweight="bold")
            start = i
            cur = p
            band += 1


# ── 상권 대조 차트 ─────────────────────────────────────────────
#
# 상권 데이터에서 브랜딩에 쓸모 있는 사실은 절대량이 아니라 '어긋남'이다.
# 사람은 지나다니는데 사는 사람은 다른 층이라는 것 — 그 간극이 곧 기회다.
# 그래서 두 계열을 나란히 눕힌 대조 막대만 쓴다. 단일 계열 차트는 넣지 않는다.
def _contrast_barh(bins, flow, sales):
    n = len(bins)
    ys = [n - 1 - i for i in range(n)]      # 첫 항목이 위로 오게 뒤집는다
    h = 0.33
    # 두 장 + 해설 문단이 한 면에 들어가야 한다. 가로를 넓게, 세로를 얇게 잡아
    # 장당 65mm 안쪽으로 맞춘다(A4 본문 폭 184mm 기준).
    fig, ax = plt.subplots(figsize=(7.6, 0.27 * n + 0.52))
    b1 = ax.barh([y + h / 2 + .02 for y in ys], flow, height=h,
                 color=INK_3, zorder=3, label="유동인구")
    b2 = ax.barh([y - h / 2 - .02 for y in ys], sales, height=h,
                 color=ACCENT, zorder=3, label="매출")
    top = max(max(flow), max(sales)) or 1
    for bars, vals in ((b1, flow), (b2, sales)):
        for r, v in zip(bars, vals):
            ax.text(v + top * .015, r.get_y() + r.get_height() / 2, f"{v:.1f}",
                    va="center", ha="left", size=8.5, color=INK_2)
    ax.set_yticks(ys)
    # 항목명은 본문과 같은 위계로 읽혀야 한다 — 기본 눈금색(옅은 회색)은 너무 약하다.
    ax.set_yticklabels(bins, size=9.5, color=INK_2)
    ax.set_xlim(0, top * 1.16)
    ax.set_xticks([])
    for s in ("top", "right", "bottom"):
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color(RULE)
    ax.tick_params(length=0)
    ax.legend(loc="lower right", bbox_to_anchor=(1.0, 1.0), ncol=2,
              frameon=False, fontsize=9.5, handlelength=1.1, handleheight=.9)
    return _to_data_uri(fig)


def _region_note(region):
    """캡션 끝에 붙는 '어느 구역의 숫자인가' 한 조각.

    두 계열이 같은 구역이면 한 번만 적는다. 한쪽을 못 읽어냈으면 읽은 쪽만
    적고, 둘 다 없으면 아무것도 적지 않는다 — 캡션에 'None'이 찍히면
    50개 보고서 어디에서도 그것이 오류인지 값인지 구분되지 않는다."""
    flow, sales = (region or {}).get("flow"), (region or {}).get("sales")
    if flow and sales:
        return f" — {flow} 기준" if flow == sales else f" — 유동인구 {flow} · 매출 {sales}"
    one = flow or sales
    return f" — {one} 기준" if one else ""


def market_charts(figures):
    """상권 수치 → 차트 dict. 수치가 없으면 그 키를 아예 만들지 않는다.

    '데이터 없음'을 찍거나 자리를 비워 두지 않는다 — 슬롯을 통째로 뺀다."""
    out = {}
    age = (figures or {}).get("age")
    if age:
        out["age"] = _contrast_barh(age["bins"], age["flow"], age["sales"])
        out["age_read"] = reads.market_age(age)
        out["region_note"] = _region_note(age.get("region"))
    time = (figures or {}).get("time")
    if time:
        out["time"] = _contrast_barh(time["bins"], time["flow"], time["sales"])
        out["time_read"] = reads.market_time(time)
    # 성별은 값이 둘뿐이라 그림으로 그리지 않는다 — 서술에서 문장으로 다룬다.
    return out


def _journey_entry(j):
    """여정 하나의 그림·판독·대조표. 곡선을 못 그리면 원본 구간 표로 대신한다."""
    has_emotion = any(s.get("emotion") is not None for s in j["stages"])
    if not has_emotion:
        # 대조표는 가로축의 번호를 가리키는 것이라, 곡선이 없으면 가리킬 것이
        # 없다. 곡선을 못 그리는 여정에는 **원본의 구간 내용**을 대신 싣는다.
        # 그러지 않으면 7장에 서술만 남아 근거가 사라진다.
        #
        # **왜 곡선이 없는지는 적지 않는다.** 감정을 산문으로만 받는 서식이
        # 27부 중 15부다(researcher_a 10 · researcher_b 5). 소수의 결손이 아니라 다수의
        # 정상 상태인데 "기록되지 않아"라고 적으면 표준을 결함으로 표시하는
        # 것이 되고, 대표는 자기 보고서만 뭔가 빠진 줄 안다. 게다가 그 자리는
        # 비어 있지도 않다 — 구간 표가 들어간다.
        return {"name": j["name"], "img": None, "read": "",
                "steps": "", "note": "", "stages": j["stages"]}
    # 곡선이 있는 여정은 곡선과 대조표가 근거를 보여 준다 — 구간 표를 겹쳐 싣지
    # 않는다(9~10구간이라 지면도 감당하지 못한다).
    return {"name": j["name"], "img": journey_emotion_chart(j),
            "read": reads.journey(j), "steps": journey_step_index(j), "note": "",
            "stages": []}


def build_all(score, journeys, market_figures=None):
    """보고서에 쓰일 모든 차트 data URI 반환."""
    return {
        "radar": radar_chart(score["dimensions"]),
        "area_bar": area_bar_chart(score["areas"]),
        # 감정 점수가 하나도 없는 여정은 그림을 그리지 않는다. 그리면 점 없는
        # 빈 격자가 지면에 실리고, 그것은 '자료 없음'이 아니라 '보고서 오류'로
        # 읽힌다(업체06 — 조사자가 세 구간 모두 '미산정'으로 적었다).
        # 대신 왜 없는지를 note 한 줄로 넘긴다.
        "journeys": [
            _journey_entry(j) for j in journeys if j["stages"]
        ],
        "market": market_charts(market_figures),
    }


if __name__ == "__main__":
    import sys
    from .normalize import build_dataset
    from .score import compute
    name = sys.argv[1] if len(sys.argv) > 1 else "업체49"
    d = build_dataset("docs", name)
    sc = compute(d["survey"]["part3_answers"])
    charts = build_all(sc, d["journeys"])
    for k, v in charts.items():
        if isinstance(v, list):
            print(k, [c["name"] for c in v], "len", [len(c["img"]) for c in v])
        else:
            print(k, "len", len(v))
