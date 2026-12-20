# -*- coding: utf-8 -*-
"""줄바꿈이 유실된 칸을 되살린다.

한 조사자 조사분 다섯(업체14·업체15·업체16·업체47·업체17)의
고객여정지도는 칸 안의 항목이 줄바꿈 없이 붙어 왔다. 원본 docx의 그 칸은
문단 하나에 `w:br`가 0개다 — 파서가 삼킨 것이 아니라 파일이 그렇게 왔다.

    문제를 인식함기존 제품을 점검함주변에 문의함
    지역 네트워크가족이 운영해 온 사업장과 지역 신뢰관계

감정 곡선이 없는 여정은 원본의 구간 표를 대신 싣기 때문에(CLAUDE.md 참조)
이 글자가 보고서 13쪽에 그대로 나간다.

**규칙으로는 못 가른다.** '고객 행동'과 '불편·격차' 칸은 `-함`·`-음`·`-한다.`로
끝나 끊을 여지가 있지만 그 규칙이 멀쩡한 자리도 자른다(`시음|함`, `처음|에는`,
`낮음|임신부`). '접점' 칸은 명사구라 어미조차 없다 — `네트워크가족이`를
`네트워크 / 가족이`로 끊을지 `네트워크가 / 족이`로 끊을지 가릴 근거가 파일
안에 없다. Word 맞춤법 표시(`proofErr`)도 흔한 복합 명사 같은 멀쩡한 낱말을
같이 물어 못 쓴다.

가를 수 있는 것은 뜻을 읽는 쪽뿐이라 AI에게 맡긴다. 대신 **글자는 못 건드리게
막는다.**

    넣은 줄바꿈을 도로 빼면 원문과 한 글자도 달라선 안 된다.

`"".join(lines) == 원문`. 이 하나로 충분하다 — 낱말을 고치거나, 지우거나,
요약하거나, 없던 말을 넣으면 반드시 어긋난다. 어긋나면 버리고 원문 그대로
쓴다. 조사자의 문장을 AI가 소리 없이 고치는 일은 일어나지 않는다.

이 경계는 '점수는 코드가 정한다'와 같은 갈래다. AI는 **어디서 끊는지**만
말하고, 무엇이 실릴지는 원본이 정한다.

한 번 산 결과는 `data/_relines.json`에 원문의 sha256으로 남는다. 같은 칸을
두 번 사지 않는다 — 재파싱도, 배치를 다시 돌리는 것도 공짜다. 줄바꿈이 이미
살아 있는 칸은 애초에 API에 닿지 않는다(열 부 중 다섯).
"""

import hashlib
import json
import os

from . import api

CACHE = os.path.join("data", "_relines.json")

# 되살릴 칸. 감정(emotion)은 researcher_a 서식에서 산문이 아니라 비어 있고,
# phase 는 구간 이름 한 낱말이라 대상이 아니다.
FIELDS = ("action", "touchpoint", "pain", "idea")

# 이보다 짧으면 항목이 하나뿐일 가능성이 높다. 업체50의 '방문·주문' 같은
# 단어 칸까지 API에 보내면 돈만 나간다.
MIN_LEN = 40

SYSTEM = """당신은 한국어 문서 교정 도구다.

입력은 원래 여러 줄이었으나 줄바꿈이 유실되어 한 줄로 붙어 버린 표의 칸이다.
당신이 할 일은 **줄바꿈이 있어야 할 자리를 찾는 것 하나뿐이다.**

절대 규칙 — 글자를 하나도 건드리지 마라.
- 낱말을 고치거나 지우거나 더하지 않는다.
- 띄어쓰기를 고치지 않는다. 오탈자도 고치지 않는다.
- 요약하거나 다듬지 않는다.
- 조각을 이어 붙이면 입력과 **글자 하나까지 똑같아야** 한다. 공백도 그대로다.

붙은 자리에는 공백이 없다("인식함기존", "네트워크가족이"). 그 자리에서 끊되,
끊은 뒤 조각들을 그냥 이어 붙이면 원문이 그대로 나와야 한다.

항목이 원래 하나뿐이었다면 끊지 말고 통째로 하나만 돌려준다.

출력은 JSON 하나. 다른 말은 쓰지 마라.
{"cells": {"0": ["첫 항목", "둘째 항목"], "1": ["..."]}}"""


def _key(text):
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def load_cache(path=CACHE):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_cache(cache, path=CACHE):
    try:
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False, indent=1, sort_keys=True)
        os.replace(tmp, path)
    except OSError:
        pass


def needs_restore(text):
    """되살릴 칸인가. 줄바꿈이 이미 있으면 손대지 않는다."""
    t = text or ""
    return "\n" not in t and len(t) >= MIN_LEN


def _verify(text, lines):
    """넣은 줄바꿈을 도로 빼면 원문과 같은가.

    이 검사 하나가 AI를 막는 유일한 장치다. 느슨하게 하면(공백 무시, 정규화)
    막는 것이 없어진다 — 조사자의 문장이 소리 없이 바뀔 수 있는 자리다.
    """
    if not isinstance(lines, list) or not lines:
        return None
    if not all(isinstance(x, str) for x in lines):
        return None
    if "".join(lines) != text:
        return None
    return "\n".join(lines)


def restore_texts(texts, name="", model=None, effort="low", log=None):
    """붙은 칸 여러 개를 한 번에 되살린다 → {원문: 되살린 글자}.

    한 업체의 칸을 한 번의 호출로 묶는다. 칸마다 부르면 아홉 번이 되고,
    프롬프트(지시문)를 아홉 번 사게 된다.

    검사를 통과하지 못한 칸은 결과에 넣지 않는다 — 부르는 쪽이 원문을 그대로
    쓴다. 절반만 되살아나는 것보다 낫다: 어느 칸이 손대지 않은 것인지
    원문과 대조해 알 수 있다.
    """
    from .narrative import log_usage

    uniq = []
    for t in texts:
        if t not in uniq:
            uniq.append(t)
    if not uniq:
        return {}

    user = json.dumps({str(i): t for i, t in enumerate(uniq)},
                      ensure_ascii=False, indent=1)
    mdl = model or api.DEFAULT_MODEL
    got, usage = api.call_json(SYSTEM, user, model=mdl, effort=effort)
    log_usage(name, "relines", mdl, effort, usage)

    cells = (got or {}).get("cells") or {}
    out = {}
    for i, t in enumerate(uniq):
        ok = _verify(t, cells.get(str(i)))
        if ok is not None and ok != t:
            out[t] = ok
    if log and len(out) < len(uniq):
        log(f"  · 줄바꿈 복원 {len(out)}/{len(uniq)}칸 — "
            f"나머지는 원문 그대로 둡니다(원문 대조 실패)")
    return out


def restore_journeys(journeys, name="", use_api=False, model=None,
                     effort="low", log=None, cache_path=CACHE):
    """여정 구간 칸의 줄바꿈을 되살린다. 고친 칸 수를 반환한다.

    `use_api` 가 꺼져 있어도 **캐시에 있는 것은 되살린다.** 한 번 산 것을
    재파싱마다 다시 사지 않기 위한 것이고, `--parse-only` 로 돌려도 이미 산
    결과는 그대로 보인다.
    """
    cache = load_cache(cache_path)
    want = []
    for j in journeys or []:
        for st in j.get("stages") or []:
            for f in FIELDS:
                v = st.get(f)
                if needs_restore(v) and _key(v) not in cache:
                    want.append(v)

    if want and use_api:
        if log:
            log(f"  · 여정 {len(set(want))}칸에 줄바꿈이 없습니다 — 복원 요청 중 …")
        try:
            got = restore_texts(want, name=name, model=model, effort=effort, log=log)
        except api.APIError as e:
            # 되살리기에 실패해도 보고서는 나가야 한다. 원문 그대로 실린다.
            if log:
                log(f"  · 줄바꿈 복원 실패 — 원문 그대로 진행합니다 ({e})")
            got = {}
        for t, restored in got.items():
            cache[_key(t)] = restored
        if got:
            save_cache(cache, cache_path)

    fixed = 0
    for j in journeys or []:
        for st in j.get("stages") or []:
            for f in FIELDS:
                v = st.get(f)
                if not needs_restore(v):
                    continue
                restored = cache.get(_key(v))
                if restored and restored.replace("\n", "") == v:
                    st[f] = restored
                    fixed += 1
    return fixed
