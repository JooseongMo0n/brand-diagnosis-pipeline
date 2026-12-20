# -*- coding: utf-8 -*-
"""진단 서술(해석·컨설팅) 계층.

보고서의 정성적 해석(강약점 진단, 우선 개선 제언, Gap 해석, 여정 인사이트,
종합 제언)은 이 계층에서 공급한다. 서술의 '출처'는 두 가지가 될 수 있다:

  1) 사람/Claude가 작성한 narrative/<업체>.json  (현재 방식)
     - 이번 업체49 example은 Claude가 파싱 데이터를 직접 읽고 작성했다.
  2) Claude API 자동 생성  (향후 방식, API 예산 확보 후)
     - generate_via_api()가 build_prompt()로 만든 프롬프트를 API에 보내
       동일한 스키마의 JSON을 돌려받도록 교체하면 된다.

핵심 설계: 렌더러는 서술의 출처를 모른다. 스키마만 맞으면 된다.
따라서 나중에 (1)→(2)로 교체해도 템플릿/렌더 코드는 그대로다.
"""
import json
import os

# ── 서술 JSON 스키마 (필수 최상위 키) ──────────────────────────────
#   executive_summary   : str            종합 요약(2~3문단)
#   overall_maturity     : {headline, detail}
#   area_analysis        : {I:{headline,summary,strengths[],weaknesses[]}, II:{}, III:{}}
#   priority_improvements: [{dim, title, why, action}]
#   gap_analysis         : [{dim, observed(상/중/하), gap_type, interpretation, priority}]
#   journey_insights     : [{journey, low_points, pains, recommendation}]
#   closing              : [{title, body}]
REQUIRED_KEYS = [
    "executive_summary", "overall_maturity", "context_analysis",
    "area_analysis", "priority_improvements", "gap_analysis",
    "journey_insights", "closing",
]


def load(name, narrative_dir="narrative"):
    """narrative/<name>.json 로드. 없으면 None."""
    path = os.path.join(narrative_dir, f"{name}.json")
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def _is_blank(v):
    """값이 '있으나 마나'인가. 빈 문자열·빈 목록은 물론, 속이 전부 빈
    딕셔너리도 빈 것으로 본다."""
    if v is None:
        return True
    if isinstance(v, str):
        return not v.strip()
    if isinstance(v, (list, tuple)):
        return all(_is_blank(x) for x in v)
    if isinstance(v, dict):
        return all(_is_blank(x) for x in v.values())
    return False


def validate(narr, has_journeys=True):
    """비어 있는 필수 키 목록 반환 (빈 리스트면 정상).

    `has_journeys=False`면 `journey_insights`를 요구하지 않는다. 고객여정지도를
    제출하지 않은 업체(업체19)가 있고, 그때 이 칸이 차 있으면 오히려
    **AI가 지어낸 것**이다 — 근거 없는 장이 실리는 길이 된다.

    **키가 있는지가 아니라 내용이 찼는지를 본다.** 예전에는 존재만 봤는데,
    `empty_stub()`이 여덟 키를 모두 빈 값으로 갖고 있어서 검사를 통과했다.
    그 결과 서술을 한 번도 사지 않은 신규 업체가 '기존 서술 재사용'으로
    빠지면서 **속이 빈 8쪽 PDF**가 나오고, 원장에는 성공으로 적혔다. 원장에
    적히면 다음 `--all`이 건너뛰므로 그대로 납품될 뻔했다.
    """
    keys = [k for k in REQUIRED_KEYS
            if has_journeys or k != "journey_insights"]
    if not narr:
        return list(keys)
    return [k for k in keys if k not in narr or _is_blank(narr[k])]


def empty_stub():
    """서술 파일이 없을 때 렌더가 깨지지 않도록 하는 빈 골격."""
    return {
        "executive_summary": {"headline": "", "strengths": "", "gaps": "",
                              "opportunity": "", "actions": []},
        "overall_maturity": {"headline": "", "detail": ""},
        "area_analysis": {k: {"headline": "", "summary": "",
                              "strengths": [], "weaknesses": []}
                          for k in ("I", "II", "III")},
        "priority_improvements": [],
        "gap_analysis": [],
        "journey_insights": [],
        "context_analysis": {"kind": "business", "headline": "", "points": []},
        "closing": [],
    }


# ── 향후 API 연동 지점 ──────────────────────────────────────────────
def build_prompt(data, score):
    """파싱 데이터 + 채점 결과 → 서술 생성용 프롬프트 텍스트.

    (2) API 자동 생성 방식과 (사람이 Claude Code/claude.ai에 붙여넣는)
    반자동 방식 양쪽에서 재사용된다. 여기서 '어떤 근거로 서술해야 하는지'를
    한곳에 정의해 두어 서술 품질의 일관성을 확보한다.
    """
    dims = score["dimensions"]
    areas = score["areas"]
    lines = []
    lines.append(f"# 업체: {data['name']}")
    lines.append("## 정량 채점 (5점 만점)")
    for k in ("I", "II", "III"):
        a = areas[k]
        lines.append(f"- 영역{a['no']} {a['name']}: 평균 {a['avg']}")
        for c in a["dims"]:
            d = dims[c]
            lines.append(f"    - {c}. {d['name']}: {d['avg']} ({d['grade']})")
    lines.append(f"- 전체 평균: {score['overall']['avg']}")
    m = score["maturity"]
    lines.append(f"- 종합 성숙단계: Lv.{m['level']} {m['name']} / 초점 {m['focus_area_name']}")

    if data.get("interview"):
        lines.append("\n## 인터뷰(정성) 응답")
        for qno, r in data["interview"]["responses"].items():
            if r["answer"]:
                lines.append(f"- [{r['module']}] {qno} {r['question']}\n    → {r['answer']}")

    if data.get("journeys"):
        lines.append("\n## 고객여정 감정·불편·개선")
        for j in data["journeys"]:
            emos = [(s["action"], s["emotion"]) for s in j["stages"]]
            pains = [(s["action"], s["pain"]) for s in j["stages"] if s["pain"]]
            ideas = [(s["action"], s["idea"]) for s in j["stages"] if s["idea"]]
            lines.append(f"- [{j['name']}] 감정 {emos}")
            if pains:
                lines.append(f"    불편: {pains}")
            if ideas:
                lines.append(f"    개선아이디어: {ideas}")

    lines.append(
        "\n## 지시\n위 근거만으로 소상공인 브랜드 진단 보고서의 정성 서술을 작성하라. "
        "반드시 아래 JSON 스키마로만 응답하라(키: "
        + ", ".join(REQUIRED_KEYS) + "). "
        "각 서술은 데이터에 근거하고, 대표가 바로 실행할 수 있는 구체적 제언을 담아라."
    )
    return "\n".join(lines)


def generate_via_api(data, score, model="claude-opus-4-8"):
    """[스텁] 향후 Claude API로 서술 자동 생성.

    API 예산 확보 시 아래 주석 구현을 활성화하면 narrative/<업체>.json 없이도
    동일 스키마의 서술을 얻는다. 이번 example에서는 사용하지 않는다.
    """
    raise NotImplementedError(
        "API 연동 미구성. narrative/<업체>.json 을 사용하세요.\n"
        "연동 방법: 아래 의사코드를 참고해 anthropic SDK 호출로 교체.\n"
        "  from anthropic import Anthropic\n"
        "  client = Anthropic(api_key=...)\n"
        "  msg = client.messages.create(model=model, max_tokens=4096,\n"
        "      messages=[{'role':'user','content': build_prompt(data, score)}])\n"
        "  return json.loads(msg.content[0].text)"
    )


def _unescape(obj):
    r"""문자열 안의 리터럴 '\n' 을 실제 줄바꿈으로 바꾼다.

    모델이 문단 구분자를 두 글자('\' + 'n')로 써 보내는 경우가 있다.
    템플릿은 실제 줄바꿈으로 split하므로 그대로 두면 본문에 \n 이 노출된다.
    """
    if isinstance(obj, str):
        return obj.replace("\\n", "\n").replace("\\t", "\t")
    if isinstance(obj, list):
        return [_unescape(v) for v in obj]
    if isinstance(obj, dict):
        return {k: _unescape(v) for k, v in obj.items()}
    return obj


USAGE_LOG = os.path.join("data", "usage.jsonl")


def log_usage(name, kind, model, effort, usage, images=0, path=USAGE_LOG):
    """API 호출 한 건을 append-only 로그에 남긴다.

    원장(.runs.json)은 업체당 한 줄이라 마지막 실행분만 남는다. UI를 다듬는
    동안 같은 업체를 열 번 재생성하면 그 아홉 번은 기록에서 사라지는데,
    실제로 나간 돈은 열 번치다. 부당 단가를 알려면 누적이 필요하다.

    실패해도 조용히 넘어간다 — 기록을 남기려다 보고서 생성을 멈추지 않는다.
    """
    try:
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        rec = {
            "ts": __import__("datetime").datetime.now().isoformat(timespec="seconds"),
            "name": name, "kind": kind, "model": model, "effort": effort,
            "in": (usage or {}).get("input_tokens"),
            "out": (usage or {}).get("output_tokens"),
            # 라우터가 알려준 실제 과금액(USD). 없으면 cost.py 가 정가로 환산한다.
            "usd": (usage or {}).get("cost_usd"),
            "images": images,
        }
        with open(path, "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except OSError:
        pass


def generate(name, data, score, roster_block="", market_block="",
             narrative_dir="narrative", model=None, effort="high", images=None):
    """Claude API로 서술을 생성하고 narrative/<업체>.json 에 저장한다.

    반환: (narr, usage). 저장해 두는 이유는 재렌더 때 다시 과금되지 않게
    하기 위함이다. 서술을 다시 뽑고 싶으면 --regen 을 쓴다.
    """
    from . import api
    from .prompt import SYSTEM, build_user_prompt

    user = build_user_prompt(data, score, roster_block, market_block,
                             has_images=bool(images))

    # 스키마가 어긋난 결과를 그대로 저장하면 보고서에 빈 섹션이 남는다.
    # 렌더까지 가서 발견하지 말고 여기서 걸러 다시 받는다.
    last = None
    mdl = model or api.DEFAULT_MODEL
    for attempt in range(2):
        narr, usage = api.call_json(
            SYSTEM, user, model=mdl, effort=effort, images=images)
        # 재시도분도 남긴다 — 스키마가 어긋나 버린 응답에도 돈은 나갔다.
        log_usage(name, "full" if not attempt else "full-retry", mdl, effort,
                  usage, len(images or []))
        narr = _unescape(narr)
        missing = validate(narr, has_journeys=bool(data.get("journeys")))
        if not missing and isinstance(narr.get("overall_maturity"), dict):
            break
        last = missing
        narr = None
    if narr is None:
        raise api.APIError(f"응답 스키마가 어긋났습니다 (누락: {', '.join(last)}).")

    os.makedirs(narrative_dir, exist_ok=True)
    path = os.path.join(narrative_dir, f"{name}.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(narr, f, ensure_ascii=False, indent=2)
    return narr, usage


def regen_field(name, data, score, field, roster_block="", market_block="",
                narrative_dir="narrative", model=None, effort="high",
                images=None):
    """서술 중 한 칸만 다시 받아 기존 JSON에 덮어쓴다.

    필드의 형식을 바꿀 때(예: context_analysis.detail → points) 전체를 다시
    받으면 이미 검수를 마친 다른 지면의 문장까지 함께 바뀐다. 그리고 그만큼
    돈이 더 든다. 바뀐 칸만 다시 받는다."""
    from . import api
    from .prompt import SYSTEM, ONLY_SPEC, build_user_prompt

    if field not in ONLY_SPEC:
        raise ValueError(f"부분 재생성을 지원하지 않는 필드입니다: {field}")
    narr = load(name, narrative_dir)
    if narr is None:
        raise FileNotFoundError(f"narrative/{name}.json 이 없습니다. 전체 생성부터 하세요.")

    user = build_user_prompt(data, score, roster_block, market_block,
                             only=field, has_images=bool(images))
    mdl = model or api.DEFAULT_MODEL
    got, usage = api.call_json(SYSTEM, user, model=mdl, effort=effort,
                               max_tokens=8000, images=images)
    log_usage(name, f"field:{field}", mdl, effort, usage, len(images or []))
    got = _unescape(got)
    # 모델이 껍데기 없이 값만 돌려주는 경우가 있어 양쪽 다 받는다.
    value = got.get(field, got)
    narr[field] = value
    with open(os.path.join(narrative_dir, f"{name}.json"), "w",
              encoding="utf-8") as f:
        json.dump(narr, f, ensure_ascii=False, indent=2)
    return narr, usage


_INSIGHT_FIELDS = ("low_points", "pains", "recommendation")


def _tidy_insights(narr):
    """여정 인사이트를 여정명 기준으로 정리한다. 몇 건을 줄였는지 반환.

    두 가지를 고친다.

    1) 속이 빈 원소를 버린다.
    2) **같은 여정명이 여러 원소로 쪼개진 것을 합친다.** 업체06에서
       AI가 한 여정의 서술을 두 원소에 나눠 넣었다 — 첫 원소에 low_points,
       둘째에 pains·recommendation. 그대로 렌더하면 7장에 감정 곡선 없는
       반쪽 블록이 하나 더 실린다. 이름이 같고 칸이 겹치지 않으므로 합치면
       잃는 것이 없다.

    여정명이 서로 다른 원소는 건드리지 않는다 — 진짜 여정이 여럿인 문서
    (업체49)와 구분해야 한다. 서술 파일은 돈으로 산 기록이라 고치지 않고,
    읽을 때만 정리한다.
    """
    ins = narr.get("journey_insights")
    if not isinstance(ins, list):
        return 0
    before = len(ins)
    merged = {}
    order = []
    for x in ins:
        if not isinstance(x, dict):
            continue
        if all(_is_blank(x.get(k)) for k in _INSIGHT_FIELDS):
            continue
        key = (x.get("journey") or "").strip()
        if key not in merged:
            merged[key] = dict(x)
            order.append(key)
            continue
        tgt = merged[key]
        for k in _INSIGHT_FIELDS:
            if _is_blank(tgt.get(k)) and not _is_blank(x.get(k)):
                tgt[k] = x[k]
    out = [merged[k] for k in order]
    if len(out) != before:
        narr["journey_insights"] = out
    return before - len(out)


def get_narrative(name, data, score, narrative_dir="narrative"):
    """서술을 확보한다. 파일이 있으면 사용, 없으면 빈 골격(렌더는 계속)."""
    narr = load(name, narrative_dir)
    if narr is None:
        return empty_stub(), ["서술 파일 없음 → 빈 골격 사용"]
    # 여정지도를 안 낸 업체에서는 journey_insights 가 **비어 있는 것이 정답**이다
    # (프롬프트가 빈 배열로 두라고 못 박는다). has_journeys 를 넘기지 않던 때에는
    # 규칙을 지킨 쪽이 '누락'으로 잡혀 검수 건수를 부풀렸다 — 그러면 끝맺음 표에서
    # 멀쩡한 업체가 위로 올라온다. 생성 경로는 진작 넘기고 있었고 여기만 빠져 있었다.
    missing = validate(narr, has_journeys=bool(data.get("journeys")))
    warns = [f"서술 누락 키: {k}" for k in missing]
    base = empty_stub()
    base.update(narr)
    dropped = _tidy_insights(base)
    if dropped:
        warns.append(f"여정 인사이트 {dropped}건 병합·제외")
    # 여정 수와 서술 수가 다르면 그림 없는 글 블록이 남는다. 막지는 않고 알린다.
    njourney = len(data.get("journeys") or [])
    ninsight = len(base.get("journey_insights") or [])
    if njourney and ninsight != njourney:
        warns.append(f"여정 {njourney}개인데 여정 서술 {ninsight}개 "
                     "— 남는 서술은 감정 곡선 없이 실린다")
    return base, warns


if __name__ == "__main__":
    import sys
    from .normalize import build_dataset
    from .parse_survey import parse_survey
    from .score import compute
    name = sys.argv[1] if len(sys.argv) > 1 else "업체49"
    data = build_dataset("docs", name)
    sc = compute(data["survey"]["part3_answers"])
    print(build_prompt(data, sc))
