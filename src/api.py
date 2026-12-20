# -*- coding: utf-8 -*-
"""LLM API 클라이언트 (OpenRouter 경유).

원화결제 문제로 Anthropic 직접 결제가 불가해 라우터를 경유한다. 엔드포인트가
OpenAI 호환(`/chat/completions`)이라 Anthropic 형식과 세 군데가 다르다 —
시스템 프롬프트가 별도 필드가 아니라 messages 의 첫 줄이고, 이미지는
data URL(`image_url`)로 넣으며, 추론 강도는 `reasoning.effort` 로 준다.

키는 .env 의 OPENROUTER_API_KEY 에서 읽는다(예전 이름 MONO_CLAUDE_API_KEY 도
그대로 받는다). .env는 .gitignore에 있다.

주의 — 셋을 지킨다:
  1) 스트리밍 필수. Opus + effort=high 로 긴 서술을 생성하면 응답까지 수 분이
     걸려 비스트리밍은 게이트웨이가 끊는다. SSE가 흘러 연결이 유지된다.
  2) SSE는 이벤트 경계(빈 줄)로 모아서 파싱한다. 줄 단위로 읽고 파싱 실패를
     건너뛰면 조각이 조용히 유실돼 중괄호가 사라진 채 파싱에 '성공'한다.
  3) 도구 호출(tool_use)을 쓰지 않는다. 텍스트로 JSON을 받아 첫 '{'~마지막
     '}'를 잘라 쓴다 — 라우터가 모델마다 도구 스키마를 다르게 옮기므로
     50부에 같은 구조가 온다는 보장이 없다.
"""
import json
import os
import time
import urllib.error
import urllib.request

BASE_URL = "https://openrouter.ai/api/v1"
DEFAULT_MODEL = "anthropic/claude-opus-5"
# 새 이름을 먼저 보고, 옛 이름도 받는다 — .env 를 안 고쳐도 돌아간다.
KEY_VARS = ("OPENROUTER_API_KEY", "MONO_CLAUDE_API_KEY")
UA = "micro-enterprise-branding/1.0"


class APIError(RuntimeError):
    pass


def load_key(env_path=".env", var=None):
    """.env 또는 환경변수에서 키를 읽는다."""
    for name in ((var,) if var else KEY_VARS):
        if os.environ.get(name):
            return os.environ[name]
    if os.path.exists(env_path):
        for ln in open(env_path, encoding="utf-8"):
            ln = ln.strip()
            for name in ((var,) if var else KEY_VARS):
                if ln.startswith(name + "="):
                    return ln.split("=", 1)[1].strip().strip('"').strip("'")
    return None


def _content(user, images):
    """사용자 메시지 본문. 이미지가 없으면 예전처럼 문자열 하나로 보낸다.

    이미지를 글보다 앞에 둔다 — 그림을 먼저 보고 글을 읽는 편이 낫다는 것이
    Anthropic 권고이고, 여기서도 이미지는 '읽을 근거'이지 삽화가 아니다."""
    if not images:
        return user
    blocks = [{"type": "image_url",
               "image_url": {"url": "data:%s;base64,%s"
                                    % (im["media_type"], im["data"])}}
              for im in images]
    blocks.append({"type": "text", "text": user})
    return blocks


def call_json(system, user, model=DEFAULT_MODEL, max_tokens=32000,
              effort="high", key=None, retries=3, timeout=600, images=None):
    """JSON 응답을 받는다.

    도구 호출도 structured output 도 쓰지 않는 이유는 모듈 머리말 3)에 있다.
    응답에서 첫 '{' 부터 마지막 '}' 까지를 잘라 파싱한다 — 모델이 코드펜스나
    머리말을 붙여도 견딘다.

    반환: (dict, usage dict)
    """
    key = key or load_key()
    if not key:
        raise APIError("OPENROUTER_API_KEY 를 찾지 못했습니다 (.env 확인).")

    payload = {
        "model": model,
        "max_tokens": max_tokens,
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": _content(user, images)},
        ],
        # 마지막 조각에 실제 과금액(cost)까지 실어 준다. 토큰 수를 원장에
        # 남기는 자리(narrative.log_usage)가 이것을 받는다.
        "usage": {"include": True},
    }
    if effort:
        # 라우터가 모델별로 추론 강도를 알아서 옮긴다. 지원하지 않는 모델에
        # 400을 주면 빼고 한 번 더 시도한다.
        payload["reasoning"] = {"effort": effort}

    last = None
    for attempt in range(retries):
        try:
            return _post(payload, key, timeout)
        except APIError as e:
            last = e
            msg = str(e)
            if "reasoning" in msg and "reasoning" in payload:
                del payload["reasoning"]
                continue
            if any(s in msg for s in ("overloaded", "rate_limit", "429", "408",
                                      "500", "502", "503", "504", "524",
                                      "timed out")):
                time.sleep(2 ** attempt * 3)
                continue
            raise
    raise last


def _post(payload, key, timeout):
    """스트리밍으로 받는다.

    비스트리밍으로 보내면 긴 응답이 게이트웨이 타임아웃에 걸린다. 스트리밍이
    선택이 아니라 필수다.
    """
    payload = dict(payload, stream=True)
    req = urllib.request.Request(
        BASE_URL + "/chat/completions",
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={
            "authorization": "Bearer " + key,
            "content-type": "application/json",
            "accept": "text/event-stream",
            "user-agent": UA,
            "x-title": "micro-enterprise-branding",
        },
    )

    # SSE는 빈 줄로 이벤트를 구분하고, 한 이벤트의 data: 는 여러 줄로 쪼개질 수
    # 있다. 줄 단위로 읽으며 파싱 실패를 건너뛰면 조각이 조용히 유실되어
    # JSON의 중괄호가 사라진 채로 파싱에 '성공'한다(실제로 겪은 버그다).
    # 반드시 이벤트 경계로 모으고, 파싱 실패는 예외로 올린다.
    # 라우터가 연결 유지용으로 보내는 주석 줄(': OPENROUTER PROCESSING')은
    # data: 로 시작하지 않아 저절로 걸러진다.
    chunks, usage, stop = [], {}, None
    bad = 0
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            buf = b""
            while True:
                block = r.read(8192)
                if not block:
                    break
                buf += block
                while b"\n\n" in buf:
                    event, buf = buf.split(b"\n\n", 1)
                    data = []
                    for line in event.split(b"\n"):
                        line = line.rstrip(b"\r")
                        if line.startswith(b"data:"):
                            data.append(line[5:].lstrip())
                    if not data:
                        continue
                    body = b"\n".join(data).decode("utf-8", "replace")
                    if not body or body == "[DONE]":
                        continue
                    try:
                        ev = json.loads(body)
                    except ValueError:
                        bad += 1
                        continue
                    if ev.get("error"):
                        raise APIError(str(ev["error"])[:400])
                    if ev.get("usage"):
                        usage.update(ev["usage"])
                    for ch in ev.get("choices") or []:
                        # delta.reasoning(추론 과정)은 취하지 않는다 —
                        # 본문에 섞이면 JSON 파싱이 깨진다.
                        piece = (ch.get("delta") or {}).get("content")
                        if piece:
                            chunks.append(piece)
                        if ch.get("finish_reason"):
                            stop = ch["finish_reason"]
    except urllib.error.HTTPError as e:
        raise APIError(f"HTTP {e.code}: {e.read().decode('utf-8', 'replace')[:400]}")
    except APIError:
        raise
    except Exception as e:
        raise APIError(str(e))

    if bad:
        raise APIError(f"SSE 이벤트 {bad}건을 파싱하지 못했습니다 — 결과가 불완전합니다.")
    if not chunks:
        raise APIError(f"빈 응답입니다 (finish_reason={stop}).")
    if stop == "length":
        raise APIError("max_tokens 초과로 응답이 잘렸습니다. 값을 늘리세요.")

    # 원장·비용 집계는 Anthropic 이름(input_tokens/output_tokens)을 쓴다.
    # 여기서 한 번만 옮겨 두면 부르는 쪽은 라우터가 바뀐 것을 모른다.
    used = {"input_tokens": usage.get("prompt_tokens"),
            "output_tokens": usage.get("completion_tokens"),
            "cost_usd": usage.get("cost")}

    # 모델이 코드펜스나 머리말을 붙이는 경우가 있어 첫 '{'~마지막 '}' 만 취한다
    text = "".join(chunks)
    i, j = text.find("{"), text.rfind("}")
    if i == -1 or j <= i:
        raise APIError(f"응답에서 JSON 객체를 찾지 못했습니다: {text[:200]!r}")
    text = text[i:j + 1]
    dump = os.environ.get("API_DUMP") or os.environ.get("MONO_DUMP")
    if dump:
        with open(dump, "w", encoding="utf-8") as f:
            f.write(text)
    try:
        return json.loads(text), used
    except ValueError as e:
        raise APIError(f"JSON 파싱 실패: {e}")
