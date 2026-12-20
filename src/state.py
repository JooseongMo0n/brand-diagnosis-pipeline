# -*- coding: utf-8 -*-
"""처리 원장 — 어떤 업체를 언제 어떤 입력으로 처리했는지 기록한다.

조사 데이터가 5명의 연구원에게서 순차적으로 들어오므로, docs/ 에 새 문서가
쌓일 때마다 전체를 다시 돌리는 것은 낭비다(서술 1건당 API 비용이 든다).
그래서 입력 파일의 지문을 남겨 두고, 지문이 그대로면 건너뛴다.

지문은 파일 내용의 sha256이다. mtime을 쓰면 파일을 열어보기만 해도 바뀌거나
복사 과정에서 흔들려 오탐이 난다. 연구원이 문서를 수정해 다시 주면 내용이
달라지므로 자동으로 재처리된다.
"""
import hashlib
import json
import os
import re
import unicodedata

from .normalize import company_dir

LEDGER = ".runs.json"

# 업체 폴더의 배치 순번 접두사 — `01_업체42`, `02.업체50`
SEQ_RE = re.compile(r"^\d+[._\-\s]*")


def _nfc(s):
    return unicodedata.normalize("NFC", s)


def _seq_strip(base):
    return SEQ_RE.sub("", base).strip()


def _is_input(fn):
    fn = _nfc(fn)
    if fn.startswith("~$") or fn == ".DS_Store":
        return False
    return fn.lower().endswith((".docx", ".pdf"))


def input_files(docs_dir, name):
    """해당 업체의 입력 파일 목록(정렬).

    파일명에 업체명이 든 것 + **그 업체 폴더 안의 것**. 폴더까지 보는 이유는
    업체명 없이 오는 파일이 있어서다 — 소상공인365에서 내려받은
    `상권분석리포트.pdf`, 표기가 흔들린 여정지도. 지문에서 빠지면 그 파일을
    새로 갈아 끼워도 재처리되지 않는다."""
    want = _nfc(name)
    hits = set()
    for root, _dirs, files in os.walk(docs_dir):
        for f in files:
            if _is_input(f) and want in _nfc(f):
                hits.add(os.path.join(root, f))
    cdir = company_dir(docs_dir, name)
    if cdir:
        for f in os.listdir(cdir):
            if _is_input(f):
                hits.add(os.path.join(cdir, f))
    return sorted(hits)


def fingerprint(docs_dir, name, extra=""):
    """입력 파일들의 내용 해시. 파일이 없으면 빈 문자열."""
    paths = input_files(docs_dir, name)
    if not paths:
        return ""
    h = hashlib.sha256()
    for p in paths:
        h.update(_nfc(os.path.basename(p)).encode("utf-8"))
        with open(p, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                h.update(chunk)
    if extra:
        h.update(extra.encode("utf-8"))
    return h.hexdigest()[:16]


def load(data_dir="data"):
    path = os.path.join(data_dir, LEDGER)
    if not os.path.exists(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (ValueError, OSError):
        return {}


def save(ledger, data_dir="data"):
    os.makedirs(data_dir, exist_ok=True)
    path = os.path.join(data_dir, LEDGER)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(ledger, f, ensure_ascii=False, indent=2, sort_keys=True)
    return path


def is_stale(ledger, name, fp):
    """처리가 필요한가 — 기록이 없거나 입력 지문이 달라졌으면 True."""
    rec = ledger.get(_nfc(name))
    if not rec:
        return True
    if not fp:
        return True
    return rec.get("fingerprint") != fp


def record(ledger, name, fp, **fields):
    rec = ledger.setdefault(_nfc(name), {})
    rec["fingerprint"] = fp
    rec.update(fields)
    return ledger


def discover(docs_dir, roster):
    """docs/ 에서 처리 대상 업체명을 찾는다.

    1) 리스트(xlsx)의 업체명이 파일명에 등장하면 그 이름을 쓴다 — 표기가
       리스트 기준으로 통일된다.
    2) 리스트에 없는 업체는 **문서가 들어 있는 폴더**의 이름을 쓴다
       (업체49처럼 리스트 밖 업체가 있다).

    폴더는 몇 겹이든 상관없다 — `docs/<교수>/<업체>/` 처럼 조사자별로 묶어도
    문서가 실제로 놓인 층만 업체로 센다. 문서가 없는 층(교수님 폴더)은
    저절로 걸러지고, 업체 폴더의 `01_` 같은 순번 접두사는 뗀다.

    폴더명이 파일명과 다를 수 있어(예: 폴더 '업체01오타' / 파일
    '업체01') 파일명을 우선한다.
    """
    names, filenames = set(), []
    for root, _dirs, files in os.walk(docs_dir):
        for f in files:
            if f.lower().endswith(".docx") and not f.startswith("~$"):
                filenames.append(_nfc(f))

    for nm in roster:
        n = _nfc(nm)
        if any(n in fn for fn in filenames):
            names.add(n)

    root_abs = os.path.abspath(docs_dir)
    for root, _dirs, files in os.walk(docs_dir):
        if os.path.abspath(root) == root_abs:
            continue                      # 루트에는 여러 업체가 섞인다
        inner = [_nfc(f) for f in files
                 if f.lower().endswith(".docx") and not f.startswith("~$")]
        if not inner:
            continue                      # 문서가 없는 층 — 조사자 폴더 등
        if any(n in fn for n in names for fn in inner):
            continue                      # 이미 명부 이름으로 잡힌 업체
        cand = _seq_strip(_nfc(os.path.basename(root)))
        if cand:
            names.add(cand)
    return sorted(names)
