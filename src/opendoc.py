# -*- coding: utf-8 -*-
"""docx를 여는 한 자리.

python-docx로 바로 열면 **글자가 통째로 사라지는 문서**가 있다.

구글 문서에서 내보낸 docx는 문단과 칸의 글자를 `w:sdt`(콘텐츠 컨트롤)로 한 겹
감싼다. 그런데 python-docx의 `paragraph.runs`는 `w:p`의 **직속** `w:r`만 보므로
그 껍질 안은 읽지 못한다. 업체04 고객여정지도가 그랬다 — 표 여덟 개가 모두
잡히는데 칸이 전부 빈 문자열이라 '여정 표를 찾지 못함'으로 끝났다. Word로 열면
멀쩡히 보이기 때문에 원본을 봐도 알 수 없다.

    <w:p>
      <w:sdt>
        <w:sdtPr><w:tag w:val="goog_rdk_2"/></w:sdtPr>
        <w:sdtContent><w:r><w:t>고객이 검색한다</w:t></w:r></w:sdtContent>
      </w:sdt>
    </w:p>

**껍질만 벗기고 안의 run은 그대로 둔다.** 글자도 서식도 `w:sym`도 건드리지
않으므로, 설문지의 서식 신호(음영·형광·글자색·글자꼴) 판정은 이 처리의 영향을
받지 않는다. 껍질이 없는 문서에서는 아무 일도 일어나지 않는다.

조사자가 어떤 편집기를 쓰는지는 고를 수 없는 조건이다. 문서를 여는 자리를
하나로 모아 둔 이유가 그것이다 — 다음에 또 다른 껍질이 오면 여기만 고친다.
"""
from docx import Document
from docx.oxml.ns import qn


def open_docx(path):
    """docx를 열어 편집기가 씌운 껍질을 벗긴 문서를 돌려준다."""
    doc = Document(path)
    unwrap_sdt(doc.element)
    return doc


def unwrap_sdt(root):
    """`w:sdt` 껍질을 벗겨 안의 요소를 제자리로 올린다.

    껍질이 중첩될 수 있어 더 나오지 않을 때까지 되풀이한다. `w:sdtPr`(껍질의
    메타데이터)는 글자가 아니므로 껍질과 함께 사라진다.
    """
    while True:
        sdts = root.findall(".//" + qn("w:sdt"))
        if not sdts:
            return
        for sdt in sdts:
            parent = sdt.getparent()
            if parent is None:      # 앞서 벗긴 껍질에 딸려 이미 떨어져 나갔다
                continue
            content = sdt.find(qn("w:sdtContent"))
            at = list(parent).index(sdt)
            if content is not None:
                for child in list(content):
                    parent.insert(at, child)
                    at += 1
            parent.remove(sdt)
