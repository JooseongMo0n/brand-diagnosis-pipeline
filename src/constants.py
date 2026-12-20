# -*- coding: utf-8 -*-
"""브랜드 진단 도구의 고정 메타데이터.

원본 설문지( (정량조사)브랜드진단_설문지 )의 구조를 코드로 고정한다.
설문 문항 텍스트가 업체마다 동일하므로, 파싱은 '어느 셀이 선택됐는가'만
읽고 문항/차원/영역 메타데이터는 여기서 가져온다. (파싱 견고성 ↑)
"""

# 원문자 → 점수
CIRCLED = {"①": 1, "②": 2, "③": 3, "④": 4, "⑤": 5}
CIRCLED_CHARS = set(CIRCLED.keys())

# 응답 셀에 선택 표시로 쓰일 수 있는 마크.
# 조사는 교수 5인이 나눠 진행하고 각자 표기가 다르다. 이 목록은 '알고 있는
# 표기'일 뿐 완전할 수 없으므로, PART3 판독은 이 목록에 의존하지 않는다 —
# 칸이 ①~⑤ 원형에서 벗어났는지로 읽는다(parse_survey._signals 참고).
MARK_TOKENS = ["V", "v", "√", "✓", "✔", "O", "o", "ⓥ", "●", "◉", "x", "X", "체크",
               "■", "☑", "☒", "▣", "◼", "◾", "★", "◆", "→"]

# 원문자를 지우고 대신 찍은 '까만 원문자'. 값도 알려주지만, 위치(열)로 읽으므로
# 여기서는 원형에서 벗어났다는 신호로만 쓴다.
FILLED_CIRCLED = {"❶": 1, "❷": 2, "❸": 3, "❹": 4, "❺": 5,
                  "➊": 1, "➋": 2, "➌": 3, "➍": 4, "➎": 5}

# 체크박스
CHECKED_BOX = "■"
UNCHECKED_BOX = "□"

# 3대 영역
AREAS = {
    "I": {"no": "Ⅰ", "name": "브랜드 전략", "en": "Brand Strategy",
          "desc": "왜·누구에게·어떤 가치로", "dims": ["A", "B", "C", "D", "E"]},
    "II": {"no": "Ⅱ", "name": "브랜드 생성", "en": "Brand Creation",
           "desc": "무엇으로 보이고 기억되는가", "dims": ["F", "G", "H", "I", "J", "K"]},
    "III": {"no": "Ⅲ", "name": "브랜드 실행", "en": "Brand Execution",
            "desc": "어떻게 경험·확산·인식되는가", "dims": ["L", "M", "N", "O", "P", "Q"]},
}

# 17개 차원 (코드 → 이름). 각 차원 6문항.
DIMENSIONS = {
    "A": {"name": "시장·산업 환경 이해", "area": "I"},
    "B": {"name": "고객·타겟 정의", "area": "I"},
    "C": {"name": "경쟁·포지셔닝", "area": "I"},
    "D": {"name": "차별화·핵심가치(USP)", "area": "I"},
    "E": {"name": "미션·비전·목표", "area": "I"},
    "F": {"name": "네이밍·언어 자산", "area": "II"},
    "G": {"name": "브랜드 스토리·메시지", "area": "II"},
    "H": {"name": "로고·비주얼 아이덴티티(VI)", "area": "II"},
    "I": {"name": "패키지·공간·인쇄물", "area": "II"},
    "J": {"name": "톤앤매너·일관성", "area": "II"},
    "K": {"name": "상표·지식재산(IP) 보호", "area": "II"},
    "L": {"name": "브랜드 경험·고객여정", "area": "III"},
    "M": {"name": "디지털·온라인 채널 운영", "area": "III"},
    "N": {"name": "콘텐츠·마케팅 커뮤니케이션", "area": "III"},
    "O": {"name": "유통·판로 확장", "area": "III"},
    "P": {"name": "고객관계·충성도", "area": "III"},
    "Q": {"name": "성과측정·데이터 관리", "area": "III"},
}

DIM_CODES = list(DIMENSIONS.keys())  # A..Q (문서 순서)
QUESTIONS_PER_DIM = 6
SCALE_MAX = 5

# 종합 성숙단계 판정표 (원문 '브랜드 컨설팅·코칭 단계 판정')
MATURITY_LEVELS = {
    1: {"name": "도입기", "focus_area": "I",
        "awareness": "브랜드 개념·전략 미정립, 인식 거의 없음",
        "coaching": "영역Ⅰ 전략 정립부터 집중"},
    2: {"name": "성장기", "focus_area": "II",
        "awareness": "기본 자산 보유, 일관성·인식 부족",
        "coaching": "영역Ⅱ 생성·아이덴티티 강화"},
    3: {"name": "확장기", "focus_area": "III",
        "awareness": "브랜드 운영 안정, 실행·확산 미흡",
        "coaching": "영역Ⅲ 실행·인식제고 고도화"},
    4: {"name": "성숙기", "focus_area": "III",
        "awareness": "통합 브랜딩 체계·고객 인식 확립",
        "coaching": "자립화·확장 로드맵 설계"},
}

# 강/약점 판정 임계값 (5점 평균 기준)
STRONG_THRESHOLD = 4.0
WEAK_THRESHOLD = 2.5
