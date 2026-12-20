# 소상공인 브랜드 진단 보고서 파이프라인 (공개판)

Summary. This is a public edition of a Python pipeline that issued brand diagnosis reports
(13 to 15 pages, PDF and Word) for 50 small businesses between 2026.08.14. and 2026.10.14.,
using a 102-item survey, an owner interview and a customer-journey map submitted as Word files.
Scores are computed by code without an LLM (102 items, 17 dimensions, 3 areas, maturity
Lv.1 to Lv.4); an LLM writes only the interpretation of those scores, and the report is laid
out with Jinja2 and headless Chrome. All real survey data, generated narratives and business
names have been removed, and a fictional sample business is included instead.

---

## 1. 개요

이 저장소는 소상공인 50개 업체의 브랜드 진단 보고서를 동일 기준으로 발행하기 위해 만든 Python 파이프라인의 공개판이다. 점수는 코드가 산정하고, AI는 그 점수가 나온 이유만 서술한다.

- 발행 조건: 50개 업체, 업체당 A4 13~15쪽, 발행 기한 62일
- 일관성 문제
  - 조사자 5인의 설문 응답 표기 방식이 15종 이상(V 표기, 음영, 형광, 도형, 글자색 등)
  - 같은 응답을 조사자마다 다르게 판독하면 업체 간 점수 비교가 불가능함
- 작업량 문제
  - 점수표, 그림, 서술을 수작업으로 맞추면 한 부를 고칠 때마다 나머지 49부와 어긋남
- 대응 방향: 점수 산정은 코드가, 점수의 해석은 AI가 맡는 구조 채택

## 2. 처리 흐름

```mermaid
flowchart LR
    A["입력<br/>설문지·인터뷰지·고객여정지도 docx<br/>+ 업체 명부 xlsx"] --> B["파싱·정규화<br/>parse_* → normalize"]
    B --> V{"검증 관문<br/>verify.py<br/>조사자 요약표 대조"}
    V -- 치명 --> X["중단<br/>(과금 전)"]
    V -- 통과 --> C["채점<br/>102문항 → 17차원 → 3영역 → Lv.1~4<br/>score.py · AI 없음"]
    C --> D["그림·판독 문장<br/>charts.py · reads.py · AI 없음"]
    D --> E["LLM 서술<br/>prompt.py → api.py<br/>narrative/업체.json"]
    E --> F["검수<br/>칸 단위 재생성 · 손 수정"]
    F --> G["조판<br/>Jinja2 → HTML → Chrome → PDF<br/>render_docx.py → Word"]
```

- 차원 점수: 6문항 × 5점 = 30점 만점. 평균은 합계를 응답 문항 수로 나눈 값
- 영역 구분: Ⅰ 브랜드 전략(A~E), Ⅱ 브랜드 생성(F~K), Ⅲ 브랜드 실행(L~Q)
- 강점·약점 기준: 평균 4.0 이상은 강점, 2.5 이하는 약점
- 성숙단계: 평균 3.0에 미달하는 영역 중 가장 기초 영역이 결정
  - Ⅰ 미달 시 Lv.1, Ⅱ 미달 시 Lv.2, Ⅲ 미달 시 Lv.3, 세 영역 모두 3.0 이상이면 Lv.4
- 본문 구성: 보고서 본문의 약 62%가 LLM 서술. 점수, 표, 그림, 판독 문장, 인용은 코드가 조립

## 3. 주요 설계 결정

### 3.1 채점과 해석의 분리

- 채점(`score.py`)과 그림 하단 판독 문장(`reads.py`)은 AI 없이 코드로 생성함
- 모델은 주어진 점수를 인용만 하며, 재계산하지 못하도록 프롬프트에서 제한함
- 운영 기간 62일 동안 이 분리가 깨진 사례 없음

### 3.2 응답 표기 판독

- 초기에는 알려진 표기(V, ✓, ■ 등)를 목록으로 열거해 판독함
- 이 방식으로는 새로 들어온 9개 업체 중 8개 업체가 0점으로 판독됨
- 응답 칸이 항상 ①~⑤의 고정 형태라는 점에 착안해, 원형에서 벗어난 칸을 선택으로 보는 규칙으로 변경함
- 표기 우선순위는 문서 102행 전체에서 학습함(`parse_survey._convention`)
- 판독 신호는 이후 8종(찍음, 지움, 음영, 형광, 도형, 글자색, 글자꼴, 적음)으로 늘었으나 판정 규칙은 그대로 유지함

### 3.3 모델 입력 제한

- 코드가 쓰지 못하는 값은 모델에도 넘기지 않음
- 설립일과 업력을 함께 넘겼을 때 모델이 두 값을 산술로 결합해 '설립 2개월' 같은 모순 문장을 4회 작성함
- 이후 파생값을 함께 넘기지 않는 방식으로 정리함

## 4. 품질 관리

### 4.1 과금 전 검증 관문

- 설문지 끝에는 조사자가 손으로 계산한 요약표가 있음
- 이 요약표와 코드 채점 결과를 대조하고, 어긋나면 API 호출 전에 처리를 중단함
- 한 업체의 L차원 오독(코드 21점, 조사자 17점)을 이 대조 단계에서 발견함

### 4.2 가변 값에 붙은 고정 문자열

가변 값 뒤에 고정 글자를 붙여 생긴 결함은 아래 3건이다.

| 결함 | 영향 범위 |
|---|---|
| 업체명 뒤 조사 '는' | 받침 있는 업체 24개 |
| '5천만 미만 원' | 45부 중 21부 |
| 표 제목 '영역Ⅰ' | 45부 전부 |

- 한 부에서는 맞고 다른 부에서는 틀리는 결함이어서, 육안 검수로는 발행 후에야 발견됨
- 조사와 단위를 코드가 값에 따라 고르도록 변경함
- 1회차 회고에서 다음 과제로 발행 전 지면 자동 점검을 제시함

### 4.3 PDF 폰트

- OTF(CFF)를 쓰면 Chrome이 글자를 Type 3 폰트로 삽입해 13쪽 보고서가 2.6MB까지 커짐
- TTF로 변환하고 한자를 서브셋해 발행본 50부의 Type 3 폰트를 0건으로 줄임(`scripts/`)

## 5. 1회차 결과 (2026.08.14.~2026.10.14.)

| 항목 | 값 |
|---|---|
| 발행 | 50개 업체 · PDF 50부(정본) + Word 50부(부본) |
| 쪽수 | 13쪽 2부 · 14쪽 40부 · 15쪽 8부 (중앙값 14) |
| 성숙단계 분포 | Lv.1 12 · Lv.2 11 · Lv.3 10 · Lv.4 17 |
| API | 103회 호출 · 36개 업체 96,584원(하한) · 1회 생성 단가 1,352원에서 437원으로 감소(라우터 이전 후) |
| 서술 경로 | 36개 업체 API · 14개 업체 서브에이전트(API 장애·키 만료 시) |
| 규모 | Python 8,259행 · 템플릿·CSS 1,108행 · 변경 기록 81건 (1회차 종료 시점) |

- 50개 업체 전체에서 가장 낮은 영역은 브랜드 실행(Ⅲ)으로, 평균 2.78이며 50개 중 32개 업체가 3.00에 미달함
- 차원별 최저는 Q 성과측정·데이터 관리(2.56)
- 모든 수치는 대표자 자기응답 기준이며, 원 저장소의 회고 문서에서 옮김

## 6. 샘플 실행

`samples/`에는 가상 업체 '모퉁이커피'(동네 카페)의 입력과 결과물이 있다. 업체, 인물, 응답, 인용은 모두 지어낸 것이다.

```
samples/
  build_inputs.py               가상 입력 생성기 (실제 서식과 같은 표 구조)
  docs/업체_리스트.xlsx          명부 한 행
  docs/모퉁이커피/*.docx         설문지 · 고객여정지도 · 인터뷰지
  narrative/모퉁이커피.json      서술 (LLM 호출 없이 사람이 직접 씀)
  모퉁이커피.pdf                 위 입력으로 렌더한 보고서 (13쪽)
```

### 6.1 준비 (macOS)

```bash
pip install -r requirements.txt
brew install poppler                 # pdftotext · pdffonts
# Google Chrome 필요 (/Applications/Google Chrome.app). PDF를 headless로 생성
```

폰트는 라이선스 결정 전까지 저장소에 넣지 않는다(8. 공개 범위의 라이선스 항목 참조). 아래 순서로 직접 만든다.

1. [Pretendard](https://github.com/orioncactus/pretendard) OTF(Regular, SemiBold, Bold)를 `~/Library/Fonts`에 설치
2. `pip install fonttools cu2qu` 실행
3. `python3 scripts/otf2ttf.py` 실행. `assets/fonts/`에 Pretendard TTF 생성
4. `python3 scripts/hanja_subset.py` 실행. Noto Sans KR 한자 서브셋을 내려받아 생성

- 폰트가 없어도 렌더는 되나, 시스템 폰트로 대체됨

### 6.2 실행 (API 미호출, 무료)

```bash
python3 -m samples.build_inputs        # 입력 docx 다시 만들기 (선택)
python3 -m src.report --docs samples/docs --name 모퉁이커피 \
        --narrative samples/narrative --out out
# 출력 out/모퉁이커피.pdf (13쪽). --docx 를 붙이면 Word 부본도 생성
python3 -m src.report --docs samples/docs --name 모퉁이커피 --parse-only   # 파싱·채점·검증만
```

- 샘플의 예상 판정: Ⅰ 3.33, Ⅱ 3.19, Ⅲ 2.72, 전체 3.07, Lv.3 확장기
- 손님이 찾아오는 업태이나 상권 리포트가 없어 검증 단계에서 경고 1건이 발생하며, 이 경우 보고서는 '사업 환경' 장으로 대체됨
- 서술을 API로 새로 받으려면 `.env.example`을 `.env`로 복사하고 `OPENROUTER_API_KEY`를 입력한 뒤 `--api --regen`을 붙임. 이 명령은 과금됨

## 7. 저장소 구조

```
src/
  report.py          CLI. 파싱, 검증, 채점, 그림, 서술, 렌더 순서로 실행
  parse_survey.py    설문지. 표기를 열거하지 않고 '원형에서 벗어난 칸'을 판독
  parse_journey.py   고객여정지도        parse_interview.py  인터뷰지(docx · pdf)
  parse_market.py    상권 리포트 PDF     parse_roster.py     명부 xlsx + names.json
  parse_images.py    문서 속 화면 캡처   normalize.py        세 파서 통합
  verify.py          과금 전 관문        score.py · constants.py  채점 엔진 · 17차원 메타데이터
  charts.py · reads.py  그림 · 판독 문장
  prompt.py · api.py · narrative.py · relines.py  서술 프롬프트 · LLM 클라이언트 · 검증 · 줄바꿈 복원
  render.py · paginate.py · render_docx.py  HTML·PDF 변환 · 목차 쪽수 · Word 렌더러
  state.py · cost.py  처리 원장 · 비용 집계
templates/  report.html.j2 · styles.css
scripts/    otf2ttf.py · hanja_subset.py  (폰트 준비)
samples/    가상 업체 입력 · 서술 · 보고서
```

## 8. 공개 범위

이 저장소는 실제 업무 저장소에서 코드만 옮긴 공개판이며, git 히스토리는 새로 시작했다.

- 제외 항목
  - 실제 업체의 설문, 인터뷰, 여정 원본
  - 실제 업체의 서술(`narrative/`)과 발행 보고서
  - 명부와 이름 교정표의 실제 항목
  - API 사용 원장
  - `.env`
  - 내부 운영 문서(CLAUDE.md, PITFALLS.md, CHANGELOG.md, RETROSPECTIVE.md). 코드 주석에 이 문서들을 가리키는 표현이 남아 있음
- 변경 항목
  - 코드 주석에 사례로 적힌 실제 업체명은 `업체01`~`업체50`으로 대체
  - 조사자 폴더명은 `researcher_a`~`e`로, 원문 인용은 일반 예시로 대체
  - 프로그램 표기는 일반 명칭으로 대체
- 설문 문항
  - 102개 문항 원문은 연구소 자료이므로 싣지 않음. 차원 이름, 문항 수, 응답 칸 구조만 수록(`src/constants.py`)
  - 샘플 설문지의 문항 글은 자리표시임. 파서는 문항 번호(A1~Q6)와 ①~⑤ 칸만 읽으므로 채점에는 영향 없음
  - 각 차원이 묻는 내용은 아래와 같이 바꿔 쓴 예시로만 소개함
    - A 시장·산업 환경 이해: "우리 업종의 시장 흐름을 파악하고 있는가"
    - K 상표·지식재산 보호: "브랜드 이름의 상표 등록을 검토했는가"
    - Q 성과측정·데이터 관리: "매출·재방문을 정기적으로 기록하는가"
- 라이선스
  - 미정. LICENSE 파일이 없으므로 저작권자의 허락 없이 재사용할 수 없음
