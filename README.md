# 소상공인 브랜드 진단 보고서 파이프라인 (공개판)

**Summary.** A Python pipeline that turns small-business field research — a 102-item brand
survey, an owner interview and a customer-journey map, all submitted as Word files — into a
13–15 page brand diagnosis report in PDF and Word. Scores are computed deterministically
(102 items → 17 dimensions → 3 areas → maturity level Lv.1–4); an LLM writes only the
interpretation of those scores; the report is laid out with Jinja2 + headless Chrome. It was
used to issue reports for 50 small businesses in one round (2026-08-14 – 2026-10-14). This
repository is a public edition: all real survey data, generated narratives and business names
have been removed, and a fictional sample business is included instead.

---

## 문제

소상공인 50곳에 같은 기준으로 진단 보고서를 내야 했다. 사람이 한 부씩 쓰면 두 가지가 어렵다.

- **일관성.** 조사자 5인이 설문 응답을 표시하는 방식이 15가지 이상이었다(V 표기, 음영,
  형광, 도형, 글자색 등). 같은 응답을 사람마다 다르게 읽으면 업체 간 점수를 비교할 수 없다.
- **시간.** 한 부가 A4 13~15쪽이고 50부를 62일 안에 내야 했다. 점수표, 그림, 서술을 손으로
  맞추면 한 부를 고칠 때마다 나머지 49부와 어긋난다.

그래서 **점수는 코드가 정하고 AI는 "왜 그 점수인가"만 쓰는** 파이프라인을 만들었다.

## 흐름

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

- 차원 하나는 6문항 × 5점 = 30점이다. 평균은 합계를 응답 문항 수로 나눈다.
- 영역은 Ⅰ 브랜드 전략(A~E), Ⅱ 브랜드 생성(F~K), Ⅲ 브랜드 실행(L~Q)이다. 강점은 평균 4.0 이상, 약점은 2.5 이하로 본다.
- 성숙단계는 평균 3.0에 못 미치는 가장 기초 영역이 정한다. Ⅰ이 미달이면 Lv.1, Ⅱ면 Lv.2, Ⅲ이면 Lv.3이고, 셋 다 3.0 이상이면 Lv.4다.
- 보고서 본문의 약 62%가 LLM 서술이다. 점수, 표, 그림, 판독 문장, 인용은 코드가 조립한다.

## 설계 결정과 함정

1. **점수는 코드가, 해석은 AI가 맡는다.** 채점(`score.py`)과 그림 밑 판독 문장(`reads.py`)에는
   AI가 없다. 모델은 주어진 점수를 인용만 하고, 다시 계산하지 못하게 프롬프트로 막았다. 이 분리는
   62일 동안 한 번도 깨지지 않았다.
2. **표기를 열거하지 않는다.** 처음에는 아는 표기(V, ✓, ■ …)를 목록으로 두었다. 그런데 새로 들어온
   9개 업체 중 8개가 0점으로 읽혔다. 그래서 규칙을 바꿨다. 응답 칸은 늘 ①~⑤라는 고정점을 쓰므로,
   **원형에서 벗어난 칸을 선택으로 본다.** 표기 우선순위는 문서 102행 전체에서 배운다
   (`parse_survey._convention`). 신호는 찍음, 지움, 음영, 형광, 도형, 글자색, 글자꼴, 적음 8종으로
   늘었지만 틀은 그대로다.
3. **과금 전 검증 관문을 둔다.** 설문지 끝에 조사자가 손으로 계산한 요약표가 있다. 이 표를 코드
   채점과 대조하고, 어긋나면 API를 부르기 전에 멈춘다. 한 업체에서 L차원 오독(코드 21점, 조사자
   17점)을 이 대조가 잡았다.
4. **코드가 못 쓰는 값은 모델에게도 주지 않는다.** 설립일과 업력을 나란히 주면 모델이 둘을
   산술로 엮었다. '설립 2개월' 같은 모순이 네 번 나왔다. 파생값을 함께 주지 않는 것으로 정리했다.
5. **가변 값에 고정 글자를 붙이지 않는다.** 업체명 뒤 조사 '는'(받침 있는 업체 24개),
   '5천만 미만 원'(45부 중 21부), 표 제목 '영역Ⅰ'(45부 전부)이 그런 결함이었다. 한 부에서는 맞고
   다른 부에서 틀리기 때문에 눈 검수로는 발행 뒤에야 보였다. 조사와 단위는 값을 보고 코드가
   고르도록 바꿨다. 1회차 회고는 다음 과제로 **발행 전 지면 자동 점검**을 꼽았다.

이 밖에 PDF 폰트 문제도 있었다. OTF(CFF)를 쓰면 Chrome이 글자를 Type 3로 박아 13쪽이 2.6MB까지
부풀었다. TTF로 바꾸고 한자를 서브셋해 발행본 50부의 Type 3 폰트를 0으로 만들었다(`scripts/`).

## 결과 (1회차, 2026-08-14 ~ 2026-10-14)

| 항목 | 값 |
|---|---|
| 발행 | 50개 업체 · PDF 50부(정본) + Word 50부(부본) |
| 쪽수 | 13쪽 2부 · 14쪽 40부 · 15쪽 8부 (중앙값 14) |
| 성숙단계 분포 | Lv.1 12 · Lv.2 11 · Lv.3 10 · Lv.4 17 |
| API | 103회 호출 · 36개 업체 96,584원(하한) · 1회 생성 단가 1,352원 → 437원(라우터 이전 후) |
| 서술 경로 | 36개 업체 API · 14개 업체 서브에이전트(API 장애·키 만료 시) |
| 규모 | Python 8,259행 · 템플릿·CSS 1,108행 · 변경 기록 81건 (1회차 종료 시점) |

50개 업체 전체에서 가장 낮은 영역은 브랜드 실행(Ⅲ)이었다. 평균은 2.78이고, 50개 중 32개가
3.00에 못 미쳤다. 차원별 최저는 Q 성과측정·데이터 관리(2.56)였다. 모든 수치는 대표의 자기응답
기준이며, 원 저장소의 회고 문서에서 옮겼다.

## 샘플 실행

`samples/`에는 가상 업체 **'모퉁이커피'**(동네 카페)가 있다. 업체, 인물, 응답, 인용은 모두
지어낸 것이다.

```
samples/
  build_inputs.py               가상 입력 생성기 (실제 서식과 같은 표 구조)
  docs/업체_리스트.xlsx          명부 한 행
  docs/모퉁이커피/*.docx         설문지 · 고객여정지도 · 인터뷰지
  narrative/모퉁이커피.json      서술 — LLM 호출 없이 사람이 직접 씀
  모퉁이커피.pdf                 위 입력으로 렌더한 보고서 (13쪽)
```

### 준비 (macOS)

```bash
pip install -r requirements.txt
brew install poppler                 # pdftotext · pdffonts
# Google Chrome 필요 (/Applications/Google Chrome.app) — PDF를 headless로 굽는다
```

폰트는 저장소에 없다(아래 '열린 결정' 참고). 다음 순서로 만든다.

1. [Pretendard](https://github.com/orioncactus/pretendard) OTF(Regular, SemiBold, Bold)를
   `~/Library/Fonts`에 설치한다.
2. `pip install fonttools cu2qu`을 실행한다.
3. `python3 scripts/otf2ttf.py`를 실행한다. Pretendard TTF가 `assets/fonts/`에 생긴다.
4. `python3 scripts/hanja_subset.py`를 실행한다. Noto Sans KR 한자 서브셋을 내려받아 만든다.

폰트가 없어도 렌더는 된다. 다만 시스템 폰트로 대체된다.

### 실행 (무료 — API를 부르지 않는다)

```bash
python3 -m samples.build_inputs        # 입력 docx 다시 만들기 (선택)
python3 -m src.report --docs samples/docs --name 모퉁이커피 \
        --narrative samples/narrative --out out
# → out/모퉁이커피.pdf (13쪽). --docx 를 붙이면 Word 부본도 만든다
python3 -m src.report --docs samples/docs --name 모퉁이커피 --parse-only   # 파싱·채점·검증만
```

샘플의 예상 판정은 Ⅰ 3.33, Ⅱ 3.19, Ⅲ 2.72, 전체 3.07, **Lv.3 확장기**다. 손님이 찾아오는
업태인데 상권 리포트가 없으므로 검증 단계에서 경고 1건이 나온다. 이 경우 보고서는 '사업 환경'
장으로 대체된다.

서술을 API로 새로 받으려면 `.env.example`을 `.env`로 복사하고 `OPENROUTER_API_KEY`를 채운다.
그다음 `--api --regen`을 붙인다. 이 명령은 **과금**된다.

## 구조

```
src/
  report.py          CLI — 파싱 → 검증 → 채점 → 그림 → 서술 → 렌더
  parse_survey.py    설문지 — 표기를 열거하지 않고 '원형에서 벗어난 칸'을 읽는다
  parse_journey.py   고객여정지도        parse_interview.py  인터뷰지(docx · pdf)
  parse_market.py    상권 리포트 PDF     parse_roster.py     명부 xlsx + names.json
  parse_images.py    문서 속 화면 캡처   normalize.py        세 파서 통합
  verify.py          과금 전 관문        score.py · constants.py  채점 엔진 · 17차원 메타데이터
  charts.py · reads.py  그림 · 판독 문장
  prompt.py · api.py · narrative.py · relines.py  서술 프롬프트 · LLM 클라이언트 · 검증 · 줄바꿈 복원
  render.py · paginate.py · render_docx.py  HTML→PDF · 목차 쪽수 · Word 렌더러
  state.py · cost.py  처리 원장 · 비용 집계
templates/  report.html.j2 · styles.css
scripts/    otf2ttf.py · hanja_subset.py  (폰트 준비)
samples/    가상 업체 입력 · 서술 · 보고서
```

## 공개판에 대하여

이 저장소는 실제 업무 저장소에서 **코드만 옮긴 공개판**이다. git 히스토리도 새로 시작했다.

- **뺀 것**
  - 실제 업체의 설문, 인터뷰, 여정 원본
  - 실제 업체의 서술(`narrative/`)과 발행 보고서
  - 명부와 이름 교정표의 실제 항목
  - API 사용 원장
  - `.env`
  - 내부 운영 문서(CLAUDE.md, PITFALLS.md, CHANGELOG.md, RETROSPECTIVE.md). 코드 주석에 이 문서들을 가리키는 말이 남아 있다.
- **고친 것**: 코드 주석에 사례로 적혀 있던 실제 업체명은 `업체01`~`업체50`으로 바꿨다. 조사자 폴더명은 `researcher_a`~`e`로, 원문 인용은 일반 예시로 바꿨다. 프로그램 표기도 일반 명칭으로 바꿨다.
- **설문 문항**: 102개 문항의 원문은 연구소 자료라 싣지 않았다. 차원 이름, 문항 수, 응답 칸 구조만 남겼다(`src/constants.py`). 샘플 설문지의 문항 글은 자리표시다. 파서는 문항 번호(A1~Q6)와 ①~⑤ 칸만 읽으므로 채점에는 영향이 없다. 각 차원이 무엇을 묻는지는 다음 예처럼 바꿔 쓴 것으로만 소개한다.
  - A 시장·산업 환경 이해: "우리 업종의 시장 흐름을 파악하고 있는가"
  - K 상표·지식재산 보호: "브랜드 이름의 상표 등록을 검토했는가"
  - Q 성과측정·데이터 관리: "매출·재방문을 정기적으로 기록하는가"
- **라이선스**: 아직 정하지 않았다. LICENSE 파일이 없으므로 저작권자의 허락 없이 재사용할 수 없다.
