# HR Risk Dashboard

사용자가 지정한 인사 엑셀을 분석해 퇴직 위험의 참고 지표와 담당자용·공유용 대시보드를 만드는 Claude Code 플러그인입니다. 정해진 가중치로 지표를 계산하고, 점수를 산출하기에 정보가 부족하면 미분류로 표시합니다.

## 설치

두 가지 설치 경로가 있습니다. 용도에 맞는 쪽을 고르세요.

| 구분 | 커뮤니티판 | 전체 기능판 |
| --- | --- | --- |
| 표시 이름 / ID | HR Risk Review / `hr-risk-review` | HR Risk Dashboard / `hr-plugin` |
| 설치 위치 | Claude 공식 디렉터리 | 이 GitHub 저장소(Claude Code 마켓플레이스) |
| 용도 | 개인 식별 정보 없는 조직 단위 집계 검토, Markdown 공유 요약 | 엑셀 자동 분석, 담당자용·공유용 HTML 대시보드 |
| 스크립트·엑셀 자동 분석·HTML 자동 생성 | 포함하지 않음 | 포함 |

### 1. 커뮤니티판 (Claude 공식 디렉터리)

Claude 공식 디렉터리에 등록된 **HR Risk Review**입니다. 소스는 이 저장소의 [`community/README.md`](community/README.md)에서 확인할 수 있습니다.

1. Claude 웹 또는 데스크톱 앱에서 [claude.ai/customize](https://claude.ai/customize)로 이동합니다.
2. **플러그인 → 둘러보기(Discover)** 에서 `HR Risk Review`를 검색합니다.
3. **추가(Add)** 를 누릅니다.

같은 Claude 계정으로 로그인한 Claude Code에도 동기화됩니다. 디렉터리 이용 방법은 [공식 안내](https://support.claude.com/en/articles/14328846-browse-skills-connectors-and-plugins-in-one-directory)를 참고하세요.

### 2. 전체 기능판 (Claude Code)

터미널에서 마켓플레이스를 추가하고 플러그인을 설치합니다.

```bash
claude plugin marketplace add tbvjvsladla/hr-risk-skill
claude plugin install hr-plugin@hr-risk-skill
```

Claude Code 대화창에서는 같은 동작을 슬래시 명령으로도 실행할 수 있습니다.

```text
/plugin marketplace add https://github.com/tbvjvsladla/hr-risk-skill.git
/plugin install hr-plugin@hr-risk-skill
```

현재 버전은 0.1.1이며 [릴리스 노트](https://github.com/tbvjvsladla/hr-risk-skill/releases/tag/hr-plugin--v0.1.1)에서 확인할 수 있습니다.

Python 3이 필요합니다. 엑셀을 다룰 때는 실행할 파이썬 환경에 `openpyxl`을 미리 준비하세요. 원본 엑셀을 연결하지 않고 `results.json`으로 대시보드를 만들 때는 표준 라이브러리만 사용합니다.

## 제공 기능 (전체 기능판)

| 스킬 | 결과 |
| --- | --- |
| `hr-risk-analysis` | 직원·조직별 참고 지표, 분석 엑셀, Markdown 요약, `results.json` |
| `hr-risk-dashboard` | 담당자용 `dashboard.html`, 조직 집계 중심의 공유용 `dashboard_share.html` |

### 사용 예시

- “지정한 합성 인사 엑셀을 기준일 2026-04-30로 분석하고 등급별 인원과 데이터 한계를 알려 줘.”
- “분석 결과 `results.json`으로 담당자용과 공유용 대시보드를 각각 만들어 줘.”
- “분석 결과와 기준일이 같은 원본 엑셀을 연결해 월별 연장근로 추이를 표시해 줘.”

## 데이터 처리와 사용 범위

Python 스크립트는 명시한 로컬 입력을 읽고 지정한 출력 폴더에 결과를 저장합니다. 플러그인 스크립트에는 외부로 파일을 보내는 기능이 없습니다. Claude에서 파일을 직접 업로드하거나 직원별 데이터를 채팅에 붙여 넣는 경우 해당 서비스의 데이터 처리 방식이 적용됩니다.

담당자용 출력에는 가명 직원 ID와 개인 단위 지표가 포함됩니다. 공유용 HTML에는 직원 행과 가명 ID를 포함하지 않습니다. 출력 파일은 사용자가 삭제할 때까지 출력 폴더에 남으므로, 권한이 제한된 폴더에서 보관하세요.

점수는 내부 지원 검토에 참고하는 규칙 기반 지표입니다. 퇴직 확률로 해석하거나 채용·평가·보상·징계·해고를 결정하는 데 사용하지 마세요. 사람이 문맥과 근거를 확인한 뒤 활용 범위를 결정합니다.

피드백과 설치 문제는 [GitHub Issues](https://github.com/tbvjvsladla/hr-risk-skill/issues)에 알려 주세요. 예제나 재현 자료는 합성 데이터로 준비해 주세요.
