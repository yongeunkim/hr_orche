# hr-plugin

인사 데이터 엑셀로 **퇴직 위험(먼저 확인할 순서)** 을 분석하고, 결과를 **대시보드**로 보여 주는 Claude Code 플러그인입니다.

| 스킬 | 언제 쓰나 | 결과 |
|---|---|---|
| `/hr-plugin:hr-risk` | 매월 초, 원본 인사 데이터 엑셀로 위험 등급을 매길 때 | `퇴직위험_결과_YYYYMM.xlsx`, `요약_YYYYMM.md` |
| `/hr-plugin:make_dashboard` | 위 결과 엑셀을 화면으로 보거나 공유본이 필요할 때 | `dashboard.html`(내부용), `dashboard_share.html`(공유용) |
| `/hr-plugin:monthly-report` | "이번 달 HR 보고" — 분석 → 대시보드 → 검토를 한 번에 | `runs/<run>/` 의 01~03 JSON, final.json, 결과 파일 |

## 0.2.0 멀티 에이전트 구성
- **팀장(오케스트레이터)**: `monthly-report/SKILL.md` — 순서·브리프·돌려받을 것·검토 게이트·멈춤·금지
- **서브에이전트** (`agents/`): `hr-analyst`(hr-risk로 분석) · `dashboard-builder`(make_dashboard로 화면) · `hr-reviewer`(읽기 도구만, T1~T7 판정)
- **규칙·계약**: `monthly-report/reference/team_rules.md`(T1~T7), `CONTRACT.md` — 플러그인은 CLAUDE.md를 읽지 않으므로 스킬 안에 둔다
- **훅** (`hooks/hooks.json` → `scripts/block-share.sh`): 사람이 승인하지 않은 전사 공유 명령과 데이터 엑셀의 git 업로드를 실행 직전에 거부
- 실습 자료와 결과표: `week3/` (`week3/RESULTS.md`)

## 설치
```
/plugin marketplace add <GitHub 아이디>/hr-plugin
/plugin install hr-plugin@hr-team
```
업데이트: `/plugin update hr-plugin@hr-team`

## 지키는 것
- 점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다.
- 결과 파일에 이름·사번을 넣지 않습니다. 공유본에는 개인별 행이 없습니다.
- 기준일 이후 정보(퇴사라벨 등)는 분석에 쓰지 않습니다.
- 데이터 엑셀(.xlsx)은 저장소에 올리지 않습니다.

> 데이터: NVIDIA Nemotron-Personas-Korea 기반 가상 합성 데이터(수업용). 실존 인물·조직과 무관합니다.
