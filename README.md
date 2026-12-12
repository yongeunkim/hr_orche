# hr-plugin

인사 데이터 엑셀로 **퇴직 위험(먼저 확인할 순서)** 을 분석하고, 결과를 **대시보드**로 보여 주는 Claude Code 플러그인입니다.

| 스킬 | 언제 쓰나 | 결과 |
|---|---|---|
| `/hr-plugin:hr-risk` | 매월 초, 원본 인사 데이터 엑셀로 위험 등급을 매길 때 | `퇴직위험_결과_YYYYMM.xlsx`, `요약_YYYYMM.md` |
| `/hr-plugin:make_dashboard` | 위 결과 엑셀을 화면으로 보거나 공유본이 필요할 때 | `dashboard.html`(내부용), `dashboard_share.html`(공유용) |

## 설치
```
/plugin marketplace add <GitHub 아이디>/hr-plugin
/plugin install hr-plugin@hr-team
```

## 지키는 것
- 점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다.
- 결과 파일에 이름·사번을 넣지 않습니다. 공유본에는 개인별 행이 없습니다.
- 기준일 이후 정보(퇴사라벨 등)는 분석에 쓰지 않습니다.
- 데이터 엑셀(.xlsx)은 저장소에 올리지 않습니다.

> 데이터: NVIDIA Nemotron-Personas-Korea 기반 가상 합성 데이터(수업용). 실존 인물·조직과 무관합니다.
