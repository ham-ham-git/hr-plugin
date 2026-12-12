# hr-plugin

매월 인사 데이터를 분석하고 HR 담당자가 확인할 내용을 대시보드로 정리합니다.

- `/hr-plugin:hr-risk` — 월별 인사 자료에서 90일 내 자발적 퇴사 관련 신호와 확인 순서를 정리합니다.
- `/hr-plugin:make_dashboard` — 결과 엑셀로 내부용과 공유용 HTML을 만듭니다. 같은 기준일의 원본을 추가하면 직원별 현황과 추이를 표시합니다.

Claude Code에서 hr-team 마켓플레이스를 등록한 뒤 아래 명령으로 설치합니다.

```text
/plugin install hr-plugin@hr-team
```
