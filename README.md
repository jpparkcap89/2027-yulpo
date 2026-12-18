# 율포초등학교 연간 교육활동 계획 (2027학년도)

- 주소: https://calendar.yulpo.es.kr
- 프론트엔드: 이 저장소 `index.html` (GitHub Pages)
- 백엔드·DB: Google Apps Script + 구글 시트 「연월중 행사 관리」
  - `2027 Events` 시트: 2027학년도 (2027.1 ~ 2028.2, 편집 가능)
  - `행사자료` 시트: 2026학년도 (참고용, 읽기 전용)
  - `Settings` 시트: 학교 정보·관리자 암호 (2026 앱과 공유)

## 연도 선택
헤더의 학년도 선택 상자로 바꿀 수 있고, `?year=2026`처럼 주소로 바로 열 수도 있습니다.

## 백엔드 코드
`gas/CalendarApi.gs`를 Apps Script 프로젝트에 같은 이름으로 넣어 두었습니다.
`Code.gs`의 `doGet(e)` 첫 줄에 아래 한 줄이 있어야 합니다.

```js
if (e && e.parameter && e.parameter.action) return calendarApiGet_(e);
```

## 다음 학년도 추가 (예: 2028)
1. `CalendarApi.gs`의 `CAL_YEARS`에 `'2028': { sheet: '2028 Events', editable: true }`를 추가하고, 2027을 `editable: false`로 바꿉니다.
2. `CAL_DEFAULT_YEAR`를 `'2028'`로 바꿉니다.
3. 배포 관리에서 기존 배포(calendar.yulpo.es.kr API)를 새 버전으로 수정합니다. 주소는 그대로 유지됩니다.
