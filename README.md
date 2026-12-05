# 안디옥 모임방

안디옥교회 신우회 · 초중고등부 출석 / 공지·광고 / 기도제목 / 데나리온 은행

- 화면: GitHub Pages (`index.html`) — Apps Script 안내 배너 없음
- 데이터: 구글시트 + Apps Script API (`apps-script/Code.gs`)

## 링크
- 초중고등부: `https://vmaker1.github.io/antioch/?s=school`
- 신우회: `https://vmaker1.github.io/antioch/?s=sinwoo`

## 설치
1. 새 구글시트 → 확장 프로그램 → Apps Script → `apps-script/Code.gs` 붙여넣기
2. `setup` 실행 (관리자 비밀번호는 '설정' 시트에 무작위로 만들어짐)
3. 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자)
4. 나온 `/exec` 주소를 `index.html`의 `API_URL`에 넣기
