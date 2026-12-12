# 모티프 신차검수 앱 (inspection-app)

2026-12-12 기준 라이브 버전입니다.

- index.html : 검수 앱 본체 (Netlify gentle-paprenjak-03ae39, 단일 파일)
- report-server/Code.gs : 리포트 저장 · 열람 · 문자 발송 서버 (Apps Script, 웹 앱으로 배포)
- report-viewer/ : 문자 속 짧은 주소(motif-report.netlify.app/<번호>) 뷰어
  - index.html : 루트 페이지
  - loader.html : 로딩 화면 후 리포트를 불러와 표시
  - _redirects : 모든 주소를 loader.html로 연결

비밀 값은 저장소에 없습니다. 솔라피 키 등은 Apps Script 프로젝트 설정의 스크립트 속성에 넣습니다.
(SOLAPI_KEY, SOLAPI_SECRET, SOLAPI_FROM, SOLAPI_PFID, KAKAO_TEMPLATE_ID, COPY_TO)
