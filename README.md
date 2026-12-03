# 코치 양성과정 LMS · 포트폴리오 데모

전문코치 양성과정의 **출결 · 보강 · 수료**를 관리하는 경량 LMS의 시연용 사이트입니다.
운영 버전은 **Google Apps Script + Google Sheets**로 동작하며, 이 저장소는 서버 없이 브라우저만으로 실행되는 데모입니다.

> 기관명(루멘코칭아카데미), 인물, 수강생, 일정은 모두 **가상 데이터**입니다.

## 바로 써 보기

- **관리자 화면**: 사이트에 접속하면 마스터 관리자로 자동 로그인됩니다.
- **학습자 포털**: 상단의 [학습자 포털 보기] 또는 `portal.html`에서 체험용 계정을 누르면 로그인됩니다.
- **QR 체크인**: [QR 체크인] 메뉴의 리더기 시뮬레이션으로 출석 처리를 확인할 수 있습니다.
- 바꾼 내용은 방문자 브라우저에만 저장되며, [데이터 초기화]로 처음 상태로 되돌릴 수 있습니다.
- 가상 데이터의 날짜는 접속한 날을 기준으로 매일 다시 생성되어, 언제 열어도 "오늘 교육"이 표시됩니다.

## 구조

```
관리자 웹 / 학습자 모바일 포털 / USB QR 리더기
        │  action 기반 요청 + 세션 토큰
        ▼
Apps Script 웹앱 (Code.gs) ── 라우터 · 역할별 권한 검사 · 출결/보강/수료 로직
        │                    └ MailApp: 관리자 OTP, 권한 이양 인증, 보강 알림
        ▼
Google Sheets (기수 · 수강생 · 교육일정 · 출결 · 포털계정 · 관리자 · OTP · 보강요청 · 보강수강신청 · 모듈설정)
```

이 데모는 `SpreadsheetApp`, `Utilities`, `MailApp`, `ContentService`를 브라우저에서 재현한 실행 환경(`src/runtime.js`) 위에서
운영 서버 코드(Code.gs)를 거의 그대로 실행합니다.

| 파일 | 내용 |
|---|---|
| `index.html` | 관리자 화면 |
| `portal.html` | 학습자 모바일 포털 |
| `backend.js` | 빌드 결과: 실행 환경 + 서버 코드 + 권한 검사 + 가상 데이터 |
| `demo-ui.js` | 대화상자 · 파일 미리보기 도우미 |
| `src/runtime.js` | Apps Script API 브라우저 구현 |
| `src/auth.js` | 세션 토큰 발급과 역할별 권한 검사 |
| `src/seed.js` | 가상 데이터 생성 |

## 사용 기술

Google Apps Script · Google Sheets · HtmlService · MailApp · Vanilla JavaScript · SheetJS · qrcode.js
