// ── 서버 측 권한 검사 (원본 대비 보안 개선) ───────────────────────
// 원본은 화면에서만 메뉴를 숨겼고 서버는 누구의 요청이든 실행했다.
// 개선: 로그인 성공 시 서버가 무작위 토큰을 발급하고, 모든 요청에서 토큰과 역할을 검사한다.
//  - 학습자 요청의 studentId / cohortId 는 body가 아니라 토큰에서 꺼낸다(다른 학습자 조회 차단).
//  - 마스터 전용 기능의 요청자 이름도 body가 아니라 토큰의 신원으로 결정한다.
//  - 대표코치(조회 전용)는 서버에서도 쓰기 요청이 거부된다.
const AUTH_PUBLIC  = ['getCohorts', 'portalLogin', 'adminRequestOtp', 'adminVerifyOtp', 'demoAdminLogin', 'demoListAccounts'];
const AUTH_STUDENT = ['getMyAttendance', 'getMyQr', 'changeAccessCode', 'requestMakeup', 'requestMakeupEnroll'];
const AUTH_VIEW    = ['getStudents', 'getSchedules', 'getAttendance', 'getStats', 'getModuleStatus', 'getModuleConfig',
                      'getPortalAccounts', 'getAdminList', 'getMakeupRequests', 'getMakeupEnrollRequests'];
const AUTH_MASTER  = ['addAdminAccount', 'deleteAdminAccount', 'setRepCoach', 'clearRepCoach',
                      'requestMasterTransfer', 'confirmMasterTransfer'];
const SESSION_HOURS = 12;

function issueToken(info) {
  const bytes = new Uint8Array(24);
  crypto.getRandomValues(bytes);
  const token = Array.from(bytes, b => b.toString(16).padStart(2, '0')).join('');
  db.sessions[token] = Object.assign({ exp: Date.now() + SESSION_HOURS * 3600 * 1000 }, info);
  return token;
}
function readSession(token) {
  const s = token && db.sessions[token];
  if (!s) return null;
  if (s.exp < Date.now()) { delete db.sessions[token]; return null; }
  return s;
}
// 반환값이 문자열이면 거부 사유, null이면 통과. 통과 시 body의 신원 필드를 토큰 기준으로 덮어쓴다.
function authorize(action, body) {
  if (AUTH_PUBLIC.indexOf(action) > -1) return null;
  const s = readSession(body.token);
  if (!s) return '로그인이 필요합니다. 다시 로그인해 주세요.';
  if (AUTH_STUDENT.indexOf(action) > -1 && s.role === 'student') {
    body.studentId = s.studentId;
    body.cohortId = s.cohortId;
    return null;
  }
  // 관리자는 '대상자별 출결' 화면에서 학습자와 같은 출결 집계(getMyAttendance)를 조회할 수 있다.
  const adminView = action === 'getMyAttendance' || AUTH_VIEW.indexOf(action) > -1;
  if (AUTH_STUDENT.indexOf(action) > -1 && !adminView) return '학습자 전용 기능입니다.';
  if (s.role !== 'admin') return '관리자 권한이 필요합니다.';
  const admin = findAdmin(s.name);                 // 권한은 매 요청마다 시트 기준으로 다시 판정
  if (!admin) return '관리자 계정을 찾을 수 없습니다.';
  body.requesterName = s.name; body.fromName = s.name; body.adminName = s.name;
  if (adminView) return null;
  if (admin['대표코치여부'] === 'Y') return '대표코치 계정은 조회만 할 수 있습니다.';
  if (AUTH_MASTER.indexOf(action) > -1 && admin['마스터여부'] !== 'Y') return '마스터 관리자만 사용할 수 있습니다.';
  return null;
}

// ── 데모 전용 액션 ─────────────────────────────────────────────
// 포트폴리오 링크로 들어온 방문자를 OTP 메일 없이 마스터 관리자로 로그인시킨다.
function demoAdminLogin() {
  const master = getAdminList().find(a => a['마스터여부'] === 'Y') || getAdminList()[0];
  return {
    result: 'OK', name: master['이름'], email: master['이메일'],
    isMaster: master['마스터여부'] === 'Y', isRepCoach: master['대표코치여부'] === 'Y',
    token: issueToken({ role: 'admin', name: master['이름'] }),
  };
}
// 학습자 포털 로그인 화면에 보여줄 체험용 계정
function demoListAccounts() {
  const accounts = getPortalAccounts();
  const cohorts = getCohorts();
  return DEMO_ACCOUNTS.map(d => {
    const a = accounts.find(x => x['이름'] === d.name);
    if (!a) return null;
    const c = cohorts.find(x => x['기수ID'] === a['기수ID']);
    return { cohortId: a['기수ID'], cohortName: c ? c['기수명'] : '', name: a['이름'], code: a['접속코드'], note: d.note };
  }).filter(Boolean);
}
