
// ══════════════════════════════════════════════════════════════
//  포트폴리오 데모 전용 기능
// ══════════════════════════════════════════════════════════════
// onclick 속성 안에 넣을 문자열 인자를 안전하게 인코딩 (따옴표·줄바꿈 대응)
function jsArg(v) {
  return JSON.stringify(String(v == null ? '' : v)).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
}
// 첫 화면: 오늘이 기간에 포함된(진행 중) 기수를 자동 선택해 대시보드를 채운다
function selectDefaultCohort() {
  if (!cohorts.length || currentCohortId) return;
  const today = todayLocalStr();
  const running = cohorts.find(c => String(c['시작일']) <= today && today <= String(c['종료일']));
  const target = running || cohorts[cohorts.length - 1];
  document.getElementById('global-cohort').value = target['기수ID'];
  onCohortChange();
}
// 현재 보고 있는 화면의 데이터를 다시 불러온다 (기수 변경 · 포털에서 돌아왔을 때)
function refreshActivePage() {
  const active = document.querySelector('.page.active');
  const id = active ? active.id.replace('page-', '') : '';
  if (id === 'attendance') {
    loadAttendance();
    const mtab = document.getElementById('att-tab-matrix');
    if (mtab && mtab.classList.contains('active')) initStudentAttendanceTab();
  }
  if (id === 'makeup') { loadMakeupRequests(); loadMakeupEnrollRequests(); }
  if (id === 'portal') loadPortalPage();
  if (id === 'cohort') renderCohorts();
  if (id === 'qrcheckin') onQrCohortChange();
}
// 모바일 사이드바
function toggleSidebar() {
  const open = !document.getElementById('sidebar').classList.contains('open');
  document.getElementById('sidebar').classList.toggle('open', open);
  document.getElementById('nav-backdrop').classList.toggle('open', open);
}
function closeSidebar() {
  const sb = document.getElementById('sidebar');
  if (!sb) return;
  sb.classList.remove('open');
  document.getElementById('nav-backdrop').classList.remove('open');
}
// 학습자 포털 미리보기 (같은 데이터를 공유하는 휴대폰 화면)
function openPortalDemo() {
  const layer = document.getElementById('portal-demo');
  const frame = document.getElementById('portal-frame');
  if (!frame.getAttribute('src')) frame.setAttribute('src', 'portal.html');
  layer.hidden = false;
  document.body.style.overflow = 'hidden';
}
async function closePortalDemo() {
  document.getElementById('portal-demo').hidden = true;
  document.body.style.overflow = '';
  if (!currentCohortId) return;
  await Promise.all([loadStudents(), loadSchedules()]);
  loadDashboard();
  refreshActivePage();
}
document.addEventListener('keydown', e => {
  if (e.key === 'Escape' && !document.getElementById('portal-demo').hidden) closePortalDemo();
});
// 데모 데이터 초기화
async function resetDemo() {
  if (!(await uiConfirm('데모 데이터를 처음 상태로 되돌릴까요?\n이 브라우저에서 바꾼 내용(출결 · 보강 처리 · 등록 · 삭제)이 모두 사라집니다.'))) return;
  GAS.reset();
  location.reload();
}
// QR 리더기 시뮬레이션: 실제 리더기처럼 키 이벤트를 한 글자씩 보낸 뒤 Enter를 보낸다
async function populateQrSimStudents(cohortId) {
  const sel = document.getElementById('qr-sim-student');
  if (!sel) return;
  if (!cohortId) { sel.innerHTML = '<option value="">기수를 먼저 선택하세요</option>'; return; }
  try {
    const list = await api('getStudents', { cohortId });
    sel.innerHTML = list.filter(s => s['상태'] === '활성')
      .map(s => `<option value="${s['QR코드']}">${s['이름']} · ${s['QR코드']}</option>`).join('');
  } catch(e) { sel.innerHTML = '<option value="">수강생을 불러오지 못했습니다</option>'; }
}
async function simulateQrScan() {
  const val = document.getElementById('qr-sim-student').value;
  if (!val) { toast('수강생을 선택하세요', 'warn'); return; }
  if (document.activeElement && document.activeElement.blur) document.activeElement.blur();
  for (const ch of val) {
    const code = /[0-9]/.test(ch) ? 'Digit' + ch : 'Key' + ch.toUpperCase();
    document.dispatchEvent(new KeyboardEvent('keydown', { key: ch, code, bubbles: true }));
    await new Promise(r => setTimeout(r, 18));
  }
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', bubbles: true }));
}
(function () {
  const original = onQrCohortChange;
  onQrCohortChange = async function () {
    await original();
    populateQrSimStudents(document.getElementById('qr-cohort').value);
  };
})();
// QR 체크인 화면을 열 때 상단에서 고른 기수를 기본값으로 사용
(function () {
  const originalGoPage = goPage;
  goPage = function (id) {
    if (id === 'qrcheckin') {
      populateCohortSelects();
      const qc = document.getElementById('qr-cohort');
      if (qc && !qc.value && currentCohortId) qc.value = currentCohortId;
    }
    originalGoPage(id);
  };
})();
// 데모 메일함: 실제 발송 대신 화면에 표시
function renderDemoOutbox() {
  const box = document.getElementById('demo-outbox');
  if (!box) return;
  const list = GAS.outbox();
  if (!list.length) {
    box.innerHTML = '<div class="empty"><div class="empty-text">발송된 메일이 없습니다.<br>학습자 포털에서 보강 요청을 보내거나 마스터 권한 이양을 요청하면 여기에 표시됩니다.</div></div>';
    return;
  }
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;');
  box.innerHTML = list.map(m => `<div class="outbox-item">
      <div><b>${esc(m.subject)}</b></div>
      <div class="text-sm">받는 사람: ${esc(m.to)} · ${esc(m.at)}</div>
      <pre>${esc(m.body)}</pre>
    </div>`).join('');
}
GAS.on(ev => {
  if (ev.type !== 'mail') return;
  const m = ev.mail;
  if (/인증 코드/.test(m.subject)) {
    uiDialog({ title: '📧 메일 발송 (데모)', message: '받는 사람: ' + m.to + '\n제목: ' + m.subject + '\n\n' + m.body,
      note: '운영 버전에서는 실제 이메일로 발송됩니다. 데모에서는 내용을 화면에 보여드립니다.', cancelValue: true });
  } else {
    toast('📧 관리자 알림 메일 발송: ' + m.subject.replace('[루멘코칭아카데미] ', ''), 'info');
  }
  renderDemoOutbox();
});
