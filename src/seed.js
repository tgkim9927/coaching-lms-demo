// ── 가상 데이터 (포트폴리오 데모용) ───────────────────────────────
// 실제 기관·인물과 무관한 가상 데이터이며, 날짜는 접속일(KST)을 기준으로 매일 다시 계산된다.
const SEED_VERSION = 3;
const DEMO_ACCOUNTS = [
  { name: '권수아', note: '보강 요청 대기 · 보강 인정 이력' },
  { name: '박지호', note: '차기 기수 보강 수강 신청 이력' },
  { name: '신유준', note: '전 회차 출석 · 오늘 체크인 완료' },
];
const DEMO_COHORTS = [
  { key: 'A', name: '전문코치 양성과정 15기', desc: '평일 저녁반 (완료)', firstOffset: -84,
    students: ['김하준','이서연','박지호','최민서','정예준','강서윤','조도윤','윤지우','장시우','임하은','한주원','오채원','서지안'] },
  { key: 'B', name: '전문코치 양성과정 16기', desc: '주말 집중반 (진행 중)', firstOffset: -35,
    students: ['신유준','권수아','황은우','안지유','송건우','류다인','전태윤','홍소율','고승민','문가은','양준서','배나윤','백현우'] },
];
// 10회차 커리큘럼: 모듈 코드 / 회차명 / 강사 / 교재
const DEMO_SESSIONS = [
  ['BSC', '1회차 · 코칭의 이해와 코치의 존재 방식', '정하늘', '워크북'],
  ['BSC', '2회차 · 경청과 질문의 기본기', '정하늘', '워크북,핸드아웃'],
  ['BSC', '3회차 · 코칭 대화 모델 실습', '윤서진', '워크북,사례집'],
  ['CMP', '4회차 · 신뢰와 안전감 형성', '윤서진', '사례집'],
  ['CMP', '5회차 · 알아차림을 이끄는 질문', '한도윤', '사례집,핸드아웃'],
  ['CMP', '6회차 · 목표 설정과 실행 설계', '한도윤', '워크북'],
  ['GRP', '7회차 · 그룹 코칭 퍼실리테이션', '정하늘', '핸드아웃'],
  ['GRP', '8회차 · 팀 코칭 시뮬레이션', '윤서진', '사례집,부록'],
  ['PRC', '9회차 · 실전 코칭 시연과 피드백', '한도윤', '부록'],
  ['PRC', '10회차 · 수료 평가와 코치 선언', '정하늘', '워크북,부록'],
];
const DEMO_PLACES = ['강남 교육센터 3층 세미나실 A', '강남 교육센터 3층 세미나실 B', '온라인 (Zoom)'];

function mulberry32(a) {
  return function () {
    a |= 0; a = a + 0x6D2B79F5 | 0;
    let t = Math.imul(a ^ a >>> 15, 1 | a);
    t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
    return ((t ^ t >>> 14) >>> 0) / 4294967296;
  };
}
function daysFromCivilGS(y, m, d) {
  y -= (m <= 2 ? 1 : 0);
  const era = Math.floor((y >= 0 ? y : y - 399) / 400);
  const yoe = y - era * 400;
  const doy = Math.floor((153 * (m + (m > 2 ? -3 : 9)) + 2) / 5) + d - 1;
  const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy;
  return era * 146097 + doe - 719468;
}
function addDaysYMD(ymd, n) {
  const z = daysFromCivilGS(+ymd.slice(0, 4), +ymd.slice(5, 7), +ymd.slice(8, 10)) + n;
  const [y, m, d] = civilFromDays(z);
  return y + '-' + String(m).padStart(2, '0') + '-' + String(d).padStart(2, '0');
}

function seedDemoData() {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = n => ss.getSheetByName(n);
  const rnd = mulberry32(20261203);
  const pick = arr => arr[Math.floor(rnd() * arr.length)];
  const today = todayKST();
  let seq = 0;
  const id = p => p + '_' + (1700000000000 + (++seq) * 7919) + '_' + Math.floor(rnd() * 1e6).toString(36);
  const stamp = (ymd, hh, mm) => ymd + ' ' + String(hh).padStart(2, '0') + ':' + String(mm).padStart(2, '0') + ':00';

  // 관리자: 마스터 1 / 일반 1 / 대표코치 1
  const adm = sh(SHEET_NAMES.ADMINS);
  adm.getRange(2, 1, adm.getLastRow() - 1, 6).setValues(SEED_ADMINS.map((a, i) => [
    'ADM_' + (i + 1), a.name, a.email, a.master ? 'Y' : 'N', stamp(addDaysYMD(today, -200 + i * 30), 10, 0), a.rep ? 'Y' : 'N',
  ]));
  const masterName = SEED_ADMINS[0].name, staffName = SEED_ADMINS[1].name;

  const cohortIds = {}, scheduleIds = {}, studentIds = {};
  DEMO_COHORTS.forEach((c, ci) => {
    const cid = 'COH_' + c.key;
    cohortIds[c.key] = cid;
    const first = addDaysYMD(today, c.firstOffset);
    const last = addDaysYMD(first, 7 * (DEMO_SESSIONS.length - 1));
    sh(SHEET_NAMES.COHORTS).appendRow([cid, c.name, first, last, c.desc, stamp(addDaysYMD(first, -30), 9, 12)]);

    // 수강생 + 포털 계정
    studentIds[c.key] = c.students.map((name, si) => {
      const sid = 'STU_' + c.key + String(si + 1).padStart(2, '0');
      const phone = '010-' + String(2000 + Math.floor(rnd() * 7999)) + '-' + String(1000 + Math.floor(rnd() * 8999));
      let qr = 'Q'; for (let i = 0; i < 8; i++) qr += pick('ABCDEFGHJKLMNPQRSTUVWXYZ23456789');
      sh(SHEET_NAMES.STUDENTS).appendRow([sid, cid, name, phone, qr, stamp(addDaysYMD(first, -14), 14, 5 + si), '활성', '', '', '', '']);
      let code = pick('ABCDEFGHJKLMNPQRSTUVWXYZ') + pick('23456789');
      for (let i = 0; i < 6; i++) code += pick('ABCDEFGHJKLMNPQRSTUVWXYZ23456789');
      const lastSeen = rnd() < 0.6 ? stamp(addDaysYMD(today, -Math.floor(rnd() * 10)), 8 + Math.floor(rnd() * 12), Math.floor(rnd() * 59)) : '';
      sh(SHEET_NAMES.PORTALS).appendRow(['ACC_' + sid, sid, cid, name, code, stamp(addDaysYMD(first, -7), 11, 30), lastSeen]);
      return sid;
    });

    // 교육일정 10회 (매주 같은 요일)
    const schHeaders = sh(SHEET_NAMES.SCHEDULES).getRange(1, 1, 1, sh(SHEET_NAMES.SCHEDULES).getLastColumn()).getValues()[0];
    scheduleIds[c.key] = DEMO_SESSIONS.map((s, k) => {
      const schId = 'SCH_' + c.key + String(k + 1).padStart(2, '0');
      const row = {
        '일정ID': schId, '기수ID': cid, '교육일': addDaysYMD(first, 7 * k), '교육명': s[1],
        '시작시간': c.key === 'A' ? '19:00' : '09:30', '종료시간': c.key === 'A' ? '22:00' : '17:30',
        '장소': k === 4 ? DEMO_PLACES[2] : DEMO_PLACES[ci], '비고': k === 9 ? '수료식 진행' : '',
        '강사명': s[2], '교재종류': s[3],
        '준비물': k === 0 ? '네임텐트, 워크북 15부' : (k === 9 ? '수료증, 꽃다발' : ''),
        '메모': k === 2 ? '실습 3인 1조 편성' : '',
      };
      sh(SHEET_NAMES.SCHEDULES).appendRow(schHeaders.map(h => row[h] !== undefined ? row[h] : ''));
      return schId;
    });

    // 모듈 판정 기간: 모듈의 첫 회차 ~ 마지막 회차
    MODULE_DEFS.forEach(def => {
      const idx = DEMO_SESSIONS.map((s, k) => s[0] === def.code ? k : -1).filter(k => k > -1);
      sh(SHEET_NAMES.MODULE_CONFIG).appendRow([cid, def.code, def.label,
        addDaysYMD(first, 7 * idx[0]), addDaysYMD(first, 7 * idx[idx.length - 1])]);
    });
  });

  // 보강 방법: 15기 일정 → 온라인 / 차기 기수(16기) 연계 / 기타 안내
  const schSheet = sh(SHEET_NAMES.SCHEDULES);
  const schData = schSheet.getDataRange().getValues(), sH = schData[0];
  const iM = sH.indexOf('보강방법'), iL = sH.indexOf('보강연계일정ID'), iE = sH.indexOf('보강기타내용');
  for (let r = 1; r < schData.length; r++) {
    const sid = schData[r][0], key = sid.slice(4, 5), k = +sid.slice(5) - 1;
    const methods = ['ONLINE'];
    let linked = '', etc = '';
    if (key === 'A' && k >= 6) { methods.push('NEXT'); linked = scheduleIds.B[k]; }
    if (key === 'A' && k === 3) { methods.push('ETC'); etc = '코칭 실습 녹음 1회분과 성찰 일지를 제출하면 보강으로 인정합니다.'; }
    if (key === 'B') methods.push('OPEN');
    schSheet.getRange(r + 1, iM + 1).setValue(methods.join(','));
    schSheet.getRange(r + 1, iL + 1).setValue(linked);
    schSheet.getRange(r + 1, iE + 1).setValue(etc);
  }

  // 출결: 지난 회차는 약 90% 출석, 오늘(16기 6회차)은 오전 체크인 진행 중
  const forcedAbsent = { '권수아': [1, 2], '박지호': [3, 7], '오채원': [5], '배나윤': [0] };
  const att = sh(SHEET_NAMES.ATTENDANCE);
  const absents = [];
  DEMO_COHORTS.forEach(c => {
    const first = addDaysYMD(today, c.firstOffset);
    DEMO_SESSIONS.forEach((s, k) => {
      const date = addDaysYMD(first, 7 * k);
      if (date > today) return;
      c.students.forEach((name, si) => {
        const sid = studentIds[c.key][si];
        let present;
        if (date === today) present = name === '신유준' || rnd() < 0.5;   // 체크인 진행 중
        else if (forcedAbsent[name]) present = forcedAbsent[name].indexOf(k) === -1;
        else if (name === '신유준') present = true;
        else present = rnd() < 0.92;
        if (present) {
          att.appendRow([id('ATT'), sid, cohortIds[c.key], scheduleIds[c.key][k], name, date, s[1], '', '',
            '참석', '', rnd() < 0.85 ? 'QR태깅' : '수기']);
        } else if (date < today) {
          absents.push({ c, k, name, sid, date, title: s[1] });
          if (rnd() < 0.5) att.appendRow([id('ATT'), sid, cohortIds[c.key], scheduleIds[c.key][k], name, date, s[1], '', '',
            '불참', pick(['개인 사정', '업무 일정', '건강 사유']), '수기']);
        }
      });
    });
  });

  // 보강확인요청: 대기 / 승인 / 거절이 고루 보이도록 구성
  const mk = sh(SHEET_NAMES.MAKEUP);
  const plan = [['권수아', 1, '승인'], ['권수아', 2, '대기'], ['박지호', 3, '거절'], ['오채원', 5, '대기'], ['배나윤', 0, '승인']];
  plan.forEach(([name, k, status]) => {
    const a = absents.find(x => x.name === name && x.k === k);
    if (!a) return;
    const reqAt = stamp(addDaysYMD(a.date, 2), 10, 12 + k);
    const done = status !== '대기';
    mk.appendRow([id('MU'), a.sid, cohortIds[a.c.key], scheduleIds[a.c.key][k], name, a.date, a.title, reqAt, status,
      done ? stamp(addDaysYMD(a.date, 3), 15, 40) : '', done ? staffName : '']);
    if (status === '승인') {
      const data = att.getDataRange().getValues(), h = data[0];
      let row = -1;
      for (let r = 1; r < data.length; r++) if (data[r][1] === a.sid && data[r][3] === scheduleIds[a.c.key][k]) { row = r + 1; break; }
      if (row > 0) {
        att.getRange(row, h.indexOf('상태') + 1).setValue('참석');
        att.getRange(row, h.indexOf('비고') + 1).setValue('(보강인정)');
        att.getRange(row, h.indexOf('등록방법') + 1).setValue('보강인정');
      } else {
        att.appendRow([id('ATT'), a.sid, cohortIds[a.c.key], scheduleIds[a.c.key][k], name, a.date, a.title, '', '', '참석', '(보강인정)', '보강인정']);
      }
    }
  });

  // 보강수강신청: 15기 박지호 → 16기 8회차로 신청(대기)
  const pj = absents.find(x => x.name === '박지호' && x.k === 7);
  if (pj) sh(SHEET_NAMES.MAKEUP_ENROLL).appendRow([id('MEN'), pj.sid, cohortIds.A, scheduleIds.A[7], scheduleIds.B[7], '박지호',
    stamp(addDaysYMD(today, -3), 21, 4), '대기', '', '']);

  // 모듈 수료: 15기는 앞의 3개 모듈 처리 완료(일부 미수료), 마지막 모듈은 확인 대기
  const stu = sh(SHEET_NAMES.STUDENTS), sData = stu.getDataRange().getValues(), stH = sData[0];
  for (let r = 1; r < sData.length; r++) {
    if (sData[r][1] !== cohortIds.A) continue;
    const name = sData[r][2];
    ['BSC', 'CMP', 'GRP'].forEach(code => {
      const notDone = (name === '박지호' && code === 'GRP') || (name === '오채원' && code === 'CMP');
      stu.getRange(r + 1, stH.indexOf('수료_' + code) + 1).setValue(notDone ? 'N' : 'Y');
    });
  }
  // 대시보드에 처리 이력이 보이도록 마스터 이름으로 일부 기록
  void masterName;
}
