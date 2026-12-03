/* ============================================================
 *  LMS 포트폴리오 데모 — 브라우저용 Apps Script 실행 환경
 *  ------------------------------------------------------------
 *  실제 운영 버전은 Google Apps Script(Code.gs) + Google Sheets로 동작한다.
 *  이 파일은 SpreadsheetApp / Utilities / MailApp / ContentService 를
 *  브라우저 메모리 + localStorage 위에 최소 구현하여,
 *  서버 코드(Code.gs)를 거의 수정 없이 브라우저에서 그대로 실행한다.
 * ============================================================ */
(function (global) {
  'use strict';
  // 학습자 포털이 관리자 화면 안의 iframe으로 열린 경우, 부모의 백엔드 인스턴스를 공유한다.
  try {
    if (global.parent && global.parent !== global && global.parent.GAS) {
      global.GAS = global.parent.GAS;
      return;
    }
  } catch (e) { /* 다른 출처면 무시하고 자체 인스턴스 사용 */ }

  const DB_KEY = 'lms_demo_db_v1';
  const store = {
    get(k) { try { return global.localStorage.getItem(k); } catch (e) { return null; } },
    set(k, v) { try { global.localStorage.setItem(k, v); } catch (e) { /* 저장 불가 환경: 메모리만 사용 */ } },
    del(k) { try { global.localStorage.removeItem(k); } catch (e) {} },
  };
  let db = null;           // { seedDate, sheets: { 시트명: [[...], ...] }, sessions: {}, outbox: [] }
  const listeners = [];    // 메일 발송 등 데모 이벤트 구독자

  // ── SpreadsheetApp 최소 구현 ───────────────────────────────
  function rowsOf(name) { return db.sheets[name]; }
  function lastColOf(rows) { return rows.reduce((m, r) => Math.max(m, r.length), 0); }
  class Range {
    constructor(sheet, row, col, nRows, nCols) {
      this.sheet = sheet; this.row = row; this.col = col;
      this.nRows = nRows || 1; this.nCols = nCols || 1;
    }
    getValues() {
      const rows = rowsOf(this.sheet.name), out = [];
      for (let r = 0; r < this.nRows; r++) {
        const src = rows[this.row - 1 + r] || [], line = [];
        for (let c = 0; c < this.nCols; c++) {
          const v = src[this.col - 1 + c];
          line.push(v === undefined || v === null ? '' : v);
        }
        out.push(line);
      }
      return out;
    }
    getValue() { return this.getValues()[0][0]; }
    setValues(values) {
      const rows = rowsOf(this.sheet.name);
      values.forEach((line, r) => {
        const ri = this.row - 1 + r;
        while (rows.length <= ri) rows.push([]);
        line.forEach((v, c) => { rows[ri][this.col - 1 + c] = v; });
      });
      for (const row of rows) for (let i = 0; i < row.length; i++) if (row[i] === undefined) row[i] = '';
      return this;
    }
    setValue(v) { return this.setValues([[v]]); }
    // 서식 관련 메서드는 데모에서 의미가 없으므로 체이닝만 유지한다(값은 항상 텍스트로 저장됨).
    setNumberFormat() { return this; }
    setBackground() { return this; }
    setFontColor() { return this; }
    setFontWeight() { return this; }
  }
  class Sheet {
    constructor(name) { this.name = name; }
    getName() { return this.name; }
    getLastRow() { return rowsOf(this.name).length; }
    getLastColumn() { return lastColOf(rowsOf(this.name)); }
    getMaxRows() { return Math.max(1000, this.getLastRow()); }
    getDataRange() { return new Range(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
    getRange(r, c, nr, nc) { return new Range(this, r, c, nr, nc); }
    appendRow(arr) { rowsOf(this.name).push(arr.map(v => (v === undefined || v === null) ? '' : v)); return this; }
    deleteRow(i) { rowsOf(this.name).splice(i - 1, 1); return this; }
    setFrozenRows() { return this; }
  }
  const spreadsheet = {
    getSheetByName(name) { return db.sheets[name] ? new Sheet(name) : null; },
    insertSheet(name) { if (!db.sheets[name]) db.sheets[name] = []; return new Sheet(name); },
  };
  const SpreadsheetApp = {
    getActiveSpreadsheet() { return spreadsheet; },
    getUi() { return { alert() {} }; },
  };

  // ── Utilities.formatDate (Asia/Seoul 고정) ───────────────────
  const kstParts = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Seoul', year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23',
  });
  const Utilities = {
    formatDate(date, tz, fmt) {
      const p = {};
      kstParts.formatToParts(date).forEach(x => { p[x.type] = x.value; });
      return fmt.replace('yyyy', p.year).replace('MM', p.month).replace('dd', p.day)
        .replace('HH', p.hour).replace('mm', p.minute).replace('ss', p.second);
    },
  };

  // ── MailApp: 실제 발송 대신 데모 메일함에 적재하고 화면에 알린다 ──
  const MailApp = {
    sendEmail(msg) {
      const mail = { to: msg.to, subject: msg.subject, body: msg.body, at: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss') };
      db.outbox.unshift(mail);
      db.outbox = db.outbox.slice(0, 30);
      listeners.forEach(fn => { try { fn({ type: 'mail', mail }); } catch (e) {} });
    },
  };

  // ── ContentService: JSON 문자열을 그대로 돌려준다 ──────────────
  const ContentService = {
    MimeType: { JSON: 'application/json' },
    createTextOutput(s) { return { content: s, setMimeType() { return this; }, getContent() { return this.content; } }; },
  };
  const HtmlService = null; // doGet(페이지 서빙)은 데모에서 사용하지 않는다.

  function load() {
    try { const raw = store.get(DB_KEY); return raw ? JSON.parse(raw) : null; } catch (e) { return null; }
  }
  function persist() { store.set(DB_KEY, JSON.stringify(db)); }

  // 아래 __CODE_GS__ 자리에 원본 Code.gs(데모용 수정 포함)와 시드 데이터가 빌드 시 삽입된다.
    // ======================= Code.gs (원본 서버 코드) =======================
  // ============================================================
  //  전문코치 양성과정 출결 관리 시스템 - Google Apps Script 백엔드
  //  v3: 일정별 강사명/교재종류/준비물/메모 추가, 다가오는 일정 지원
  // ============================================================
  const SHEET_NAMES = {
    STUDENTS:   '수강생',
    COHORTS:    '기수',
    SCHEDULES:  '교육일정',
    ATTENDANCE: '출결',
    PORTALS:    '포털계정',
    ADMIN_OTP:  '관리자OTP',
    ADMINS:     '관리자',
    MAKEUP:     '보강요청',
    MAKEUP_ENROLL: '보강수강신청',
    MODULE_CONFIG: '모듈설정',
  };
  // ── 최초 관리자 시드 데이터 (시트가 비어있을 때 1회만 사용) ──
  // 배열의 첫 번째 계정이 최초 마스터 관리자로 지정됩니다.
  const SEED_ADMINS = [   // 포트폴리오 데모용 가상 계정
    { name: '이정훈', email: 'jh.lee@lumen-coaching.example',  master: true,  rep: false },
    { name: '박소영', email: 'sy.park@lumen-coaching.example', master: false, rep: false },
    { name: '최현석', email: 'hs.choi@lumen-coaching.example', master: false, rep: true  },
  ];
  // ── 시트 초기화 ────────────────────────────────────────────
  function initSheets() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const defs = [
      { name: SHEET_NAMES.COHORTS,    headers: ['기수ID','기수명','시작일','종료일','설명','등록일시'] },
      { name: SHEET_NAMES.STUDENTS,   headers: ['수강생ID','기수ID','이름','휴대폰','QR코드','등록일시','상태','수료_BSC','수료_CMP','수료_GRP','수료_PRC'] },
      { name: SHEET_NAMES.SCHEDULES,  headers: ['일정ID','기수ID','교육일','교육명','시작시간','종료시간','장소','비고','강사명','교재종류','준비물','메모','보강방법','보강연계일정ID','보강기타내용'] },
      { name: SHEET_NAMES.ATTENDANCE, headers: ['출결ID','수강생ID','기수ID','일정ID','이름','교육일','교육명','출석시간','퇴실시간','상태','비고','등록방법'] },
      { name: SHEET_NAMES.PORTALS,    headers: ['계정ID','수강생ID','기수ID','이름','접속코드','생성일시','최근접속'] },
      { name: SHEET_NAMES.ADMIN_OTP,  headers: ['키','OTP코드','만료시각','사용여부','부가정보'] },
      { name: SHEET_NAMES.ADMINS,     headers: ['관리자ID','이름','이메일','마스터여부','등록일시','대표코치여부'] },
      { name: SHEET_NAMES.MAKEUP,     headers: ['요청ID','수강생ID','기수ID','일정ID','이름','교육일','교육명','요청일시','상태','처리일시','처리자'] },
      { name: SHEET_NAMES.MAKEUP_ENROLL, headers: ['신청ID','수강생ID','기수ID','원본일정ID','연계일정ID','이름','신청일시','상태','처리일시','처리자'] },
      { name: SHEET_NAMES.MODULE_CONFIG, headers: ['기수ID','모듈코드','모듈명','시작일','종료일'] },
    ];
    defs.forEach(({ name, headers }) => {
      let sheet = ss.getSheetByName(name);
      if (!sheet) sheet = ss.insertSheet(name);
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(headers);
        sheet.getRange(1,1,1,headers.length).setBackground('#1a1a2e').setFontColor('#ffffff').setFontWeight('bold');
        sheet.setFrozenRows(1);
      } else {
        // 기존 시트가 있으면 누락된 헤더 컬럼만 뒤에 추가 (기존 데이터 보존)
        syncHeaders(sheet, headers);
      }
    });
    // 수강생 시트의 QR코드 컬럼은 항상 텍스트로 취급되도록 서식 고정 (자동 숫자/날짜 변환 방지)
    const studentSheet = ss.getSheetByName(SHEET_NAMES.STUDENTS);
    const studentHeaders = studentSheet.getRange(1,1,1,studentSheet.getLastColumn()).getValues()[0];
    const qrColIdx = studentHeaders.indexOf('QR코드') + 1;
    if (qrColIdx > 0) {
      const qrRows = Math.max(studentSheet.getMaxRows() - 1, 1);
      studentSheet.getRange(2, qrColIdx, qrRows, 1).setNumberFormat('@');
    }
    // 출결 시트의 교육일 컬럼도 항상 텍스트로 취급되도록 서식 고정 (자동 숫자/날짜 변환 방지)
    const attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    const attHeaders = attSheet.getRange(1,1,1,attSheet.getLastColumn()).getValues()[0];
    const attDateColIdx = attHeaders.indexOf('교육일') + 1;
    if (attDateColIdx > 0) {
      const attRows = Math.max(attSheet.getMaxRows() - 1, 1);
      attSheet.getRange(2, attDateColIdx, attRows, 1).setNumberFormat('@');
    }
    // 이미 Date 타입으로 잘못 저장되어 있는 기존 출결 데이터를 텍스트로 복구
    fixAttendanceDates();
    // 관리자 시드 데이터 삽입 (최초 1회, 관리자 시트가 비어있을 때만)
    const adminSheet = ss.getSheetByName(SHEET_NAMES.ADMINS);
    if (adminSheet.getLastRow() < 2) {
      SEED_ADMINS.forEach(a => {
        adminSheet.appendRow([genId('ADM'), a.name, a.email, a.master ? 'Y' : 'N', nowStr()]);
      });
    }
    SpreadsheetApp.getUi().alert('시트 초기화/업데이트가 완료되었습니다.');
  }
  // 기존 시트에 새 헤더 컬럼만 뒤에 추가 (기존 데이터/컬럼 순서는 건드리지 않음)
  function syncHeaders(sheet, headers) {
    const lastCol = sheet.getLastColumn();
    const existing = lastCol > 0 ? sheet.getRange(1,1,1,lastCol).getValues()[0] : [];
    const missing = headers.filter(h => existing.indexOf(h) === -1);
    if (missing.length) {
      const startCol = existing.length + 1;
      sheet.getRange(1, startCol, 1, missing.length).setValues([missing]);
      sheet.getRange(1, startCol, 1, missing.length).setBackground('#1a1a2e').setFontColor('#ffffff').setFontWeight('bold');
    }
  }
  // 출결 시트의 교육일이 과거에 Date 타입으로 잘못 저장되어(자동 날짜 변환) 하루가 밀려 보이는 문제를
  // 일괄 복구한다. 이미 텍스트인 값은 건드리지 않고, Date 타입인 셀만 정확한 YYYY-MM-DD 텍스트로 재기록한다.
  function fixAttendanceDates() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!sheet) return { fixed: 0 };
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return { fixed: 0 };
    const headers = data[0];
    const idxDate = headers.indexOf('교육일');
    if (idxDate === -1) return { fixed: 0 };
    let fixed = 0;
    for (let i = 1; i < data.length; i++) {
      const val = data[i][idxDate];
      if (val instanceof Date) {
        const cell = sheet.getRange(i+1, idxDate+1);
        cell.setNumberFormat('@').setValue(normDate(val));
        fixed++;
      }
    }
    return { fixed };
  }
  // ── 응답 생성 ──────────────────────────────────────────────
  function makeRes(data) {
    return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
  }
  function ok(data) { return makeRes({ success: true, data }); }
  function err(msg) { return makeRes({ success: false, error: msg }); }
  // ── 라우터 ─────────────────────────────────────────────────
  function doGet(e) {
    const params = (e && e.parameter) ? e.parameter : {};

    if (params.page === 'portal') {
      return HtmlService.createTemplateFromFile('Portal').evaluate()
        .setTitle('출결 확인 포털')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, minimum-scale=1.0') // 👉 모바일 화면 맞춤 추가
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (!params.action && !e.postData) {
      return HtmlService.createTemplateFromFile('Index').evaluate()
        .setTitle('코치 양성과정 출결 관리')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, minimum-scale=1.0') // 👉 모바일 화면 맞춤 추가
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    return router(e);
  }
  function doPost(e) { return router(e); }
  function router(e) {
    try {
      const p = e.parameter || {};
      const action = p.action || (e.postData ? JSON.parse(e.postData.contents||'{}').action : '');
      const body   = e.postData ? JSON.parse(e.postData.contents||'{}') : p;
      const denied = authorize(action, body);            // [보안 개선] 모든 요청에서 토큰·역할 검사
      if (denied) return err(denied);
      switch (action) {
        case 'getCohorts':           return ok(getCohorts());
        case 'addCohort':            return ok(addCohort(body));
        case 'deleteCohort':         return ok(deleteCohort(body.cohortId));
        case 'getStudents':          return ok(getStudents(body.cohortId));
        case 'addStudent':           return ok(addStudent(body));
        case 'addStudentsBulk':      return ok(addStudentsBulk(body.students, body.cohortId));
        case 'deleteStudent':        return ok(deleteStudent(body.studentId));
        case 'regenerateQrCode':     return ok(regenerateQrCode(body.studentId));
        case 'regenerateQrCodesBulk':return ok(regenerateQrCodesBulk(body.cohortId));
        case 'getModuleStatus':      return ok(getModuleStatus(body.cohortId));
        case 'getModuleConfig':      return ok(getModuleConfig(body.cohortId));
        case 'saveModuleConfig':     return ok(saveModuleConfig(body.cohortId, body.configs));
        case 'updateModuleCompletion':return ok(updateModuleCompletion(body.cohortId, body.updates));
        case 'getSchedules':         return ok(getSchedules(body.cohortId));
        case 'addSchedule':          return ok(addSchedule(body));
        case 'addSchedulesBulk':     return ok(addSchedulesBulk(body.schedules, body.cohortId));
        case 'deleteSchedule':       return ok(deleteSchedule(body.scheduleId));
        case 'updateSchedule':       return ok(updateSchedule(body));
        case 'getAttendance':        return ok(getAttendance(body));
        case 'manualAttendance':     return ok(manualAttendance(body));
        case 'bulkManualAttendance': return ok(bulkManualAttendance(body));
        case 'updateAttendance':     return ok(updateAttendance(body));
        case 'deleteAttendance':     return ok(deleteAttendance(body.attendanceId));
        case 'getStats':             return ok(getStats(body.cohortId));
        case 'generatePortalAccess': return ok(generatePortalAccess(body.cohortId));
        case 'getPortalAccounts':    return ok(getPortalAccounts(body.cohortId));
        case 'deletePortalAccount':  return ok(deletePortalAccount(body.accountId));
        case 'portalLogin':          return ok(portalLogin(body.accessCode, body.cohortId));
        case 'changeAccessCode':     return ok(changeAccessCode(body));
        case 'getMyQr':              return ok(getMyQr(body.studentId));
        case 'getMyAttendance':      return ok(getMyAttendance(body.studentId, body.cohortId));
        case 'adminRequestOtp':      return ok(adminRequestOtp(body.name));
        case 'adminVerifyOtp':       return ok(adminVerifyOtp(body.name, body.otp));
        case 'getAdminList':         return ok(getAdminList());
        case 'addAdminAccount':      return ok(addAdminAccount(body));
        case 'deleteAdminAccount':   return ok(deleteAdminAccount(body));
        case 'setRepCoach':          return ok(setRepCoach(body));
        case 'clearRepCoach':        return ok(clearRepCoach(body));
        case 'requestMasterTransfer':return ok(requestMasterTransfer(body));
        case 'confirmMasterTransfer':return ok(confirmMasterTransfer(body));
        case 'requestMakeup':        return ok(requestMakeup(body));
        case 'getMakeupRequests':    return ok(getMakeupRequests(body));
        case 'approveMakeup':        return ok(approveMakeup(body));
        case 'rejectMakeup':         return ok(rejectMakeup(body));
        case 'updateScheduleMakeupInfo': return ok(updateScheduleMakeupInfo(body.updates));
        case 'requestMakeupEnroll':  return ok(requestMakeupEnroll(body));
        case 'getMakeupEnrollRequests': return ok(getMakeupEnrollRequests(body));
        case 'confirmMakeupEnroll':  return ok(confirmMakeupEnroll(body));
        case 'checkInByQR':          return ok(checkInByQR(body));
        case 'demoAdminLogin':       return ok(demoAdminLogin());
        case 'demoListAccounts':     return ok(demoListAccounts());
        default:                     return err('알 수 없는 action: ' + action);
      }
    } catch(ex) { return err(ex.message); }
  }
  // ── 유틸 ───────────────────────────────────────────────────
  function genId(prefix) {
    return prefix + '_' + Date.now() + '_' + Math.random().toString(36).substr(2,5);
  }
  function nowStr() {
    return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  }
  function todayKST() {
    return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  }
  // ── 순수 정수 연산 기반 날짜 유틸 ────────────────────────────
  // 시스템 Date 객체의 로컬 타임존/캘린더 해석에 의존하지 않고
  // 엑셀 시리얼 번호 등을 "텍스트 연/월/일"로 직접 변환하기 위한 함수.
  // (Howard Hinnant의 civil_from_days 알고리즘 기반, 순수 정수 연산)
  function civilFromDays(z) {
    z += 719468;
    const era = Math.floor((z >= 0 ? z : z - 146096) / 146097);
    const doe = z - era * 146097;
    const yoe = Math.floor((doe - Math.floor(doe/1460) + Math.floor(doe/36524) - Math.floor(doe/146096)) / 365);
    const y = yoe + era * 400;
    const doy = doe - (365*yoe + Math.floor(yoe/4) - Math.floor(yoe/100));
    const mp = Math.floor((5*doy + 2)/153);
    const d = doy - Math.floor((153*mp+2)/5) + 1;
    const m = mp + (mp < 10 ? 3 : -9);
    return [y + (m <= 2 ? 1 : 0), m, d];
  }
  // 엑셀 시리얼 번호 → "YYYY-MM-DD" (Date 객체를 전혀 사용하지 않는 순수 정수 연산)
  function excelSerialToYMD(serial) {
    const days = Math.floor(Number(serial)) - 25569; // 1970-01-01 = 25569 (엑셀 기준)
    const [y,m,d] = civilFromDays(days);
    return y + '-' + String(m).padStart(2,'0') + '-' + String(d).padStart(2,'0');
  }
  // 날짜 표준화: 어떤 형태로 들어오든 YYYY-MM-DD 문자열로 변환 (텍스트 우선 처리)
  function normDate(raw) {
    if (!raw) return '';
    if (raw instanceof Date) {
      // 시트가 자동으로 Date 타입으로 변환해버린 셀에 대한 예외 처리.
      // 스프레드시트 표준시간대를 명시적으로 지정하여 텍스트로 확정한다.
      return Utilities.formatDate(raw, 'Asia/Seoul', 'yyyy-MM-dd');
    }
    const s = String(raw).trim();
    // YYYY-MM-DD
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    // YYYY/MM/DD 또는 YYYY.MM.DD
    if (/^\d{4}[\/\.]\d{1,2}[\/\.]\d{1,2}$/.test(s)) {
      const p = s.split(/[\/\.]/);
      return p[0] + '-' + p[1].padStart(2,'0') + '-' + p[2].padStart(2,'0');
    }
    // MM/DD/YY 또는 MM/DD/YYYY
    if (/^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(s)) {
      const p = s.split('/');
      const y = p[2].length === 2 ? '20' + p[2] : p[2];
      return y + '-' + p[0].padStart(2,'0') + '-' + p[1].padStart(2,'0');
    }
    // YYYYMMDD
    if (/^\d{8}$/.test(s)) return s.slice(0,4)+'-'+s.slice(4,6)+'-'+s.slice(6,8);
    // 엑셀 시리얼 (순수 정수 연산으로 변환, Date 객체 미사용)
    if (/^\d{5}$/.test(s) && Number(s) > 40000) return excelSerialToYMD(s);
    return s.substring(0,10);
  }
  // 시간 표준화: HH:MM 문자열로 변환 (텍스트 우선 처리, Date 객체 미사용)
  function normTime(raw) {
    if (!raw) return '';
    if (raw instanceof Date) {
      return Utilities.formatDate(raw, 'Asia/Seoul', 'HH:mm');
    }
    const s = String(raw).trim();
    if (/^\d{1,2}:\d{2}(:\d{2})?$/.test(s)) {
      const p = s.split(':');
      return p[0].padStart(2,'0') + ':' + p[1];
    }
    if (s.includes('T')) {
      // ISO 문자열의 시간 부분만 텍스트로 추출 (new Date() 파싱을 사용하지 않음)
      const t = s.split('T')[1] || '';
      return t.substring(0,5);
    }
    if (/^0\.\d+$/.test(s)) {
      const totalMin = Math.round(parseFloat(s)*24*60);
      return String(Math.floor(totalMin/60)).padStart(2,'0') + ':' + String(totalMin%60).padStart(2,'0');
    }
    return s.substring(0,5);
  }
  // 일시 표준화: Date로 자동 변환된 셀도 정렬 가능한 "YYYY-MM-DD HH:mm:ss" 텍스트로 확정
  function normDateTime(raw) {
    if (!raw) return '';
    if (raw instanceof Date) return Utilities.formatDate(raw, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    return String(raw);
  }
  // 보강요청/보강수강신청 행의 날짜·일시 컬럼을 모두 텍스트로 정규화
  function normMakeupRow(r) {
    ['요청일시','신청일시','처리일시'].forEach(k => { if (k in r) r[k] = normDateTime(r[k]); });
    if ('교육일' in r) r['교육일'] = normDate(r['교육일']);
    return r;
  }
  function sheetToObjects(sheet) {
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];
    const headers = data[0];
    return data.slice(1).map(row => {
      const obj = {};
      headers.forEach((h,i) => { obj[h] = row[i]; });
      return obj;
    });
  }
  // ── OTP 공통 유틸 (관리자 로그인 / 마스터 이양 인증에 공용 사용) ──
  function getOtpSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAMES.ADMIN_OTP);
    if (!sheet) { initSheets(); sheet = ss.getSheetByName(SHEET_NAMES.ADMIN_OTP); }
    return sheet;
  }
  function clearOtpKey(sheet, key) {
    const data = sheet.getDataRange().getValues();
    for (let i = data.length-1; i >= 1; i--) {
      if (data[i][0] === key) sheet.deleteRow(i+1);
    }
  }
  // ── 관리자 계정 (마스터 관리자 기능 포함) ───────────────────
  function getAdminSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAMES.ADMINS);
    if (!sheet) { initSheets(); sheet = ss.getSheetByName(SHEET_NAMES.ADMINS); }
    return sheet;
  }
  function getAdminList() {
    return sheetToObjects(getAdminSheet());
  }
  function findAdmin(name) {
    return getAdminList().find(a => a['이름'] === name);
  }
  function isMasterAdmin(name) {
    const a = findAdmin(name);
    return !!a && a['마스터여부'] === 'Y';
  }
  function addAdminAccount(body) {
    const requesterName = body.requesterName, name = (body.name||'').trim(), email = (body.email||'').trim();
    if (!isMasterAdmin(requesterName)) return { result:'FORBIDDEN', message:'마스터 관리자만 계정을 추가할 수 있습니다.' };
    if (!name || !email) return { result:'INVALID', message:'이름과 이메일을 입력하세요.' };
    if (findAdmin(name)) return { result:'DUP', message:'이미 등록된 이름입니다.' };
    const sheet = getAdminSheet();
    const id = genId('ADM');
    sheet.appendRow([id, name, email, 'N', nowStr()]);
    return { result:'OK', adminId: id };
  }
  function deleteAdminAccount(body) {
    const requesterName = body.requesterName, targetName = body.targetName;
    if (!isMasterAdmin(requesterName)) return { result:'FORBIDDEN', message:'마스터 관리자만 계정을 삭제할 수 있습니다.' };
    const target = findAdmin(targetName);
    if (!target) return { result:'NOT_FOUND', message:'대상 관리자를 찾을 수 없습니다.' };
    if (target['마스터여부'] === 'Y') return { result:'IS_MASTER', message:'마스터 관리자는 삭제할 수 없습니다. 먼저 권한을 이양하세요.' };
    const sheet = getAdminSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = data.length-1; i >= 1; i--) {
      if (data[i][1] === targetName) { sheet.deleteRow(i+1); break; }
    }
    return { result:'OK', deleted: targetName };
  }
  // ── 대표코치(화면 뷰어) 지정 ─────────────────────────────────
  // 마스터만 지정/해제할 수 있으며, 대표코치는 항상 1명만 유지된다(지정 시 나머지는 전부 해제).
  // 서버 강제가 아니라 화면에서 편집 UI를 숨기는 "뷰어" 용도이며, 로그인 응답의 isRepCoach 값으로 프론트가 판단한다.
  function setRepCoach(body) {
    if (!isMasterAdmin(body.requesterName)) return { result:'FORBIDDEN', message:'마스터 관리자만 지정할 수 있습니다.' };
    const target = findAdmin(body.targetName);
    if (!target) return { result:'NOT_FOUND', message:'대상 관리자를 찾을 수 없습니다.' };
    if (target['마스터여부'] === 'Y') return { result:'INVALID', message:'마스터 관리자는 대표코치로 지정할 수 없습니다.' };
    const sheet = getAdminSheet(), data = sheet.getDataRange().getValues(), h = data[0];
    const iName = h.indexOf('이름'), iRep = h.indexOf('대표코치여부');
    if (iRep === -1) return { result:'ERROR', message:'대표코치여부 컬럼이 없습니다. initSheets를 먼저 실행하세요.' };
    for (let i=1;i<data.length;i++)            // 단 1명만 Y로 유지 (나머지는 전부 N)
      sheet.getRange(i+1, iRep+1).setValue(data[i][iName] === body.targetName ? 'Y' : 'N');
    return { result:'OK', repCoach: body.targetName };
  }
  function clearRepCoach(body) {
    if (!isMasterAdmin(body.requesterName)) return { result:'FORBIDDEN', message:'마스터 관리자만 해제할 수 있습니다.' };
    const sheet = getAdminSheet(), data = sheet.getDataRange().getValues();
    const iRep = data[0].indexOf('대표코치여부');
    if (iRep > -1) for (let i=1;i<data.length;i++) sheet.getRange(i+1, iRep+1).setValue('N');
    return { result:'OK', cleared:true };
  }
  // 마스터 권한 이양 1단계: 현재 마스터 본인 이메일로 인증코드 발송
  function requestMasterTransfer(body) {
    const fromName = body.fromName, toName = body.toName;
    if (!isMasterAdmin(fromName)) return { result:'FORBIDDEN', message:'마스터 관리자만 권한을 이양할 수 있습니다.' };
    if (fromName === toName) return { result:'INVALID', message:'본인에게는 이양할 수 없습니다.' };
    const target = findAdmin(toName);
    if (!target) return { result:'NOT_FOUND', message:'대상 관리자를 찾을 수 없습니다.' };
    const fromAdmin = findAdmin(fromName);
    const otp = String(Math.floor(1000 + Math.random() * 9000));
    const expiry = new Date(Date.now() + 5 * 60 * 1000);
    const expiryStr = Utilities.formatDate(expiry, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    const key = 'TRANSFER_' + fromName;
    const sheet = getOtpSheet();
    clearOtpKey(sheet, key);
    sheet.appendRow([key, otp, expiryStr, 'N', toName]);
    MailApp.sendEmail({
      to: fromAdmin['이메일'],
      subject: '[루멘코칭아카데미] 마스터 권한 이양 인증 코드',
      body: fromName + ' 관리자님,\n\n' + toName + ' 님에게 마스터 관리자 권한을 이양하려고 합니다.\n\n인증 코드: ' + otp + '\n\n이 코드는 5분간 유효합니다.\n본인이 요청하지 않았다면 즉시 이 메일을 무시하고 비밀번호/계정 상태를 확인하세요.',
    });
    return { result:'SENT', message: fromAdmin['이메일'] + ' 로 이양 확인 코드가 발송되었습니다.' };
  }
  // 마스터 권한 이양 2단계: 인증코드 확인 후 최종 이양 실행
  function confirmMasterTransfer(body) {
    const fromName = body.fromName, toName = body.toName, otp = body.otp;
    const key = 'TRANSFER_' + fromName;
    const sheet = getOtpSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== key) continue;
      const storedOtp = String(data[i][1]);
      const expiryStr = data[i][2];
      const used = data[i][3];
      const storedTarget = data[i][4];
      if (used === 'Y') return { result:'USED', message:'이미 사용된 코드입니다. 다시 요청하세요.' };
      if (new Date() > new Date(expiryStr)) return { result:'EXPIRED', message:'인증 코드가 만료되었습니다. 다시 요청하세요.' };
      if (storedTarget !== toName) return { result:'INVALID', message:'요청한 이양 대상 정보가 일치하지 않습니다. 다시 요청하세요.' };
      if (storedOtp !== String(otp).trim()) return { result:'WRONG', message:'인증 코드가 올바르지 않습니다.' };
      sheet.getRange(i+1, 4).setValue('Y');
      // 마스터 권한 이양 실행
      const adminSheet = getAdminSheet();
      const adata = adminSheet.getDataRange().getValues();
      for (let r = 1; r < adata.length; r++) {
        if (adata[r][1] === fromName) adminSheet.getRange(r+1,4).setValue('N');
        if (adata[r][1] === toName)   adminSheet.getRange(r+1,4).setValue('Y');
      }
      return { result:'OK', message: toName + ' 님에게 마스터 권한이 이양되었습니다.' };
    }
    return { result:'INVALID', message:'이양 요청 정보를 찾을 수 없습니다. 다시 요청하세요.' };
  }
  // ── 관리자 로그인 (OTP) ─────────────────────────────────────
  function adminRequestOtp(name) {
    const admin = findAdmin(name);
    if (!admin) return { result: 'NOT_FOUND', message: '등록되지 않은 관리자 이름입니다.' };
    const otp = String(Math.floor(1000 + Math.random() * 9000));
    const expiry = new Date(Date.now() + 5 * 60 * 1000); // 5분
    const expiryStr = Utilities.formatDate(expiry, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    const sheet = getOtpSheet();
    clearOtpKey(sheet, name);
    sheet.appendRow([name, otp, expiryStr, 'N', '']);
    MailApp.sendEmail({
      to: admin['이메일'],
      subject: '[루멘코칭아카데미] 관리자 로그인 인증 코드',
      body: name + ' 관리자님,\n\n인증 코드: ' + otp + '\n\n이 코드는 5분간 유효합니다.\n본인이 요청하지 않은 경우 무시하세요.',
    });
    return { result: 'SENT', message: admin['이메일'] + ' 으로 인증 코드가 발송되었습니다.' };
  }
  function adminVerifyOtp(name, otp) {
    const admin = findAdmin(name);
    if (!admin) return { result: 'INVALID', message: '등록되지 않은 관리자입니다.' };
    const sheet = getOtpSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== name) continue;
      const storedOtp  = String(data[i][1]);
      const expiryStr  = data[i][2];
      const used       = data[i][3];
      if (used === 'Y') return { result: 'USED', message: '이미 사용된 코드입니다.' };
      if (new Date() > new Date(expiryStr)) return { result: 'EXPIRED', message: '인증 코드가 만료되었습니다. 다시 요청하세요.' };
      if (storedOtp !== String(otp).trim()) return { result: 'WRONG', message: '인증 코드가 올바르지 않습니다.' };
      sheet.getRange(i+1, 4).setValue('Y');
      return { result: 'OK', name, email: admin['이메일'], isMaster: admin['마스터여부'] === 'Y', isRepCoach: admin['대표코치여부'] === 'Y',
               token: issueToken({ role: 'admin', name }) };
    }
    return { result: 'INVALID', message: '인증 정보를 찾을 수 없습니다. 코드를 다시 요청하세요.' };
  }
  // ── 기수 ──────────────────────────────────────────────────
  function getCohorts() {
    return sheetToObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.COHORTS));
  }
  function addCohort(body) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.COHORTS);
    const id = genId('COH');
    sheet.appendRow([id, body.name, normDate(body.startDate), normDate(body.endDate), body.desc||'', nowStr()]);
    return { cohortId: id };
  }
  function deleteCohort(cohortId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.COHORTS);
    const data = sheet.getDataRange().getValues();
    for (let i = data.length-1; i >= 1; i--) {
      if (data[i][0] === cohortId) { sheet.deleteRow(i+1); break; }
    }
    return { deleted: cohortId };
  }
  // ── 수강생 ────────────────────────────────────────────────
  // QR코드: QR 체크인(checkInByQR)과 학습자 포털의 '내 QR'에서 사용한다.
  function getStudents(cohortId) {
    const all = sheetToObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS));
    return cohortId ? all.filter(s => s['기수ID'] === cohortId) : all;
  }
  function addStudent(body) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS);
    const id = genId('STU');
    const qr = genShortQrCode();
    sheet.appendRow([id, body.cohortId, body.name, body.phone, qr, nowStr(), '활성']);
    sheet.getRange(sheet.getLastRow(), 5).setNumberFormat('@').setValue(qr); // QR코드는 항상 텍스트로 저장 강제
    return { studentId: id };
  }
  function addStudentsBulk(students, cohortId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS);
    return students.map(s => {
      const id = genId('STU');
      const qr = genShortQrCode();
      sheet.appendRow([id, cohortId, s.name, s.phone, qr, nowStr(), '활성']);
      sheet.getRange(sheet.getLastRow(), 5).setNumberFormat('@').setValue(qr); // QR코드는 항상 텍스트로 저장 강제
      return { studentId: id, name: s.name };
    });
  }
  function deleteStudent(studentId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS);
    const data = sheet.getDataRange().getValues();
    for (let i = data.length-1; i >= 1; i--) {
      if (data[i][0] === studentId) { sheet.deleteRow(i+1); break; }
    }
    // [버그 수정] 남은 포털 계정으로 로그인되지 않도록 함께 정리
    const portal = initPortalSheet(), pdata = portal.getDataRange().getValues();
    for (let i = pdata.length-1; i >= 1; i--) if (pdata[i][1] === studentId) portal.deleteRow(i+1);
    return { deleted: studentId };
  }
  // 수강생 1명의 QR코드를 새로 발급 (기존 QR은 즉시 무효화됨)
  function regenerateQrCode(studentId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idxQr = headers.indexOf('QR코드');
    const idxName = headers.indexOf('이름');
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== studentId) continue;
      const newQr = genShortQrCode();
      sheet.getRange(i+1, idxQr+1).setNumberFormat('@').setValue(newQr);
      return { result:'OK', studentId, name: data[i][idxName], qrCode: newQr };
    }
    return { result:'NOT_FOUND', message:'수강생을 찾을 수 없습니다.' };
  }
  // 짧고 단순한 QR 식별 문자열 생성 (하드웨어 스캐너 호환성을 위해 길이를 최소화)
  function genShortQrCode() {
    const ts = Date.now().toString(36).toUpperCase();
    let rand = '';
    while (rand.length < 4) {
      rand += Math.random().toString(36).replace('0.', '');
    }
    return 'Q' + ts + rand.substr(0, 4).toUpperCase();
  }
  // 기수 내 활성 수강생 전원의 QR코드를 새로 발급 (기존 QR은 즉시 무효화됨)
  function regenerateQrCodesBulk(cohortId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idxCohort = headers.indexOf('기수ID');
    const idxQr     = headers.indexOf('QR코드');
    const idxId     = headers.indexOf('수강생ID');
    const idxName   = headers.indexOf('이름');
    const idxStatus = headers.indexOf('상태');
    const results = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][idxCohort] !== cohortId) continue;
      if (data[i][idxStatus] !== '활성') continue;
      const studentId = data[i][idxId];
      const newQr = genShortQrCode();
      sheet.getRange(i+1, idxQr+1).setNumberFormat('@').setValue(newQr);
      results.push({ studentId, name: data[i][idxName], qrCode: newQr });
    }
    return { result: 'OK', count: results.length, students: results };
  }
  // ── 모듈별 수료 처리 ──────────────────────────────────────────
  // [기준] 관리자가 [교육 일정]에서 모듈별 시작일·종료일을 지정하고, "종료일이 도래(당일 포함)"하면 수료 처리 대상이 된다.
  // 종료일이 지정되지 않은 모듈은 항상 '종료 전' 상태로, 아직 판정 대상이 아니다.
  const MODULE_DEFS = [
    { code: 'BSC', label: '코칭 기본기'      },
    { code: 'CMP', label: '코칭 핵심역량'    },
    { code: 'GRP', label: '그룹·팀 코칭'     },
    { code: 'PRC', label: '실전 코칭 실습'   },
  ];
  // 기수의 모듈설정(시작일/종료일)을 { 모듈코드: {시작일, 종료일} } 형태로 반환
  function getModuleConfigMap(cohortId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.MODULE_CONFIG);
    const map = {};
    if (!sheet || sheet.getLastRow() < 2) return map;
    const data = sheet.getDataRange().getValues(), h = data[0];
    const iCohort = h.indexOf('기수ID'), iCode = h.indexOf('모듈코드'), iStart = h.indexOf('시작일'), iEnd = h.indexOf('종료일');
    for (let i=1;i<data.length;i++) {
      if (String(data[i][iCohort]) !== String(cohortId)) continue;
      map[data[i][iCode]] = {
        시작일: data[i][iStart] ? normDate(data[i][iStart]) : '',
        종료일: data[i][iEnd]   ? normDate(data[i][iEnd])   : '',
      };
    }
    return map;
  }
  // 기수의 모듈별 기준(시작일=startDate, 종료일=thresholdDate)을 계산. 종료일이 판정 기준일이다.
  function getModuleThresholds(cohortId) {
    const cfg = getModuleConfigMap(cohortId);
    return MODULE_DEFS.map(def => {
      const c = cfg[def.code] || {};
      return { code: def.code, label: def.label, startDate: c['시작일'] || null, thresholdDate: c['종료일'] || null };
    });
  }
  // 관리자용: 모듈 설정값을 프론트에 그대로 내려줌(미설정 모듈도 빈값으로 포함)
  function getModuleConfig(cohortId) {
    const cfg = getModuleConfigMap(cohortId);
    return MODULE_DEFS.map(def => ({
      code: def.code, label: def.label,
      시작일: (cfg[def.code] && cfg[def.code]['시작일']) || '',
      종료일: (cfg[def.code] && cfg[def.code]['종료일']) || '',
    }));
  }
  // 관리자용: 모듈 설정 저장(기수 단위로 기존 행 제거 후 재기록)
  function saveModuleConfig(cohortId, configs) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.MODULE_CONFIG);
    if (!sheet) return { result:'ERROR', message:'모듈설정 시트가 없습니다. initSheets를 먼저 실행하세요.' };
    const data = sheet.getDataRange().getValues(), h = data[0];
    const iCohort = h.indexOf('기수ID');
    for (let i = data.length - 1; i >= 1; i--)                       // 해당 기수의 기존 행 삭제
      if (String(data[i][iCohort]) === String(cohortId)) sheet.deleteRow(i+1);
    const codeLabel = {}; MODULE_DEFS.forEach(d => codeLabel[d.code] = d.label);
    (configs || []).forEach(c => {
      if (!codeLabel[c.code]) return;
      sheet.appendRow([ cohortId, c.code, codeLabel[c.code],
        c['시작일'] ? normDate(c['시작일']) : '',
        c['종료일'] ? normDate(c['종료일']) : '' ]);
    });
    return { result:'OK', saved: (configs||[]).length };
  }
  // 기수 단위 모듈별 수료 현황 조회 (관리자 대시보드용)
  function getModuleStatus(cohortId) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const thresholds = getModuleThresholds(cohortId);
    const today = todayKST();
    const students = sheetToObjects(ss.getSheetByName(SHEET_NAMES.STUDENTS))
      .filter(s => s['기수ID'] === cohortId && s['상태'] === '활성');
    const modules = thresholds.map(t => {
      if (!t.thresholdDate) return { code: t.code, label: t.label, startDate: t.startDate, thresholdDate: null, state: 'before' };
      const reached = today >= t.thresholdDate;   // 종료일 도래(당일 포함)
      if (!reached) return { code: t.code, label: t.label, startDate: t.startDate, thresholdDate: t.thresholdDate, state: 'before' };
      const fieldKey = '수료_' + t.code;
      const values = students.map(s => s[fieldKey]);
      const processed = values.some(v => v === 'Y' || v === 'N');
      if (!processed) return { code: t.code, label: t.label, startDate: t.startDate, thresholdDate: t.thresholdDate, state: 'confirm' };
      const notCompleted = values.filter(v => v === 'N').length;
      return { code: t.code, label: t.label, startDate: t.startDate, thresholdDate: t.thresholdDate, state: 'done', notCompletedCount: notCompleted };
    });
    return { modules, totalActive: students.length };
  }
  // 학생 1명 기준 모듈별 상태 계산 (학습자 포털용)
  function getModuleStatusForStudent(student, cohortId) {
    const thresholds = getModuleThresholds(cohortId);
    const today = todayKST();
    return thresholds.map(t => {
      if (!t.thresholdDate) return { code: t.code, label: t.label, status: '종료 전' };
      const reached = today >= t.thresholdDate;   // 종료일 도래(당일 포함)
      if (!reached) return { code: t.code, label: t.label, status: '종료 전' };
      const v = student['수료_' + t.code];
      if (v === 'Y') return { code: t.code, label: t.label, status: '수료' };
      if (v === 'N') return { code: t.code, label: t.label, status: '미수료' };
      return { code: t.code, label: t.label, status: '미처리' };
    });
  }
  // 수료 현황 일괄 업데이트: updates = [{ studentId, module, completed:boolean }, ...]
  function updateModuleCompletion(cohortId, updates) {
    if (!updates || !updates.length) return { result:'OK', updated: 0 };
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idxId = headers.indexOf('수강생ID');
    const rowMap = {};
    for (let i = 1; i < data.length; i++) rowMap[data[i][idxId]] = i + 1;
    let updated = 0;
    updates.forEach(u => {
      const row = rowMap[u.studentId];
      if (!row) return;
      const colName = '수료_' + u.module;
      const colIdx = headers.indexOf(colName);
      if (colIdx === -1) return;
      sheet.getRange(row, colIdx+1).setValue(u.completed ? 'Y' : 'N');
      updated++;
    });
    return { result:'OK', updated };
  }
  // ── 교육일정 ──────────────────────────────────────────────
  function getSchedules(cohortId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SCHEDULES);
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];
    const headers = data[0];
    const idxDate = headers.indexOf('교육일');
    const idxSt   = headers.indexOf('시작시간');
    const idxEt   = headers.indexOf('종료시간');
    const all = data.slice(1).map(row => {
      const safeRow = row.map((val, i) => {
        if (!(val instanceof Date)) return val;
        if (i === idxDate) return normDate(val);
        if (i === idxSt || i === idxEt) return normTime(val);
        return Utilities.formatDate(val, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
      });
      const obj = {};
      headers.forEach((h,i) => { obj[h] = safeRow[i]; });
      return obj;
    });
    return cohortId ? all.filter(s => s['기수ID'] === cohortId) : all;
  }
  function addSchedule(body) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SCHEDULES);
    const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    const id = genId('SCH');
    const dateStr = normDate(body.date);
    const stStr   = normTime(body.startTime);
    const etStr   = normTime(body.endTime);
    const rowObj = {
      '일정ID': id, '기수ID': body.cohortId, '교육일': dateStr, '교육명': body.title,
      '시작시간': stStr, '종료시간': etStr, '장소': body.place||'', '비고': body.note||'',
      '강사명': body.instructors||'', '교재종류': body.materials||'',
      '준비물': body.prep||'', '메모': body.memo||'',
    };
    const row = headers.map(h => rowObj[h] !== undefined ? rowObj[h] : '');
    const lastRow = sheet.getLastRow() + 1;
    sheet.getRange(lastRow,1,1,headers.length).setValues([row]);
    sheet.getRange(lastRow, headers.indexOf('교육일')+1).setNumberFormat('@');
    sheet.getRange(lastRow, headers.indexOf('시작시간')+1).setNumberFormat('@');
    sheet.getRange(lastRow, headers.indexOf('종료시간')+1).setNumberFormat('@');
    return { scheduleId: id };
  }
  function addSchedulesBulk(schedules, cohortId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SCHEDULES);
    const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    const results = [];
    schedules.forEach(s => {
      const id = genId('SCH');
      const dateStr = normDate(s.date);
      const stStr   = normTime(s.startTime);
      const etStr   = normTime(s.endTime);
      const rowObj = {
        '일정ID': id, '기수ID': cohortId, '교육일': dateStr, '교육명': s.title,
        '시작시간': stStr, '종료시간': etStr, '장소': s.place||'', '비고': s.note||'',
        '강사명': s.instructors||'', '교재종류': s.materials||'',
        '준비물': s.prep||'', '메모': s.memo||'',
      };
      const row = headers.map(h => rowObj[h] !== undefined ? rowObj[h] : '');
      const lastRow = sheet.getLastRow() + 1;
      sheet.getRange(lastRow,1,1,headers.length).setValues([row]);
      sheet.getRange(lastRow, headers.indexOf('교육일')+1).setNumberFormat('@');
      sheet.getRange(lastRow, headers.indexOf('시작시간')+1).setNumberFormat('@');
      sheet.getRange(lastRow, headers.indexOf('종료시간')+1).setNumberFormat('@');
      results.push({ scheduleId: id, title: s.title, date: dateStr });
    });
    return results;
  }
  function deleteSchedule(scheduleId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SCHEDULES);
    const data = sheet.getDataRange().getValues();
    for (let i = data.length-1; i >= 1; i--) {
      if (data[i][0] === scheduleId) { sheet.deleteRow(i+1); break; }
    }
    return { deleted: scheduleId };
  }
  function updateSchedule(body) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SCHEDULES);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== body.scheduleId) continue;
      const row = i + 1;
      if (body.title) sheet.getRange(row, headers.indexOf('교육명')+1).setValue(body.title);
      if (body.date) {
        const cell = sheet.getRange(row, headers.indexOf('교육일')+1);
        cell.setNumberFormat('@').setValue(normDate(body.date));
      }
      if (body.startTime) {
        const cell = sheet.getRange(row, headers.indexOf('시작시간')+1);
        cell.setNumberFormat('@').setValue(normTime(body.startTime));
      }
      if (body.endTime) {
        const cell = sheet.getRange(row, headers.indexOf('종료시간')+1);
        cell.setNumberFormat('@').setValue(normTime(body.endTime));
      }
      sheet.getRange(row, headers.indexOf('장소')+1).setValue(body.place||'');
      sheet.getRange(row, headers.indexOf('비고')+1).setValue(body.note||'');
      if (headers.indexOf('강사명') > -1)   sheet.getRange(row, headers.indexOf('강사명')+1).setValue(body.instructors||'');
      if (headers.indexOf('교재종류') > -1) sheet.getRange(row, headers.indexOf('교재종류')+1).setValue(body.materials||'');
      if (headers.indexOf('준비물') > -1)   sheet.getRange(row, headers.indexOf('준비물')+1).setValue(body.prep||'');
      if (headers.indexOf('메모') > -1)     sheet.getRange(row, headers.indexOf('메모')+1).setValue(body.memo||'');
      return { updated: body.scheduleId };
    }
    return { error: '해당 일정을 찾을 수 없습니다.' };
  }
  // ── 보강 방법 관리 ────────────────────────────────────────────
  // 일정별 보강방법(콤마 구분: ONLINE,OPEN,NEXT)과, NEXT 선택 시 연계된 차기 기수 일정ID를 일괄 저장
  // updates: [{ scheduleId, methods:['ONLINE','NEXT'], linkedScheduleId }]
  function updateScheduleMakeupInfo(updates) {
    if (!updates || !updates.length) return { result:'OK', updated: 0 };
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SCHEDULES);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idxId = headers.indexOf('일정ID');
    const idxMethod = headers.indexOf('보강방법');
    const idxLinked = headers.indexOf('보강연계일정ID');
    const idxEtc = headers.indexOf('보강기타내용');
    const rowMap = {};
    for (let i = 1; i < data.length; i++) rowMap[data[i][idxId]] = i + 1;
    let updated = 0;
    updates.forEach(u => {
      const row = rowMap[u.scheduleId];
      if (!row) return;
      const methods = u.methods || [];
      sheet.getRange(row, idxMethod+1).setValue(methods.join(','));
      sheet.getRange(row, idxLinked+1).setValue(methods.indexOf('NEXT') > -1 ? (u.linkedScheduleId||'') : '');
      if (idxEtc > -1) sheet.getRange(row, idxEtc+1).setValue(methods.indexOf('ETC') > -1 ? (u.etcText||'') : '');
      updated++;
    });
    return { result:'OK', updated };
  }
  // 기수 무관하게 일정ID로 단건 조회 (보강 연계 일정 상세 정보 조회용)
  function findScheduleById(scheduleId) {
    if (!scheduleId) return null;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAMES.SCHEDULES);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idxId = headers.indexOf('일정ID');
    for (let i = 1; i < data.length; i++) {
      if (data[i][idxId] !== scheduleId) continue;
      const obj = {};
      headers.forEach((h, ci) => { obj[h] = data[i][ci]; });
      obj['교육일']   = normDate(obj['교육일']);
      obj['시작시간'] = normTime(obj['시작시간']);
      obj['종료시간'] = normTime(obj['종료시간']);
      const cohorts = sheetToObjects(ss.getSheetByName(SHEET_NAMES.COHORTS));
      const cohort = cohorts.find(c => c['기수ID'] === obj['기수ID']);
      obj['기수명'] = cohort ? cohort['기수명'] : '';
      return obj;
    }
    return null;
  }
  // ── 보강 수강신청 (차기 기수 특정 세션으로 보강 수강을 희망하는 신청) ──
  function getMakeupEnrollSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAMES.MAKEUP_ENROLL);
    if (!sheet) { initSheets(); sheet = ss.getSheetByName(SHEET_NAMES.MAKEUP_ENROLL); }
    return sheet;
  }
  function requestMakeupEnroll(body) {
    const studentId = body.studentId, cohortId = body.cohortId, scheduleId = body.scheduleId, linkedScheduleId = body.linkedScheduleId || '';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getMakeupEnrollSheet();
    const existing = sheetToObjects(sheet).find(r =>
      r['수강생ID'] === studentId && r['원본일정ID'] === scheduleId && r['상태'] === '대기');
    if (existing) return { result:'DUP', message:'이미 보강 수강신청이 접수되어 처리 대기중입니다.' };
    const students = sheetToObjects(ss.getSheetByName(SHEET_NAMES.STUDENTS));
    const student = students.find(s => s['수강생ID'] === studentId);
    if (!student) return { result:'ERROR', message:'요청 정보를 확인할 수 없습니다.' };
    const id = genId('MEN');
    sheet.appendRow([id, studentId, cohortId, scheduleId, linkedScheduleId, student['이름'], nowStr(), '대기', '', '']);
    notifyAdminsOfMakeupEnroll(student['이름'], scheduleId, linkedScheduleId);
    return { result:'OK', requestId: id, message:'보강 수강신청이 접수되었습니다.' };
  }
  function notifyAdminsOfMakeupEnroll(studentName, scheduleId, linkedScheduleId) {
    try {
      const admins = getAdminList();
      const emails = admins.map(a => a['이메일']).filter(Boolean);
      if (!emails.length) return;
      const orig = findScheduleById(scheduleId);
      const linked = linkedScheduleId ? findScheduleById(linkedScheduleId) : null;
      MailApp.sendEmail({
        to: emails.join(','),
        subject: '[루멘코칭아카데미] 보강 수강신청 접수: ' + studentName,
        body: studentName + ' 학습자가 보강 수강신청을 접수했습니다.\n\n'
          + '결석 일정: ' + (orig ? (orig['교육일'] + ' ' + orig['교육명']) : scheduleId) + '\n'
          + (linked ? ('희망 보강 일정: ' + linked['기수명'] + ' / ' + linked['교육일'] + ' ' + linked['교육명']) : '희망 보강 일정: (미지정)')
          + '\n\n관리자 대시보드의 [보강인정요청] 메뉴 > 보강수강신청 탭에서 확인해주세요.',
      });
    } catch (ex) {
      // 이메일 발송 실패는 신청 접수 자체를 막지 않음
    }
  }
  function getMakeupEnrollRequests(body) {
    const cohortId = body && body.cohortId;
    const status   = body && body.status;
    let all = sheetToObjects(getMakeupEnrollSheet()).map(normMakeupRow);
    if (cohortId) all = all.filter(r => r['기수ID'] === cohortId);
    if (status)   all = all.filter(r => r['상태'] === status);
    return all.sort((a,b) => b['신청일시'].localeCompare(a['신청일시']));
  }
  function confirmMakeupEnroll(body) {
    const requestId = body.requestId, adminName = body.adminName || '';
    const sheet = getMakeupEnrollSheet();
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== requestId) continue;
      const row = i+1;
      sheet.getRange(row, headers.indexOf('상태')+1).setValue('확인');
      sheet.getRange(row, headers.indexOf('처리일시')+1).setValue(nowStr());
      sheet.getRange(row, headers.indexOf('처리자')+1).setValue(adminName);
      return { result:'OK', confirmed: requestId };
    }
    return { result:'NOT_FOUND', message:'요청을 찾을 수 없습니다.' };
  }
  // ── 출결 ──────────────────────────────────────────────────
  function getAttendance(body) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.ATTENDANCE);
    const data = sheet.getDataRange().getValues();
    let all = [];
    if (data.length >= 2) {
      const headers = data[0];
      const idxDate = headers.indexOf('교육일');
      all = data.slice(1).map(row => {
        const safeRow = row.map((val, i) => {
          if (i === idxDate && val instanceof Date) return normDate(val); // 혹시 Date 타입으로 저장된 값도 항상 텍스트로 정규화
          return val;
        });
        const obj = {};
        headers.forEach((h,i) => { obj[h] = safeRow[i]; });
        return obj;
      });
    }
    if (body.cohortId)   all = all.filter(a => a['기수ID']   === body.cohortId);
    if (body.scheduleId) all = all.filter(a => a['일정ID']   === body.scheduleId);
    if (body.studentId)  all = all.filter(a => a['수강생ID'] === body.studentId);
    return all;
  }
  function manualAttendance(body) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.ATTENDANCE);
    const all = sheetToObjects(sheet);
    const dup = all.find(a => a['수강생ID'] === body.studentId && a['일정ID'] === body.scheduleId);
    if (dup) return updateAttendance({ ...body, attendanceId: dup['출결ID'] });
    const id = genId('ATT');
    // 출석시간/퇴실시간 컬럼은 기존 시트 스키마 호환을 위해 남겨두되 더 이상 사용하지 않음(항상 공백 기록)
    sheet.appendRow([id, body.studentId, body.cohortId, body.scheduleId,
      body.name, body.date, body.title,
      '', '', body.status||'참석', body.note||'', '수기']);
    sheet.getRange(sheet.getLastRow(), 6).setNumberFormat('@').setValue(normDate(body.date)); // 교육일: 텍스트로 강제
    return { attendanceId: id };
  }
  // 다수 참가자 출결 일괄 처리: 일정 선택 → 대상자 다수 선택 → 상태 일괄 반영
  function bulkManualAttendance(body) {
    const scheduleId = body.scheduleId, cohortId = body.cohortId, status = body.status || '참석', note = body.note || '';
    const studentIds = body.studentIds || [];
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const schedules = getSchedules(cohortId);
    const schedule = schedules.find(s => s['일정ID'] === scheduleId);
    if (!schedule) return { result:'ERROR', message:'교육 일정을 찾을 수 없습니다.', updated:0, created:0, total:0 };
    const students = sheetToObjects(ss.getSheetByName(SHEET_NAMES.STUDENTS));
    const sheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idxStu = headers.indexOf('수강생ID');
    const idxSch = headers.indexOf('일정ID');
    const idxStat = headers.indexOf('상태');
    const idxNote = headers.indexOf('비고');
    const idxMethod = headers.indexOf('등록방법');
    let updated = 0, created = 0;
    studentIds.forEach(studentId => {
      const student = students.find(s => s['수강생ID'] === studentId);
      if (!student) return;
      let existRow = -1;
      for (let i = 1; i < data.length; i++) {
        if (data[i][idxStu] === studentId && data[i][idxSch] === scheduleId) { existRow = i+1; break; }
      }
      if (existRow > -1) {
        sheet.getRange(existRow, idxStat+1).setValue(status);
        if (note) sheet.getRange(existRow, idxNote+1).setValue(note);
        sheet.getRange(existRow, idxMethod+1).setValue('수기(일괄)');
        updated++;
      } else {
        sheet.appendRow([genId('ATT'), studentId, cohortId, scheduleId,
          student['이름'], schedule['교육일'], schedule['교육명'], '', '', status, note, '수기(일괄)']);
        sheet.getRange(sheet.getLastRow(), headers.indexOf('교육일')+1).setNumberFormat('@').setValue(schedule['교육일']); // 교육일: 텍스트로 강제(자동 날짜 변환 방지)
        created++;
      }
    });
    return { result:'OK', updated, created, total: studentIds.length };
  }
  function updateAttendance(body) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.ATTENDANCE);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== body.attendanceId) continue;
      const row = i + 1;
      if (body.status   !== undefined) sheet.getRange(row, headers.indexOf('상태')+1).setValue(body.status);
      if (body.note     !== undefined) sheet.getRange(row, headers.indexOf('비고')+1).setValue(body.note);
      return { updated: body.attendanceId };
    }
    return { error: '해당 출결 기록을 찾을 수 없습니다.' };
  }
  function deleteAttendance(attendanceId) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.ATTENDANCE);
    const data = sheet.getDataRange().getValues();
    for (let i = data.length-1; i >= 1; i--) {
      if (data[i][0] === attendanceId) { sheet.deleteRow(i+1); break; }
    }
    return { deleted: attendanceId };
  }
  // ── 통계 ──────────────────────────────────────────────────
  function getStats(cohortId) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const students   = sheetToObjects(ss.getSheetByName(SHEET_NAMES.STUDENTS)).filter(s => s['기수ID'] === cohortId && s['상태'] === '활성');
    const schedules  = getSchedules(cohortId);
    const attendance = sheetToObjects(ss.getSheetByName(SHEET_NAMES.ATTENDANCE)).filter(a => a['기수ID'] === cohortId);
    const today = todayKST();
    const todaySch = schedules.filter(s => s['교육일'] === today);
    const todayAtt = attendance.filter(a => String(a['교육일']).substring(0,10) === today);
    return {
      totalStudents:  students.length,
      totalSchedules: schedules.length,
      todaySchedules: todaySch.length,
      todayPresent:   todayAtt.filter(a => a['상태'] === '참석').length,
      todayAbsent:    todaySch.length > 0 ? students.length - todayAtt.filter(a => a['상태'] === '참석').length : 0,
      attendanceRate: students.length > 0 && todaySch.length > 0
        ? Math.round(todayAtt.filter(a => a['상태'] === '참석').length / students.length * 100) : 0,
    };
  }
  // ── 포털 ──────────────────────────────────────────────────
  function initPortalSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAMES.PORTALS);
    if (!sheet) { initSheets(); sheet = ss.getSheetByName(SHEET_NAMES.PORTALS); }
    return sheet;
  }
  function generatePortalAccess(cohortId) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const portalSheet = initPortalSheet();
    const students = sheetToObjects(ss.getSheetByName(SHEET_NAMES.STUDENTS)).filter(s => s['기수ID'] === cohortId && s['상태'] === '활성');
    if (!students.length) return { created: 0, accounts: [] };
    const existing = sheetToObjects(portalSheet);
    const results = [];
    students.forEach(s => {
      const has = existing.find(a => a['수강생ID'] === s['수강생ID']);
      if (has) { results.push({ studentId: s['수강생ID'], name: s['이름'], accessCode: has['접속코드'], isNew: false }); return; }
      const code = genAccessCode();
      portalSheet.appendRow([genId('ACC'), s['수강생ID'], cohortId, s['이름'], code, nowStr(), '']);
      results.push({ studentId: s['수강생ID'], name: s['이름'], accessCode: code, isNew: true });
    });
    return { created: results.filter(r => r.isNew).length, accounts: results };
  }
  function getPortalAccounts(cohortId) {
    const all = sheetToObjects(initPortalSheet());
    return cohortId ? all.filter(a => a['기수ID'] === cohortId) : all;
  }
  function deletePortalAccount(accountId) {
    const sheet = initPortalSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = data.length-1; i >= 1; i--) {
      if (data[i][0] === accountId) { sheet.deleteRow(i+1); break; }
    }
    return { deleted: accountId };
  }
  // 로그인 판정: 기수ID와 접속코드가 모두 일치해야 성공한다.
  // (코드를 학습자가 직접 바꿀 수 있으므로 기수가 다르면 같은 코드도 통과시키지 않는다)
  function portalLogin(accessCode, cohortId) {
    if (!cohortId)   return { result: 'INVALID', message: '기수를 선택하세요.' };
    if (!accessCode) return { result: 'INVALID', message: '접속코드를 입력하세요.' };
    const sheet = initPortalSheet();
    const accounts = sheetToObjects(sheet);
    const code = String(accessCode).trim().toUpperCase();
    const account = accounts.find(a =>
      String(a['접속코드']).trim().toUpperCase() === code && String(a['기수ID']) === String(cohortId));
    if (!account) return { result: 'NOT_FOUND', message: '기수 또는 접속코드가 올바르지 않습니다.' };
    // [버그 수정] 삭제되었거나 비활성인 수강생의 계정은 로그인할 수 없다
    const studentRow = getStudents(account['기수ID']).find(s => s['수강생ID'] === account['수강생ID']);
    if (!studentRow || studentRow['상태'] !== '활성') return { result: 'NOT_FOUND', message: '사용할 수 없는 계정입니다. 관리자에게 문의하세요.' };
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === account['계정ID']) { sheet.getRange(i+1, 7).setValue(nowStr()); break; }
    }
    const cohorts = sheetToObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.COHORTS));
    const cohort = cohorts.find(c => c['기수ID'] === account['기수ID']);
    const students = sheetToObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS));
    const student = students.find(s => s['수강생ID'] === account['수강생ID']);
    return {
      result: 'OK',
      studentId: account['수강생ID'],
      cohortId:  account['기수ID'],
      name:      account['이름'],
      cohortName: cohort ? cohort['기수명'] : '',
      qrCode: student ? student['QR코드'] : '',
      token: issueToken({ role: 'student', studentId: account['수강생ID'], cohortId: account['기수ID'] }),
    };
  }
  // 자동 발급 코드도 학습자가 설정하는 규칙과 동일하게 영문+숫자를 반드시 섞는다.
  function genAccessCode() {
    const letters = 'ABCDEFGHJKLMNPQRSTUVWXYZ';   // 혼동되는 I, O 제외
    const digits  = '23456789';                    // 혼동되는 0, 1 제외
    const all = letters + digits;
    let code = letters[Math.floor(Math.random()*letters.length)]
             + digits[Math.floor(Math.random()*digits.length)];
    for (let i = 0; i < 6; i++) code += all[Math.floor(Math.random()*all.length)];
    return code.split('').sort(() => Math.random() - 0.5).join('');  // 자리 섞기
  }

  // 학습자 본인이 접속코드를 변경한다.
  // 규칙: 영문+숫자 조합 8자리. 영문만 또는 숫자만으로 이뤄진 코드는 거부한다.
  function changeAccessCode(body) {
    const studentId = body.studentId;
    const current = String(body.currentCode || '').trim().toUpperCase();
    const next    = String(body.newCode    || '').trim().toUpperCase();
    if (!studentId) return { result:'INVALID', message:'로그인 정보가 유효하지 않습니다. 다시 로그인해주세요.' };
    if (!/^[A-Z0-9]{8}$/.test(next))            return { result:'INVALID', message:'새 코드는 영문/숫자 8자리여야 합니다.' };
    if (!/[A-Z]/.test(next) || !/[0-9]/.test(next)) return { result:'INVALID', message:'영문과 숫자를 반드시 함께 사용해야 합니다.' };
    if (next === current)                        return { result:'INVALID', message:'현재 코드와 다른 코드를 입력하세요.' };
    const sheet = initPortalSheet();
    const data = sheet.getDataRange().getValues();
    const h = data[0];
    const iStu = h.indexOf('수강생ID'), iCohort = h.indexOf('기수ID'), iCode = h.indexOf('접속코드');
    let row = -1;
    for (let i = 1; i < data.length; i++) if (data[i][iStu] === studentId) { row = i; break; }
    if (row === -1) return { result:'NOT_FOUND', message:'계정 정보를 찾을 수 없습니다.' };
    if (String(data[row][iCode]).trim().toUpperCase() !== current)
      return { result:'WRONG', message:'현재 코드가 일치하지 않습니다.' };
    // 로그인은 기수+코드 조합으로 판정하므로 같은 기수 안에서만 중복을 막으면 된다.
    const myCohort = String(data[row][iCohort]);
    for (let i = 1; i < data.length; i++) {
      if (i === row) continue;
      if (String(data[i][iCohort]) === myCohort && String(data[i][iCode]).trim().toUpperCase() === next)
        return { result:'DUP', message:'이미 사용 중인 코드입니다. 다른 코드를 입력하세요.' };
    }
    sheet.getRange(row+1, iCode+1).setNumberFormat('@').setValue(next);
    return { result:'OK', accessCode: next, message:'접속코드가 변경되었습니다.' };
  }
  function getMyQr(studentId) {
    const students = sheetToObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.STUDENTS));
    const student = students.find(s => s['수강생ID'] === studentId);
    if (!student) return { result:'NOT_FOUND', message:'수강생 정보를 찾을 수 없습니다.' };
    return { result:'OK', qrCode: student['QR코드'] };
  }
  function getMyAttendance(studentId, cohortId) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const allAtt = sheetToObjects(ss.getSheetByName(SHEET_NAMES.ATTENDANCE)).filter(a => a['수강생ID'] === studentId);
    const allSch = getSchedules(cohortId);
    const allMakeup = sheetToObjects(getMakeupSheet()).filter(m => m['수강생ID'] === studentId);
    const students = sheetToObjects(ss.getSheetByName(SHEET_NAMES.STUDENTS));
    const student = students.find(s => s['수강생ID'] === studentId);
    const today = todayKST();
    const scheduleMap = allSch.map(s => {
      const schDate = s['교육일'];
      const att = allAtt.find(a => a['일정ID'] === s['일정ID']);
      // [버그 수정] 당일 일정은 체크인 기록이 있을 때만 집계에 포함 (체크인 전 '불참'으로 잡히던 문제)
      const isToday = schDate === today;
      const isPast = schDate < today || (isToday && !!att);
      // 동일 일정에 대한 보강 요청 중 가장 최근 것을 표시 (대기/승인/거절)
      const makeupList = allMakeup.filter(m => m['일정ID'] === s['일정ID']);
      const makeup = makeupList.length ? makeupList[makeupList.length-1] : null;
      const makeupMethods = String(s['보강방법']||'').split(',').map(x=>x.trim()).filter(Boolean);
      let makeupLinked = null;
      if (makeupMethods.indexOf('NEXT') > -1 && s['보강연계일정ID']) {
        const linked = findScheduleById(s['보강연계일정ID']);
        if (linked) {
          makeupLinked = {
            scheduleId: s['보강연계일정ID'], date: linked['교육일'], title: linked['교육명'],
            startTime: linked['시작시간'], endTime: linked['종료시간'],
            place: String(linked['장소']||'').trim(), instructors: String(linked['강사명']||'').trim(),
            cohortName: linked['기수명'],
          };
        }
      }
      return {
        scheduleId: s['일정ID'], date: schDate, title: s['교육명'],
        startTime: s['시작시간'], endTime: s['종료시간'], place: String(s['장소']||'').trim(),
        instructors: String(s['강사명']||'').trim(),
        materials: String(s['교재종류']||'').trim(),
        isToday, isPast,
        status: att ? att['상태'] : (isPast ? '불참' : '예정'),
        note: att ? att['비고'] : '',
        makeupStatus: makeup ? makeup['상태'] : null,
        makeupMethods, makeupLinked,
        makeupEtc: String(s['보강기타내용']||'').trim(),
      };
    });
    const attended = scheduleMap.filter(s => s.status === '참석').length;
    const total    = scheduleMap.filter(s => s.isPast).length;
    const moduleStatus = student ? getModuleStatusForStudent(student, student['기수ID']) : [];
    return {
      schedules: scheduleMap,
      summary: { total, attended, absent: total-attended, rate: total > 0 ? Math.round(attended/total*100) : 0, upcoming: scheduleMap.filter(s => !s.isPast && !s.isToday).length, today: scheduleMap.filter(s => s.isToday).length },
      moduleStatus,
    };
  }
  // ── 보강인정 요청 ────────────────────────────────────────────
  // 보강요청 시트가 아직 없으면(=initSheets 재실행 전) 자동 생성해서 반환.
  // 이 가드가 없으면 참가자 포털에서 getMyAttendance 호출 시 시트가 없어 에러가 나고,
  // 그 결과 보강요청 버튼/상태가 전혀 보이지 않는 문제가 발생한다.
  function getMakeupSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAMES.MAKEUP);
    if (!sheet) { initSheets(); sheet = ss.getSheetByName(SHEET_NAMES.MAKEUP); }
    return sheet;
  }
  // 참가자: 불참 처리된 일정에 대해 보강확인요청 제출 → 관리자: 인정/거절
  function requestMakeup(body) {
    const studentId = body.studentId, cohortId = body.cohortId, scheduleId = body.scheduleId;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getMakeupSheet();
    const existing = sheetToObjects(sheet).find(r =>
      r['수강생ID'] === studentId && r['일정ID'] === scheduleId && r['상태'] === '대기');
    if (existing) return { result:'DUP', message:'이미 보강확인 요청이 접수되어 처리 대기중입니다.' };
    const students = sheetToObjects(ss.getSheetByName(SHEET_NAMES.STUDENTS));
    const student = students.find(s => s['수강생ID'] === studentId);
    const schedules = getSchedules(cohortId);
    const schedule = schedules.find(s => s['일정ID'] === scheduleId);
    if (!student || !schedule) return { result:'ERROR', message:'요청 정보를 확인할 수 없습니다.' };
    const id = genId('MU');
    sheet.appendRow([id, studentId, cohortId, scheduleId, student['이름'], schedule['교육일'], schedule['교육명'], nowStr(), '대기', '', '']);
    notifyAdminsOfMakeupRequest(student['이름'], schedule['교육일'], schedule['교육명']);
    return { result:'OK', requestId: id, message:'보강확인 요청이 접수되었습니다.' };
  }
  // 보강확인요청 접수 시 전체 관리자에게 이메일 알림 발송 (실패해도 요청 접수 자체는 성공 처리)
  function notifyAdminsOfMakeupRequest(studentName, schDate, schTitle) {
    try {
      const admins = getAdminList();
      const emails = admins.map(a => a['이메일']).filter(Boolean);
      if (!emails.length) return;
      MailApp.sendEmail({
        to: emails.join(','),
        subject: '[루멘코칭아카데미] 보강확인요청 접수: ' + studentName,
        body: studentName + ' 학습자가 아래 일정에 대해 보강확인요청을 접수했습니다.\n\n'
          + '교육일: ' + schDate + '\n교육명: ' + schTitle + '\n\n'
          + '관리자 대시보드의 [보강인정요청] 메뉴에서 확인 후 승인/거절 처리해 주세요.',
      });
    } catch (ex) {
      // 이메일 발송 실패는 요청 접수 자체를 막지 않음
    }
  }
  function getMakeupRequests(body) {
    const cohortId = body && body.cohortId;
    const status   = body && body.status;
    let all = sheetToObjects(getMakeupSheet()).map(normMakeupRow);
    if (cohortId) all = all.filter(r => r['기수ID'] === cohortId);
    if (status)   all = all.filter(r => r['상태'] === status);
    // 최근 요청이 위로 오도록 정렬 (항상 텍스트이므로 localeCompare 안전)
    return all.sort((a,b) => b['요청일시'].localeCompare(a['요청일시']));
  }
  function approveMakeup(body) {
    const requestId = body.requestId, adminName = body.adminName || '';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getMakeupSheet();
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== requestId) continue;
      if (data[i][headers.indexOf('상태')] !== '대기') return { result:'INVALID', message:'이미 처리된 요청입니다.' };
      const row = i+1;
      const studentId  = data[i][headers.indexOf('수강생ID')];
      const cohortId   = data[i][headers.indexOf('기수ID')];
      const scheduleId = data[i][headers.indexOf('일정ID')];
      const name       = data[i][headers.indexOf('이름')];
      const date       = data[i][headers.indexOf('교육일')];
      const title      = data[i][headers.indexOf('교육명')];
      sheet.getRange(row, headers.indexOf('상태')+1).setValue('승인');
      sheet.getRange(row, headers.indexOf('처리일시')+1).setValue(nowStr());
      sheet.getRange(row, headers.indexOf('처리자')+1).setValue(adminName);
      // 출결 기록을 참석으로 갱신(없으면 신규 생성)
      const attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
      const adata = attSheet.getDataRange().getValues();
      const aheaders = adata[0];
      let existRow = -1;
      for (let r = 1; r < adata.length; r++) {
        if (adata[r][aheaders.indexOf('수강생ID')] === studentId && adata[r][aheaders.indexOf('일정ID')] === scheduleId) { existRow = r+1; break; }
      }
      if (existRow > -1) {
        attSheet.getRange(existRow, aheaders.indexOf('상태')+1).setValue('참석');
        attSheet.getRange(existRow, aheaders.indexOf('등록방법')+1).setValue('보강인정');
        const noteCell = attSheet.getRange(existRow, aheaders.indexOf('비고')+1);
        const prevNote = noteCell.getValue();
        noteCell.setValue((prevNote ? prevNote + ' ' : '') + '(보강인정)');
      } else {
        attSheet.appendRow([genId('ATT'), studentId, cohortId, scheduleId, name, date, title, '', '', '참석', '(보강인정)', '보강인정']);
        attSheet.getRange(attSheet.getLastRow(), aheaders.indexOf('교육일')+1).setNumberFormat('@').setValue(normDate(date)); // 교육일: 텍스트로 강제
      }
      return { result:'OK', approved: requestId };
    }
    return { result:'NOT_FOUND', message:'요청을 찾을 수 없습니다.' };
  }
  function rejectMakeup(body) {
    const requestId = body.requestId, adminName = body.adminName || '';
    const sheet = getMakeupSheet();
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== requestId) continue;
      const row = i+1;
      sheet.getRange(row, headers.indexOf('상태')+1).setValue('거절');
      sheet.getRange(row, headers.indexOf('처리일시')+1).setValue(nowStr());
      sheet.getRange(row, headers.indexOf('처리자')+1).setValue(adminName);
      return { result:'OK', rejected: requestId };
    }
    return { result:'NOT_FOUND', message:'요청을 찾을 수 없습니다.' };
  }
  // ── QR 태깅 체크인 ────────────────────────────────────────────
  // 판정 기준: GAS 서버 시각(Asia/Seoul, todayKST()) 기준으로 선택된 일정의 "교육일"과
  // 오늘 날짜가 같으면 시간과 무관하게 참석으로 인정한다. 태깅이 없으면
  // getMyAttendance/getStats에서 이미 "기록 없음=불참"으로 계산하므로 별도 마감 처리는 불필요하다.
  function checkInByQR(body) {
    const qrCode = String(body.qrCode || '').trim();
    const scheduleId = body.scheduleId;
    if (!qrCode) return { result:'INVALID', message:'QR코드 값이 없습니다.' };
    if (!scheduleId) return { result:'INVALID', message:'오늘의 교육 일정을 먼저 선택하세요.' };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const students = sheetToObjects(ss.getSheetByName(SHEET_NAMES.STUDENTS));
    // QR 값은 대소문자·공백 차이를 무시하고 비교한다.
    // (스캔 입력은 한/영 무관 인식을 위해 항상 대문자로 조립되므로,
    //  시트에 소문자가 섞여 저장된 기존 코드도 정상 인식되어야 한다)
    const normQr = v => String(v == null ? '' : v).replace(/\s+/g, '').toUpperCase();
    const target = normQr(qrCode);
    const student = students.find(s => normQr(s['QR코드']) === target);
    if (!student) return { result:'NOT_FOUND', message:'등록되지 않은 QR코드입니다.' };
    const schedules = getSchedules(student['기수ID']);
    const schedule = schedules.find(s => s['일정ID'] === scheduleId);
    if (!schedule) return { result:'SCHEDULE_MISMATCH', name: student['이름'], message: student['이름'] + ' 학습자는 선택된 일정의 기수 소속이 아닙니다.' };
    if (schedule['교육일'] !== todayKST()) {
      return { result:'NOT_TODAY', name: student['이름'], message:'선택한 일정은 오늘 교육일이 아닙니다.' };
    }
    const attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    const data = attSheet.getDataRange().getValues();
    const headers = data[0];
    const idxStu = headers.indexOf('수강생ID');
    const idxSch = headers.indexOf('일정ID');
    const idxStat = headers.indexOf('상태');
    const idxMethod = headers.indexOf('등록방법');
    for (let i = 1; i < data.length; i++) {
      if (data[i][idxStu] === student['수강생ID'] && data[i][idxSch] === scheduleId) {
        const already = data[i][idxStat] === '참석';
        attSheet.getRange(i+1, idxStat+1).setValue('참석');
        attSheet.getRange(i+1, idxMethod+1).setValue('QR태깅');
        return { result: already ? 'DUP' : 'OK', name: student['이름'], message: already ? '이미 참석 처리된 학습자입니다.' : '참석 처리되었습니다.' };
      }
    }
    attSheet.appendRow([genId('ATT'), student['수강생ID'], student['기수ID'], scheduleId,
      student['이름'], schedule['교육일'], schedule['교육명'], '', '', '참석', '', 'QR태깅']);
    attSheet.getRange(attSheet.getLastRow(), headers.indexOf('교육일')+1).setNumberFormat('@').setValue(schedule['교육일']); // 교육일: 텍스트로 강제
    return { result:'OK', name: student['이름'], message:'참석 결과 처리되었습니다.' };
  }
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


  // ── 데모 부팅: 오늘 날짜(KST) 기준으로 가상 데이터를 매일 새로 만든다 ──
  function boot(force) {
    db = force ? null : load();
    if (!db || db.seedDate !== todayKST() || db.version !== SEED_VERSION) {
      db = { version: SEED_VERSION, seedDate: todayKST(), sheets: {}, sessions: {}, outbox: [] };
      seedDemoData();
      persist();
    }
  }
  boot(false);

  global.GAS = {
    // 클라이언트 → 서버 호출. 실제 웹앱의 네트워크 왕복을 흉내 내기 위해 짧은 지연을 둔다.
    call(action, body) {
      return new Promise((resolve) => {
        setTimeout(() => {
          const payload = Object.assign({}, body || {}, { action });
          const out = router({ parameter: {}, postData: { contents: JSON.stringify(payload) } });
          persist();
          resolve(JSON.parse(out.getContent()));
        }, 120 + Math.random() * 160);
      });
    },
    reset() { store.del(DB_KEY); boot(true); },
    outbox() { return db.outbox.slice(); },
    on(fn) { listeners.push(fn); },
    seedDate() { return db.seedDate; },
  };
})(window);
