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
  /*__CODE_GS__*/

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
