/* ============================================================
 *  데모 공용 UI 도우미 (관리자 화면 · 학습자 포털 공용)
 *  - 브라우저 저장소를 쓸 수 없는 환경에서도 화면이 동작하도록 메모리 저장소로 대체
 *  - alert / confirm 대신 화면 안 대화상자 (임베드 환경에서는 기본 대화상자가 막힘)
 *  - 파일 다운로드·인쇄가 막힌 환경에서는 미리보기 창으로 결과를 보여줌
 * ============================================================ */
(function () {
  'use strict';
  ['localStorage', 'sessionStorage'].forEach(function (k) {
    let ok = true;
    try { const s = window[k]; s.setItem('__t', '1'); s.removeItem('__t'); } catch (e) { ok = false; }
    if (ok) return;
    const m = new Map();
    const poly = {
      getItem: key => (m.has(key) ? m.get(key) : null),
      setItem: (key, v) => { m.set(key, String(v)); },
      removeItem: key => { m.delete(key); },
      clear: () => m.clear(),
    };
    try { Object.defineProperty(window, k, { value: poly, configurable: true }); } catch (e) {}
  });

  const css = `
  .dui-overlay{position:fixed;inset:0;z-index:2000;background:rgba(20,20,26,.5);display:flex;align-items:center;justify-content:center;padding:20px;animation:duiFade .15s ease}
  @keyframes duiFade{from{opacity:0}to{opacity:1}}
  .dui-box{background:#fff;color:#1a1916;border-radius:12px;box-shadow:0 18px 60px rgba(0,0,0,.28);width:100%;max-width:420px;max-height:88vh;display:flex;flex-direction:column;overflow:hidden;font-family:inherit}
  .dui-box.wide{max-width:820px}
  .dui-head{padding:18px 22px 6px;font-weight:700;font-size:16px}
  .dui-body{padding:6px 22px 18px;font-size:14px;line-height:1.65;white-space:pre-line;color:#3d3b35;overflow:auto}
  .dui-note{font-size:12px;color:#6b675d;background:#f3f1ea;border-radius:8px;padding:9px 12px;margin:0 22px 14px;white-space:normal}
  .dui-foot{display:flex;gap:8px;justify-content:flex-end;padding:12px 22px 18px;border-top:1px solid #ece9e1}
  .dui-btn{font:inherit;font-size:14px;font-weight:600;padding:9px 18px;border-radius:8px;border:1px solid #d8d4c9;background:#fff;color:#1a1916;cursor:pointer}
  .dui-btn:hover{background:#f3f1ea}
  .dui-btn:focus-visible{outline:2px solid var(--dui-accent,#2c5f8a);outline-offset:2px}
  .dui-btn.primary{background:var(--dui-accent,#2c5f8a);border-color:var(--dui-accent,#2c5f8a);color:#fff}
  .dui-btn.primary:hover{filter:brightness(.92)}
  .dui-table-wrap{overflow:auto;border:1px solid #ece9e1;border-radius:8px;max-height:52vh}
  .dui-table{border-collapse:collapse;font-size:12.5px;white-space:nowrap;width:100%}
  .dui-table th{background:#f3f1ea;font-weight:700;text-align:left;padding:7px 10px;position:sticky;top:0}
  .dui-table td{padding:6px 10px;border-top:1px solid #f0ede6}
  .dui-tabs{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:10px}
  .dui-tab{font:inherit;font-size:12px;padding:4px 10px;border-radius:999px;border:1px solid #d8d4c9;background:#fff;cursor:pointer}
  .dui-tab.on{background:#1a1916;color:#fff;border-color:#1a1916}
  .dui-gallery{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:12px}
  .dui-gallery figure{margin:0;text-align:center;font-size:11px;color:#6b675d}
  .dui-gallery img{width:100%;border:1px solid #ece9e1;border-radius:6px;background:#fff}
  .dui-qrgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:12px}
  .dui-qrcard{border:1px solid #ddd;border-radius:8px;padding:12px;text-align:center;background:#fff}
  .dui-qrcard .n{font-weight:700;font-size:15px;margin-bottom:6px}
  .dui-qrcard .q{display:flex;justify-content:center;padding:14px;background:#fff}
  .dui-qrcard .q canvas,.dui-qrcard .q img{width:132px!important;height:132px!important;image-rendering:pixelated}
  .dui-qrcard .t{font-family:monospace;font-size:11px;color:#666;margin-top:6px;word-break:break-all}
  @media (prefers-reduced-motion: reduce){.dui-overlay{animation:none}}
  `;
  const style = document.createElement('style');
  style.textContent = css;
  document.head.appendChild(style);

  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  // 범용 대화상자. buttons: [{label, value, primary}]
  function dialog(opts) {
    return new Promise(resolve => {
      const ov = document.createElement('div');
      ov.className = 'dui-overlay';
      ov.innerHTML = `<div class="dui-box ${opts.wide ? 'wide' : ''}" role="dialog" aria-modal="true">
        ${opts.title ? `<div class="dui-head">${esc(opts.title)}</div>` : ''}
        <div class="dui-body"></div>
        ${opts.note ? `<div class="dui-note">${esc(opts.note)}</div>` : ''}
        <div class="dui-foot"></div></div>`;
      const body = ov.querySelector('.dui-body');
      if (opts.node) { body.style.whiteSpace = 'normal'; body.appendChild(opts.node); } else body.textContent = opts.message || '';
      const foot = ov.querySelector('.dui-foot');
      const close = v => { ov.remove(); document.removeEventListener('keydown', onKey, true); resolve(v); };
      (opts.buttons || [{ label: '확인', value: true, primary: true }]).forEach(b => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'dui-btn' + (b.primary ? ' primary' : '');
        btn.textContent = b.label;
        btn.onclick = () => close(b.value);
        foot.appendChild(btn);
      });
      const onKey = e => {
        if (e.key === 'Escape') { e.stopPropagation(); close(opts.cancelValue !== undefined ? opts.cancelValue : false); }
      };
      document.addEventListener('keydown', onKey, true);
      ov.addEventListener('click', e => { if (e.target === ov) close(opts.cancelValue !== undefined ? opts.cancelValue : false); });
      document.body.appendChild(ov);
      const primary = foot.querySelector('.primary') || foot.lastChild;
      if (primary) primary.focus();
    });
  }
  window.uiConfirm = function (message) {
    return dialog({ message, buttons: [{ label: '취소', value: false }, { label: '확인', value: true, primary: true }] });
  };
  window.uiAlert = function (message) { return dialog({ message, cancelValue: true }); };
  window.uiDialog = dialog;

  const DL_NOTE = '실제 운영 버전에서는 이 내용이 파일로 저장됩니다. 파일 저장이 제한된 환경에서는 미리보기로 보여드립니다.';

  // 엑셀 저장(SheetJS writeFile) → 시트 미리보기
  function previewWorkbook(wb, filename) {
    const wrap = document.createElement('div');
    const tabs = document.createElement('div');
    tabs.className = 'dui-tabs';
    const tableBox = document.createElement('div');
    tableBox.className = 'dui-table-wrap';
    const show = name => {
      const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '' });
      tableBox.innerHTML = '<table class="dui-table">' + rows.map((r, i) =>
        '<tr>' + r.map(c => i === 0 ? `<th>${esc(c)}</th>` : `<td>${esc(c)}</td>`).join('') + '</tr>').join('') + '</table>';
      tabs.querySelectorAll('.dui-tab').forEach(t => t.classList.toggle('on', t.dataset.n === name));
    };
    if (wb.SheetNames.length > 1) {
      wb.SheetNames.forEach(n => {
        const t = document.createElement('button');
        t.type = 'button'; t.className = 'dui-tab'; t.dataset.n = n; t.textContent = n;
        t.onclick = () => show(n);
        tabs.appendChild(t);
      });
      wrap.appendChild(tabs);
    }
    wrap.appendChild(tableBox);
    show(wb.SheetNames[0]);
    dialog({ title: '📄 ' + filename, node: wrap, note: DL_NOTE, wide: true, cancelValue: true });
  }
  // 일반 웹 호스팅(GitHub Pages 등)에서는 window.DEMO_FILE_PREVIEW = false 로 두어 실제 파일만 저장한다.
  // 임베드 환경(다운로드가 막힌 곳)에서는 기본값(true)으로 미리보기를 함께 보여준다.
  const PREVIEW = window.DEMO_FILE_PREVIEW !== false;
  function hookXlsx() {
    if (!window.XLSX || window.XLSX.__demoHooked) return;
    const original = window.XLSX.writeFile;
    window.XLSX.writeFile = function (wb, filename, opts) {
      let saved = false;
      try { original.call(window.XLSX, wb, filename, opts); saved = true; } catch (e) { /* 다운로드 차단 환경 */ }
      if (PREVIEW || !saved) previewWorkbook(wb, filename);
    };
    window.XLSX.__demoHooked = true;
  }
  hookXlsx();
  document.addEventListener('DOMContentLoaded', hookXlsx);

  // 이미지 저장 → 잠시 모았다가 한 번에 갤러리로 보여준다(일괄 저장 대응)
  let pending = [], timer = null;
  window.demoSaveImage = function (dataUrl, filename) {
    try {
      const a = document.createElement('a');
      a.href = dataUrl; a.download = filename;
      document.body.appendChild(a); a.click(); a.remove();
    } catch (e) {}
    if (!PREVIEW) return;
    pending.push({ dataUrl, filename });
    clearTimeout(timer);
    timer = setTimeout(() => {
      const list = pending; pending = [];
      const g = document.createElement('div');
      g.className = 'dui-gallery';
      g.innerHTML = list.map(f => `<figure><img src="${f.dataUrl}" alt="${esc(f.filename)}"><figcaption>${esc(f.filename)}</figcaption></figure>`).join('');
      dialog({ title: `🖼 이미지 ${list.length}개`, node: g, note: DL_NOTE, wide: list.length > 1, cancelValue: true });
    }, 600);
  };

  // QR 인쇄 → 화면 안 인쇄 미리보기
  window.demoQrSheet = function (list) {
    const g = document.createElement('div');
    g.className = 'dui-qrgrid';
    list.forEach(s => {
      const card = document.createElement('div');
      card.className = 'dui-qrcard';
      card.innerHTML = `<div class="n">${esc(s.name)}</div><div class="q"></div><div class="t">${esc(s.qrCode)}</div>`;
      g.appendChild(card);
      try { new window.QRCode(card.querySelector('.q'), { text: s.qrCode, width: 264, height: 264, correctLevel: window.QRCode.CorrectLevel.M }); } catch (e) {}
    });
    dialog({ title: `🖨 QR 인쇄 미리보기 (${list.length}명)`, node: g, wide: true, cancelValue: true,
      note: '실제 운영 버전에서는 새 창에서 인쇄 대화상자가 열립니다. 임베드된 데모 환경에서는 인쇄 대신 미리보기로 보여드립니다.' });
  };
})();
