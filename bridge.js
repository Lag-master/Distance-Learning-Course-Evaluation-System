/* 展示版:把網頁的 google.script.run 接到瀏覽器裡的 Code.gs,並把每次呼叫回報給導覽頁畫資料流。 */
(function () {
  'use strict';
  // 嵌在導覽頁時,捲動與游標聚焦只在展示版內部進行,不帶動外層整頁(避免畫面上下跳動)
  if (window.parent !== window) {
    const sv = Element.prototype.scrollIntoView;
    const over = el => { const c = getComputedStyle(el); return /(auto|scroll|overlay)/.test(c.overflowY) && el.scrollHeight > el.clientHeight + 1; };
    const delta = (r, top, h, block) => block === 'center' ? (r.top + r.height / 2) - (top + h / 2)
      : block === 'end' ? r.bottom - (top + h)
      : block === 'nearest' ? (r.top < top ? r.top - top : r.bottom > top + h ? Math.min(r.bottom - (top + h), r.top - top) : 0)
      : r.top - top;
    const localScroll = function (opt) {
      const o = typeof opt === 'object' && opt ? opt : { block: opt === false ? 'end' : 'start' };
      const block = o.block || 'start', behavior = o.behavior === 'smooth' ? 'smooth' : 'auto';
      try {
        for (let p = this.parentElement; p && p !== document.body && p !== document.documentElement; p = p.parentElement) {
          if (!over(p)) continue;
          const r = this.getBoundingClientRect(), pr = p.getBoundingClientRect(), d = delta(r, pr.top, p.clientHeight, block);
          if (d) p.scrollTo({ top: p.scrollTop + d, behavior });
        }
        const r = this.getBoundingClientRect(), d = delta(r, 0, window.innerHeight, block);
        if (d) window.scrollTo({ top: window.scrollY + d, behavior });
      } catch (e) { sv.call(this, opt); }
    };
    Element.prototype.scrollIntoView = localScroll;
    const fc = HTMLElement.prototype.focus;
    HTMLElement.prototype.focus = function (o) { fc.call(this, Object.assign({}, o || {}, { preventScroll: true })); };
  }
  GASM.load(window.DEMO_DATA);
  const viewNow = () => {
    const L = document.getElementById('login');
    if (!L || L.style.display !== 'none') return 'login';
    const v = ['q', 'n', 'a', 'u', 'l'].find(k => { const e = document.getElementById('view_' + k); return e && e.style.display !== 'none'; });
    return v || 'q';
  };
  const post = m => { try { if (window.parent !== window) window.parent.postMessage(Object.assign({ type: 'gasflow' }, m), '*'); } catch (e) {} };
  post({ phase: 'boot' });   // 告訴導覽頁這是新的一頁,上一頁沒回應完的呼叫不用再等
  let seq = 0;
  function mk(ok, ng) {
    return new Proxy({}, { get(_, fn) {
      if (fn === 'withSuccessHandler') return h => mk(h, ng);
      if (fn === 'withFailureHandler') return h => mk(ok, h);
      if (fn === 'withUserObject') return () => mk(ok, ng);
      return (...a) => {
        const id = ++seq, view = viewNow(), args = JSON.parse(JSON.stringify(a));
        const a2 = typeof args[2] === 'boolean' ? args[2] : null;
        post({ phase: 'req', id, fn, view, a2 });
        setTimeout(() => {
          if (GAS.__reset) GAS.__reset();   // 跟 Apps Script 一樣:每次呼叫都是全新的執行
          GASM.begin();
          let r, err;
          try { if (typeof GAS[fn] !== 'function') throw new Error('Script function not found: ' + fn); r = GAS[fn](...args); r = r === undefined ? null : JSON.parse(JSON.stringify(r));
            // 展示版:「輪播」表裡的示範網址換成展示版自己的圖片
            if (fn === 'getPublicConfig' && r) r.slides = r.slides.map(x => { const m = x.img.match(/example\.com\/slide([123])\.jpg$/); return m ? Object.assign({}, x, { img: new URL('img/slide' + m[1] + '.svg', location.href).href }) : x; }); }
          catch (e) { err = e instanceof Error ? e : new Error(String(e)); }
          const tr = GASM.end();
          post({ phase: 'res', id, fn, view, a2, reads: tr.reads, writes: tr.writes, cache: tr.cache, ok: !err, err: err ? err.message : '' });
          if (err) { if (ng) ng(err); } else if (ok) ok(r);
        }, 160 + Math.random() * 220);
      };
    } });
  }
  window.google = { script: { run: mk() } };

  // ---------- 上傳:展示版不連外部 Excel 元件,改用內建的「示範評核表」 ----------
  const SAMPLE = [
    ['學年度', '學期', '教學型態', '課程名稱', '課程代碼', '學院名稱', '系所名稱', '授課教師', '評核結果', '審查意見', '校評量', '填答率'],
    [115, 1, '同步', '數位敘事與影像創作', 'D300112041', '傳播學院', '大眾傳播學系', '陳品妤', 'A+', '影音品質佳,互動設計完整', 4.71, 0.82],
    [115, 1, '非同步', '英語簡報技巧', 'D200245113', '語文學院', '英國語文學系', '吳承翰', 'A+', '', 4.52, 0.66],
    [115, 1, '同步', '資料分析入門', 'D500301266', '理工學院', '資訊工程學系', '黃柏宇', 'A', '請補上每週學習目標', 4.18, 0.57],
    [115, 1, '同步', '新聞採訪與寫作', 'D300277109', '傳播學院', '新聞傳播學系', '何宗憲、羅欣怡', 'A+', '', 4.44, 0.71],
    [115, 1, '非同步', '跨文化溝通', 'D200135704', '語文學院', '英國語文學系', '周怡君', '', '', '', ''],
    [115, 1, '同步', '音樂欣賞與實踐', 'GEHU801733', '通識中心', '通識課程-人文藝術', '張家豪', 'A', '', 4.25, 0.61],
    [115, 1, '同步', '機器學習導論', 'D500415830', '理工學院', '資訊工程學系', '王冠?', 'A+', '', 4.62, 0.74],
    [115, 1, '非同步', '生命倫理與當代議題', 'GEHU800512', '通識中心', '通識課程-人文藝術', '許雅雯', 'A+', '', 4.55, 0.69]
  ];
  window.XLSX = {   // 只實作系統用到的幾個功能
    read: buf => { const j = JSON.parse(new TextDecoder().decode(buf)); return { SheetNames: ['評核表'], Sheets: { '評核表': { '!ref': 'A1:L' + j.length, __rows: j } } }; },
    utils: {
      decode_range: () => ({ s: { r: 0, c: 0 }, e: { r: 0, c: 0 } }),
      sheet_to_json: ws => ws.__rows.map(r => r.slice())
    }
  };
  window.__useSample = () => {
    const inp = document.getElementById('files');
    const f = new File([JSON.stringify(SAMPLE)], '115-1 遠距教學評核表(示範).xlsx');
    try { const dt = new DataTransfer(); dt.items.add(f); inp.files = dt.files; } catch (e) { Object.defineProperty(inp, 'files', { configurable: true, value: [f] }); }
    const n = document.getElementById('sampleName'); if (n) n.textContent = '已選擇:' + f.name;
  };
  document.addEventListener('DOMContentLoaded', () => {
    const inp = document.getElementById('files');
    if (inp) {
      inp.insertAdjacentHTML('afterend', '<button type="button" id="sampleBtn" class="ghost" onclick="__useSample()">📄 使用示範評核表</button><span id="sampleName" class="mu" style="font-size:14px"></span>');
      inp.style.display = 'none';
    }
    // 展示版:不提供下載
    const note = id => { const e = document.getElementById(id); if (e) e.textContent = '展示版不提供下載 CSV;正式系統會下載成 Excel 可開啟的檔案。'; };
    window.exportCsv = () => note('ae');
    window.exportAwards = () => note('aerr');
  });
  window.__view = viewNow;
  // 導覽頁送來的操作指令:只接受上層導覽頁,而且只能執行下面列出的固定動作(不執行任意程式碼)
  const $ = id => document.getElementById(id);
  const VIEW = { 設定: 40, 公告: 30, 輪播: 30, 學期日期: 40, 帳號: 30, 學院對照: 30, 系所對照: 30, 資料總表: 16, 課程銜接: 30, 對照排除: 30, 教師變動確認: 30, 課程停開: 30 };
  const CAN = { 設定: [2], 公告: [1, 2, 3, 4, 5, 6, 7, 8, 9], 輪播: [1, 2, 4, 5, 7, 8] };
  const SET_OK = ['網站標題', '副標題', '主色', '登入頁說明', '登入後歡迎訊息', '頁尾文字'];
  const ACT = {
    ready: () => typeof doLogin === 'function' && !!(CFG && CFG.version),
    who: () => (token ? ME : ''),
    hasCur: () => !!cur, hasLK: () => !!LKD, hasAW: () => !!AW,
    has: sel => !!document.querySelector(sel),
    undoOn: () => $('undoT').classList.contains('on'),
    logout: () => doLogout(),
    login: u => { $('u').value = u; $('p').value = 'demo1234'; doLogin(); },
    view: v => { closeEdit(); closeHist(); closeCmp(); showView(v); },
    search: q => { $('q').value = q; search(); },
    click: sel => { const e = document.querySelector(sel); if (e) e.click(); return !!e; },
    sample: () => window.__useSample(),
    check: () => uploadCheck(),
    tickLink: () => { const c = document.querySelector('#ures .lkbox input.lnk'); if (c && !c.checked) c.click(); },
    commit: () => { const f = $('force'); if (f && !f.checked && f.offsetParent) f.click(); uploadCommit(); },
    cmp: () => openCmpS(0), make: () => cmpDo('make'), undo: () => undoRun(),
    awNext: () => setAwv('next'),
    edit: () => editRow(cur.keys.findIndex(Boolean)),
    save: txt => { $('e_審查意見').value = txt; saveEdit(); },
    spot: sel => window.__spot(sel),
    // 試算表視窗:讀取工作表內容、修改允許的格子(只存在這個分頁的記憶體)
    sheet: n => {
      const L = VIEW[n]; if (!L) return null; const sh = GASM.sheets[n]; if (!sh) return { rows: null, total: 0 };
      const d = sh._d.map(r => Array.from(r, v => v == null ? '' : v)), last = sh.getLastRow();
      return { rows: d.slice(0, Math.min(last, L)).map((r, i) => n === '帳號' && i ? [r[0], r[1], '••••••(加密後的密碼)', '••••', r[4]] : r), total: last };
    },
    put: o => {
      const n = o.sheet, r = +o.r, c = +o.c, sh = GASM.sheets[n]; let v = o.v;
      if (!sh || !Number.isInteger(r) || r < 2 || r > 30 || !(CAN[n] || []).includes(c)) return false;
      if (n === '設定' && !SET_OK.includes(String((sh._d[r - 1] || [])[0]))) return false;
      if (typeof v !== 'boolean') v = String(v == null ? '' : v).slice(0, 400);
      sh.getRange(r, c).setValue(v); if (GAS.__reset) GAS.__reset(); GAS.bumpRev_(); return true;
    },
    refresh: () => new Promise(ok => {
      const done = () => ok(true);
      google.script.run.withFailureHandler(done).withSuccessHandler(c => {
        CFG = c; if (!token) { const l = $('u').value, w = $('p').value; showLogin(); $('u').value = l; $('p').value = w; return done(); }
        document.documentElement.style.setProperty('--ac', c.color); $('title').textContent = c.title;
        google.script.run.withFailureHandler(done).withSuccessHandler(i => { $('welcome').textContent = i.welcome || ''; $('welcome').style.display = i.welcome ? '' : 'none'; NLIST = i.notices || []; renderNoticeTab(); updateBadges(); $('foot').textContent = i.footer || ''; done(); }).getSiteInfo(token);
      }).getPublicConfig();
    }),
    // 自動展示:看得到的游標移過去、點擊或打字
    cur: o => cursorDo(o || {}),
    // 畫布版:關掉所有小窗、設定游標旁的角色名稱、隱藏游標
    closeAll: () => { closeEdit(); closeHist(); closeCmp(); ['nDlg', 'infoDlg', 'tDlg'].forEach(i => { const d = $(i), x = d && d.getClientRects().length && d.querySelector('.ix'); if (x) x.click(); }); return true; },
    name: o => { cursorEl(); CUR.style.display = ''; CUR.style.setProperty('--n', o.bg); CUR.dataset.n = o.n; CUR.style.setProperty('--nf', o.fg); return true; },
    rects: L => (L || []).map(o => { const e = [...document.querySelectorAll(o.sel)].find(x => x.getClientRects().length && (!o.text || x.textContent.includes(o.text))); if (!e) return null; const r = e.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; }),
    top: () => { scrollTo(0, 0); return true; },
    // 攤開版:不經過游標,直接把畫面擺到定位
    tap: o => { const e = find(o.sel, o.text); if (e) e.click(); return !!e; },
    fill: o => { const e = find(o.sel); if (!e) return false; e.value = String(o.v); e.dispatchEvent(new Event('input', { bubbles: true })); return true; },
    into: o => { const e = find(o.sel, o.text); if (e) e.scrollIntoView({ block: o.block || 'center', behavior: 'auto' }); return !!e; },
    forget: () => { const m = ME; try { ['', '語文學院', '#admin'].forEach(x => { ME = x; localStorage.removeItem(NKEY()); }); } catch (e) {} ME = m; return true; },
    hide: () => { window.__cursorHide(); return true; }
  };
  let CUR = null, cx = 640, cy = 400;
  const RMQ = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
  const wait = ms => new Promise(r => setTimeout(r, ms));
  function cursorEl() {
    if (CUR) return CUR;
    const st = document.createElement('style');
    st.textContent = '#__cur{position:fixed;left:0;top:0;width:26px;height:26px;z-index:2147483647;pointer-events:none;transition:transform .7s cubic-bezier(.4,.1,.2,1);filter:drop-shadow(0 2px 3px rgba(0,0,0,.35))}#__cur.fast{transition:none}#__cur::after{content:attr(data-n);position:absolute;left:20px;top:22px;padding:2px 10px;border-radius:3px 11px 11px 11px;background:var(--n);color:var(--nf);font:700 13px/1.5 "Noto Sans TC",sans-serif;white-space:nowrap}#__cur:not([data-n])::after{display:none}#__cur path{fill:var(--n,#111)}' +
      '#__rip{position:fixed;width:34px;height:34px;margin:-17px 0 0 -17px;border-radius:50%;border:3px solid #ef3e17;z-index:2147483646;pointer-events:none;animation:__rip .55s ease-out forwards}@keyframes __rip{from{transform:scale(.3);opacity:1}to{transform:scale(1.4);opacity:0}}';
    document.head.appendChild(st);
    CUR = document.createElement('div'); CUR.id = '__cur';
    CUR.innerHTML = '<svg viewBox="0 0 26 26" width="26" height="26"><path d="M3 2 L3 21 L8.5 16 L12.5 24.5 L16 23 L12 14.8 L19.5 14.8 Z" fill="#111" stroke="#fff" stroke-width="1.6" stroke-linejoin="round"/></svg>';
    document.body.appendChild(CUR); CUR.style.transform = `translate(${cx}px,${cy}px)`;
    return CUR;
  }
  function find(sel, text) {
    const L = Array.from(document.querySelectorAll(sel)).filter(e => e.offsetParent !== null || e.getClientRects().length);
    return text ? L.find(e => (e.textContent || '').indexOf(text) >= 0) : L[0];
  }
  async function cursorDo(o) {
    const c = cursorEl(), rate = Math.min(4, Math.max(.1, +o.rate || 1)), pace = ms => wait(ms / rate);   // rate:展示播放速度
    c.style.transitionDuration = RMQ() ? '' : .7 / rate + 's';
    let el = o.sel ? find(o.sel, o.text) : null;
    if (el && o.inner) { const L = Array.from(el.querySelectorAll(o.inner)); el = o.innerText ? L.find(e => (e.textContent || '').indexOf(o.innerText) >= 0) : L[0]; }
    if (o.sel && !el) return false;
    if (el) { el.scrollIntoView({ block: o.block || 'center', behavior: 'auto' }); await pace(120); const r = el.getBoundingClientRect(); cx = r.left + Math.min(r.width / 2, 60); cy = r.top + r.height / 2; }
    else if (o.x != null) { cx = o.x; cy = o.y; }
    c.classList.toggle('fast', RMQ()); c.style.transform = `translate(${cx}px,${cy}px)`;
    await pace(RMQ() ? 60 : 760);
    if (o.click && el) {
      const rp = document.createElement('div'); rp.id = '__rip'; rp.style.left = cx + 'px'; rp.style.top = cy + 'px'; document.body.appendChild(rp); setTimeout(() => rp.remove(), 600);
      await pace(120); el.click();
    }
    if (o.focus && el) el.focus();
    if (o.check != null && el && el.checked !== o.check) el.click();
    if (o.type != null && el) {
      el.focus && el.focus(); el.value = '';
      for (const ch of String(o.type)) { el.value += ch; el.dispatchEvent(new Event('input', { bubbles: true })); await pace(RMQ() ? 0 : 70); }
    }
    return true;
  }
  window.__cursorHide = () => { if (CUR) CUR.style.display = 'none'; };
  window.addEventListener('message', async e => {
    const m = e.data;
    if (!m || m.type !== 'tour-act' || e.source !== window.parent || !Object.prototype.hasOwnProperty.call(ACT, m.act)) return;
    let r = null, err = '';
    try { r = ACT[m.act](m.arg); if (r && typeof r.then === 'function') r = await r; r = r === undefined || r instanceof Promise ? null : JSON.parse(JSON.stringify(r)); } catch (x) { err = String(x && x.message || x); }
    window.parent.postMessage({ type: 'tour-ret', id: m.id, r, err }, '*');
  });
  window.__spot = sel => {
    if (!document.getElementById('tourCss')) { const s = document.createElement('style'); s.id = 'tourCss'; s.textContent = '.tourspot{outline:3px solid #ef3e17!important;outline-offset:3px;border-radius:10px}'; document.head.appendChild(s); }
    document.querySelectorAll('.tourspot').forEach(x => x.classList.remove('tourspot'));
    const el = sel ? document.querySelector(sel) : null;
    if (el) { el.classList.add('tourspot'); el.scrollIntoView({ block: 'center', behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth' }); }
    return !!el;
  };
})();
