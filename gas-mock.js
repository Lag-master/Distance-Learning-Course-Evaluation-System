/* 展示版:在瀏覽器裡模擬 Google Apps Script 環境,讓正式系統的 Code.gs 直接執行在虛構資料上。
   試算表、暫存、設定值都只存在這個分頁的記憶體裡,重新整理就還原。 */
(function () {
  'use strict';
  // ---------- 雜湊(Utilities.computeDigest 用):MD5 與 SHA-256,回傳與 Apps Script 相同的有號位元組 ----------
  const utf8 = s => Array.from(new TextEncoder().encode(String(s)));
  const signed = a => a.map(b => (b > 127 ? b - 256 : b));
  function md5(bytes) {
    const K = [], S = [7, 12, 17, 22, 5, 9, 14, 20, 4, 11, 16, 23, 6, 10, 15, 21];
    for (let i = 0; i < 64; i++) K[i] = Math.floor(Math.abs(Math.sin(i + 1)) * 4294967296) >>> 0;
    const n = bytes.length, m = bytes.slice();
    m.push(0x80); while (m.length % 64 !== 56) m.push(0);
    const bl = n * 8; for (let i = 0; i < 8; i++) m.push(i < 4 ? (bl >>> (8 * i)) & 255 : Math.floor(bl / 4294967296) >>> (8 * (i - 4)) & 255);
    let a0 = 0x67452301, b0 = 0xefcdab89, c0 = 0x98badcfe, d0 = 0x10325476;
    for (let o = 0; o < m.length; o += 64) {
      const M = []; for (let i = 0; i < 16; i++) M[i] = m[o + i * 4] | (m[o + i * 4 + 1] << 8) | (m[o + i * 4 + 2] << 16) | (m[o + i * 4 + 3] << 24);
      let A = a0, B = b0, C = c0, D = d0;
      for (let i = 0; i < 64; i++) {
        let F, g;
        if (i < 16) { F = (B & C) | (~B & D); g = i; } else if (i < 32) { F = (D & B) | (~D & C); g = (5 * i + 1) % 16; }
        else if (i < 48) { F = B ^ C ^ D; g = (3 * i + 5) % 16; } else { F = C ^ (B | ~D); g = (7 * i) % 16; }
        const s = S[(i >> 4) * 4 + (i % 4)], x = (A + F + K[i] + M[g]) | 0;
        A = D; D = C; C = B; B = (B + ((x << s) | (x >>> (32 - s)))) | 0;
      }
      a0 = (a0 + A) | 0; b0 = (b0 + B) | 0; c0 = (c0 + C) | 0; d0 = (d0 + D) | 0;
    }
    const out = []; [a0, b0, c0, d0].forEach(v => { for (let i = 0; i < 4; i++) out.push((v >>> (8 * i)) & 255); });
    return out;
  }
  function sha256(bytes) {
    const K = [0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
      0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da, 0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
      0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
      0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
    const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    const n = bytes.length, m = bytes.slice();
    m.push(0x80); while (m.length % 64 !== 56) m.push(0);
    const bl = n * 8; const hi = Math.floor(bl / 4294967296), lo = bl >>> 0;
    m.push((hi >>> 24) & 255, (hi >>> 16) & 255, (hi >>> 8) & 255, hi & 255, (lo >>> 24) & 255, (lo >>> 16) & 255, (lo >>> 8) & 255, lo & 255);
    const R = (x, k) => (x >>> k) | (x << (32 - k));
    for (let o = 0; o < m.length; o += 64) {
      const W = [];
      for (let i = 0; i < 64; i++) {
        if (i < 16) W[i] = (m[o + i * 4] << 24) | (m[o + i * 4 + 1] << 16) | (m[o + i * 4 + 2] << 8) | m[o + i * 4 + 3];
        else { const s0 = R(W[i - 15], 7) ^ R(W[i - 15], 18) ^ (W[i - 15] >>> 3), s1 = R(W[i - 2], 17) ^ R(W[i - 2], 19) ^ (W[i - 2] >>> 10); W[i] = (W[i - 16] + s0 + W[i - 7] + s1) | 0; }
      }
      let [a, b, c, d, e, f, g, h] = H;
      for (let i = 0; i < 64; i++) {
        const t1 = (h + (R(e, 6) ^ R(e, 11) ^ R(e, 25)) + ((e & f) ^ (~e & g)) + K[i] + W[i]) | 0;
        const t2 = ((R(a, 2) ^ R(a, 13) ^ R(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      [a, b, c, d, e, f, g, h].forEach((v, i) => { H[i] = (H[i] + v) | 0; });
    }
    const out = []; H.forEach(v => out.push((v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255));
    return out;
  }

  // ---------- 每次伺服器呼叫讀寫了哪些工作表(給資料流動畫用) ----------
  let TR = null;
  const mark = (kind, name) => { if (TR) TR[kind].add(name); };

  // ---------- 試算表 ----------
  const sheets = {};
  function mkSheet(name, data) {
    const d = (data || []).map(r => r.slice());
    const lastRow = () => { let n = d.length; while (n > 0 && (d[n - 1] || []).every(v => v === '' || v == null)) n--; return n; };
    const lastCol = () => { let m = 0; d.forEach(r => { let k = r.length; while (k > 0 && (r[k - 1] === '' || r[k - 1] == null)) k--; m = Math.max(m, k); }); return m; };
    let S;
    function rng(r, c, nr, nc) {
      const R = {
        getRow: () => r, getColumn: () => c, getNumRows: () => nr, getNumColumns: () => nc,
        getValues: () => { mark('reads', name); const o = []; for (let i = 0; i < nr; i++) { const row = []; for (let j = 0; j < nc; j++) { const v = (d[r - 1 + i] || [])[c - 1 + j]; row.push(v === undefined || v === null ? '' : v); } o.push(row); } return o; },
        getValue: () => R.getValues()[0][0],
        setValues: v => { mark('writes', name); v.forEach((row, i) => { d[r - 1 + i] = d[r - 1 + i] || []; row.forEach((x, j) => { d[r - 1 + i][c - 1 + j] = typeof x === 'string' && x[0] === "'" ? x.slice(1) : x; }); }); return P; },
        setValue: x => R.setValues([[x]]),
        clearContent: () => { mark('writes', name); for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) if (d[r - 1 + i]) d[r - 1 + i][c - 1 + j] = ''; return P; },
        createTextFinder: txt => ({ matchEntireCell: () => ({ findAll: () => { mark('reads', name); const o = []; for (let i = 0; i < nr; i++) if (String((d[r - 1 + i] || [])[c - 1]) === txt) o.push({ getRow: () => r + i }); return o; } }) }),
        getMergedRanges: () => []
      };
      const P = new Proxy(R, { get: (t, k) => (k in t ? t[k] : () => P) });
      return P;
    }
    const base = {
      getName: () => name, getSheetName: () => name, getLastRow: lastRow, getLastColumn: lastCol,
      getMaxRows: () => Math.max(d.length, 1000), getMaxColumns: () => 26,
      getDataRange: () => rng(1, 1, Math.max(1, lastRow()), Math.max(1, lastCol())),
      getRange: (r, c, nr, nc) => rng(r, c, nr || 1, nc || 1),
      deleteRow: r => { mark('writes', name); d.splice(r - 1, 1); },
      getBandings: () => [], getProtections: () => [], _d: d
    };
    S = new Proxy(base, { get: (t, k) => (k in t ? t[k] : () => S) });
    return S;
  }
  const SS = {
    getSheetByName: n => sheets[n] || null,
    insertSheet: n => { mark('writes', n); return (sheets[n] = mkSheet(n)); },
    getSheets: () => Object.values(sheets)
  };

  // ---------- 展示時鐘:固定從 115 學年第 1 學期的某一天開始,之後照實際經過的時間走 ----------
  const RealDate = Date, T0 = RealDate.now(), BASE = new RealDate('2026-12-22T10:00:00+08:00').getTime();
  class FakeDate extends RealDate {
    constructor(...a) { if (a.length) super(...a); else super(BASE + (RealDate.now() - T0)); }
    static now() { return BASE + (RealDate.now() - T0); }
  }
  const pad = n => String(n).padStart(2, '0');

  // ---------- 暫存與設定值 ----------
  const cache = new Map(), props = new Map();
  const CacheService = { getScriptCache: () => ({
    get: k => { const v = cache.has(k) ? cache.get(k) : null; if (v !== null && /^r:/.test(k) && TR) TR.cache = true; return v; },
    put: (k, v) => { cache.set(k, String(v)); }, remove: k => cache.delete(k),
    getAll: ks => { const o = {}; ks.forEach(k => { if (cache.has(k)) o[k] = cache.get(k); }); return o; },
    putAll: o => { Object.keys(o).forEach(k => cache.set(k, String(o[k]))); } }) };

  Object.assign(window, {
    FakeDate,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => SS,
      getUi: () => { throw new Error('Cannot call SpreadsheetApp.getUi() from this context.'); },
      newDataValidation: () => new Proxy({}, { get: (t, k) => (k === 'build' ? () => ({}) : () => t) }),
      BandingTheme: {}, BorderStyle: {}, WrapStrategy: {}, ProtectionType: {}
    },
    CacheService,
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (props.has(k) ? props.get(k) : null), setProperty: (k, v) => { props.set(k, String(v)); }, deleteProperty: k => props.delete(k) }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    Session: { getScriptTimeZone: () => 'Asia/Taipei' },
    HtmlService: {},
    Utilities: {
      DigestAlgorithm: { MD5: 'md5', SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (alg, s) => signed(alg === 'md5' ? md5(utf8(s)) : sha256(utf8(s))),
      getUuid: () => (crypto.randomUUID ? crypto.randomUUID() : 'u' + Math.random().toString(36).slice(2) + RealDate.now().toString(36)),
      sleep: () => {},
      formatDate: (d, tz, f) => { const t = new RealDate(d.getTime() + 8 * 3600e3); return f.replace('yyyy', t.getUTCFullYear()).replace('MM', pad(t.getUTCMonth() + 1)).replace('dd', pad(t.getUTCDate())).replace('HH', pad(t.getUTCHours())).replace('mm', pad(t.getUTCMinutes())); }
    },
    GASM: {
      load: data => { Object.keys(data).forEach(n => { sheets[n] = mkSheet(n, data[n]); }); },
      begin: () => { TR = { reads: new Set(), writes: new Set(), cache: false }; },
      end: () => { const t = TR; TR = null; return { reads: Array.from(t.reads), writes: Array.from(t.writes), cache: t.cache }; },
      sheets
    }
  });
})();
