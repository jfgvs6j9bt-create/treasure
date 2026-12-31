// 使用方式：開啟你的 Google Sheet → 擴充功能 → Apps Script → 全選刪除後貼上這段程式碼。
// 設定密碼：左側「專案設定 → 指令碼屬性」新增 TOKEN，值至少 8 個字元（密碼不寫在程式裡，這個檔案可以放上 GitHub）。
// 存檔後在函式選單選 authorize 並按「執行」完成授權，再按「部署 → 新增部署作業 → 網頁應用程式」
// （執行身分：我；存取權：所有人），把網址貼到 App 的「設定」頁。
// 更新舊版：「部署 → 管理部署作業 → 編輯 → 版本選新版本」，網址不變。
//
// 版面（都從 A1 開始）：
//   第一個分頁：再平衡計算區塊（標的在欄，含 GOOGLEFINANCE 公式）
//   第二個分頁：各帳戶持股矩陣（標的在列、帳戶在欄），下方有美金與台幣合計
// 這兩個分頁會由 App 整頁重寫，請不要在裡面放其他資料；其他分頁不受影響。

function auth_(t) {
  const k = PropertiesService.getScriptProperties().getProperty('TOKEN') || '';
  if (k.length < 8) throw new Error('請先在指令碼屬性設定至少 8 個字元的 TOKEN');
  if (t !== k) throw new Error('密碼錯誤');
}

const L_ = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const GN_ = { g: '全球股票', t: '台股', b: '債券' }, GK_ = { '全球股票': 'g', '台股': 't', '債券': 'b' };
const label_ = g => String(g).split(':').pop();
const toY_ = g => { const m = String(g).split(':'); if (m.length < 2) return String(g); const p = m[0].toUpperCase(), c = m.slice(1).join(':'); return p == 'TPE' ? c + '.TW' : p == 'LON' ? c + '.L' : c; };
const toG_ = y => { y = String(y); return /\.TW$/i.test(y) ? 'TPE:' + y.slice(0, -3) : /\.L$/i.test(y) ? 'LON:' + y.slice(0, -2) : y; };
function sheets_() { const ss = SpreadsheetApp.getActive(), all = ss.getSheets(); return { calc: all[0], mat: all[1] || ss.insertSheet('持股矩陣') }; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
const txt_ = v => v === '' || v == null ? '' : "'" + v; // 一律存成文字，避免名稱被當成公式、數字或日期
function fit_(s, R, C) { if (s.getMaxRows() < R) s.insertRowsAfter(s.getMaxRows(), R - s.getMaxRows()); if (s.getMaxColumns() < C) s.insertColumnsAfter(s.getMaxColumns(), C - s.getMaxColumns()); }
// 先寫入新內容，再清掉多出來的舊範圍；寫入失敗時不會留下空白的分頁
function replace_(s, A) {
  const R = A.length, C = A[0].length, r0 = s.getLastRow(), c0 = s.getLastColumn();
  fit_(s, R, C);
  s.getRange(1, 1, R, C).setValues(A);
  if (r0 > R) s.getRange(R + 1, 1, r0 - R, Math.max(c0, C)).clear();
  if (c0 > C) s.getRange(1, C + 1, R, c0 - C).clear();
}
function price_(X, g, a) {
  const G = `GOOGLEFINANCE(${X}3,"PRICE")`, c = String(a.c || '');
  const f = /^TPE:/i.test(g) || c === 'TWD' ? `GOOGLEFINANCE("TWDUSD")*${G}`
    : c === 'GBp' || c === 'GBX' ? `${G}/100*GOOGLEFINANCE("GBPUSD")`
    : /^[A-Z]{3}$/.test(c) && c !== 'USD' ? `${G}*GOOGLEFINANCE("${c}USD")` : G;
  return +a.p > 0 ? `=IFERROR(${f},${+a.p})` : '=' + f; // GOOGLEFINANCE 查不到時，用 App 最後一次的美元報價
}
function grid_(R, C) { const A = []; for (let i = 0; i < R; i++) A.push(new Array(C).fill('')); return A; }

function doGet() { return out_({ error: '請使用新版 App' }); }

function doPost(e) {
  let lock = null;
  try {
    const b = JSON.parse(e.postData.contents);
    auth_(b.token);
    if (b.action === 'quote') return out_(quote_(b.syms || []));
    lock = LockService.getScriptLock(); lock.waitLock(20000); // 避免兩台裝置同時讀寫
    if (b.action === 'read') return out_(read_());
    if (b.action !== 'write') throw new Error('不支援的動作');
    if (!b.force && read_().rev !== b.base) return out_({ conflict: true });
    write_(b.data);
    SpreadsheetApp.flush();
    return out_({ ok: true, rev: read_().rev });
  } catch (x) {
    return out_({ error: x.message });
  } finally {
    if (lock) lock.releaseLock();
  }
}

function quote_(list) {
  const syms = list.map(String).filter(String), q = {};
  const rs = UrlFetchApp.fetchAll(syms.map(y => ({
    url: 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(y) + '?interval=1d&range=1d',
    muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' }
  })));
  rs.forEach((r, i) => { try { const m = JSON.parse(r.getContentText()).chart.result[0].meta; q[syms[i]] = { p: m.regularMarketPrice, c: m.currency }; } catch (x) {} });
  let rates = {};
  try { rates = JSON.parse(UrlFetchApp.fetch('https://open.er-api.com/v6/latest/USD').getContentText()).rates; } catch (x) {}
  return { q: q, rates: rates };
}

function read_() {
  const S = sheets_(), cv = S.calc.getDataRange().getValues(), mv = S.mat.getDataRange().getValues();
  const c = (r, k) => (cv[r - 1] || [])[k - 1], m = (r, k) => (mv[r - 1] || [])[k - 1];
  const acc = [], rows = {}, as = [];
  for (let k = 2; String(m(1, k) || '').trim(); k++) acc.push(String(m(1, k)).trim());
  for (let r = 2; r <= mv.length; r++) {
    const l = String(m(r, 1) || '').trim();
    if (l && !/^(合計|台幣)/.test(l) && !rows[l]) rows[l] = r;
  }
  for (let k = 0; String(c(3, 2 + k) || '').trim(); k++) {
    const g = String(c(3, 2 + k)).trim(), h = {}, r = rows[g];
    if (r) acc.forEach((a, j) => { const v = m(r, 2 + j), x = +v; if (isNaN(x)) throw new Error(`Sheet 裡 ${g} 在「${a}」的股數不是數字：${v}`); if (x) h[a] = x; });
    as.push({ s: String(c(15, 2 + k) || '').trim() || label_(g), g: g, y: String(c(14, 2 + k) || '').trim() || toY_(g), t: Math.round((+c(4, 2 + k) || 0) * 100000) / 1000, p: +c(6, 2 + k) || 0, h: h, k: GK_[String(c(16, 2 + k) || '').trim()] || '' });
  }
  const inj = +c(1, 5) || 0;
  let cfg = null;
  try { cfg = JSON.parse(c(17, 2)) || null; } catch (x) {}
  // 版本碼只看使用者資料，不含會跳動的報價；在 Sheet 手動修改也會改變
  const sig = JSON.stringify([acc, as.map(a => [a.s, a.g, a.y, a.t, a.h, a.k]), inj, cfg]);
  const rev = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, sig, Utilities.Charset.UTF_8));
  return { as: as, acc: acc, inj: inj, cfg: cfg, fx: +c(2, 9) || 0, rev: rev };
}

function write_(d) {
  if (!d || !Array.isArray(d.as) || !Array.isArray(d.acc) || !d.as.length) throw new Error('資料格式不正確，未寫入');
  const gs = d.as.map(a => a.g || toG_(a.y || a.s));
  if (new Set(gs).size !== gs.length) throw new Error('有重複的標的代號，未寫入');
  // 舊版 App 不會送出分組資料，這時保留 Sheet 裡原有的設定
  let old = { as: [], cfg: null };
  if (!d.cfg) { try { old = read_(); } catch (x) {} }
  const cfg = d.cfg ? { g: d.cfg.g, t: d.cfg.t, b: d.cfg.b, cap: d.cfg.cap } : old.cfg;
  const kind = a => GN_[a.k || (old.as.find(o => o.s === a.s) || {}).k] || '';
  const n = d.as.length, m = d.acc.length, S = sheets_();
  const q = s => "'" + s.getName().replace(/'/g, "''") + "'", cn = q(S.calc), mn = q(S.mat);
  const last = L_(1 + n), lastAcc = L_(1 + m), tr = n + 3;

  // ---- 第一個分頁：計算區塊 ----
  const A = grid_(17, Math.max(9, 1 + n)), put = (r, k, v) => { A[r - 1][k - 1] = v; };
  ['目前淨值', '', '標的', '設定比例', '持股數', '市值', '總價值', '實際占比', '交易金額', '交易股數', '預期再平衡後淨值', '實際再平衡後淨值', '再平衡後比例', 'Yahoo代號(App 報價用)', '顯示名稱', '分組', '分組設定(App 使用)']
    .forEach((t, i) => put(i + 1, 1, t));
  put(1, 2, `=SUM(B7:${last}7)`); put(1, 3, 'USD'); put(1, 4, '投資金額(美金)'); put(1, 5, d.inj || ''); put(1, 6, '投入的美金'); put(1, 8, '折合台幣'); put(1, 9, '=E1*I2');
  put(2, 2, '=GOOGLEFINANCE("USDTWD")*B1'); put(2, 3, 'TWD'); put(2, 4, '再平衡實際金額'); put(2, 5, `=SUM(B9:${last}9)`); put(2, 8, '台幣匯率'); put(2, 9, '=GOOGLEFINANCE("USDTWD")');
  d.as.forEach((a, k) => {
    const k2 = 2 + k, X = L_(k2), g = a.g || toG_(a.y || a.s), r = 2 + k;
    put(3, k2, txt_(g)); put(4, k2, (+a.t || 0) / 100);
    put(5, k2, `=SUM(${mn}!B${r}:${lastAcc}${r})`);
    put(6, k2, price_(X, g, a));
    put(7, k2, `=${X}5*${X}6`); put(8, k2, `=${X}7/$B$1`); put(9, k2, `=${X}10*${X}6`);
    put(10, k2, `=TRUNC((${X}11-${X}7)/${X}6,0)`); put(11, k2, `=($B$1+$E$1)*${X}4`); put(12, k2, `=${X}10*${X}6+${X}7`);
    put(13, k2, `=${X}12/SUM($B$12:$${last}$12)`); put(14, k2, txt_(a.y || toY_(g))); put(15, k2, txt_(a.s)); put(16, k2, kind(a));
  });

  if (cfg) put(17, 2, txt_(JSON.stringify(cfg)));

  // ---- 第二個分頁：持股矩陣 ----
  const B = grid_(n + 4, m + 2), putm = (r, k, v) => { B[r - 1][k - 1] = v; };
  putm(1, 1, '標的'); putm(tr, 1, '合計(美金)'); putm(tr + 1, 1, '台幣');
  d.as.forEach((a, k) => { putm(2 + k, 1, txt_(gs[k])); d.acc.forEach((ac, j) => putm(2 + k, 2 + j, a.h[ac] || '')); });
  d.acc.forEach((ac, j) => {
    const X = L_(2 + j);
    putm(1, 2 + j, txt_(ac));
    putm(tr, 2 + j, '=' + (d.as.map((a, k) => `${X}${2 + k}*${cn}!$${L_(2 + k)}$6`).join('+') || '0'));
    putm(tr + 1, 2 + j, `=${X}${tr}*${cn}!$I$2`);
  });
  putm(tr, 2 + m, `=SUM(B${tr}:${lastAcc}${tr})`); putm(tr + 1, 2 + m, `=SUM(B${tr + 1}:${lastAcc}${tr + 1})`);

  replace_(S.mat, B); replace_(S.calc, A);
  S.calc.getRange('A1:A17').setFontWeight('bold'); S.calc.setFrozenColumns(1);
  S.mat.getRange(1, 1, 1, m + 2).setFontWeight('bold'); S.mat.getRange(1, 1, n + 4, 1).setFontWeight('bold');
  S.mat.setFrozenRows(1); S.mat.setFrozenColumns(1);
  ['B1:B2', 'E2', 'I1'].forEach(a => S.calc.getRange(a).setNumberFormat('#,##0')); S.calc.getRange('I2').setNumberFormat('0.000');
  if (n) {
    [4, 8, 13].forEach(r => S.calc.getRange(r, 2, 1, n).setNumberFormat('0.0%'));
    [7, 9, 11, 12].forEach(r => S.calc.getRange(r, 2, 1, n).setNumberFormat('#,##0'));
    S.calc.getRange(5, 2, 1, n).setNumberFormat('#,##0.####'); S.calc.getRange(6, 2, 1, n).setNumberFormat('0.00##');
    S.calc.getRange(3, 2, 1, n).setFontWeight('bold'); S.calc.getRange(14, 1, 4, n + 1).setFontColor('#888888');
  }
  if (n && m) {
    S.mat.getRange(2, 2, n, m).setNumberFormat('#,##0.####');
    S.mat.getRange(tr, 2, 2, m + 1).setNumberFormat('#,##0');
  }
}

// 部署前在編輯器選擇 authorize 並按「執行」，授權後即可由 Apps Script 代為抓取報價。
function authorize() { SpreadsheetApp.getActive().getName(); UrlFetchApp.fetch('https://open.er-api.com/v6/latest/USD'); }
