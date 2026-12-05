/**
 * 油耗本 — 機車油耗 & 保養管理（Google Apps Script 網頁應用程式）
 * 資料全部存在綁定的這份 Google 試算表裡，可直接在試算表中修改。
 * 前端是另外架設的 PWA，透過 doPost 呼叫這裡。
 */

const SHEET_FUEL = '加油紀錄';
const SHEET_MAINT = '保養紀錄';
const SHEET_ITEMS = '保養項目';
const SHEET_CONF = '設定';
const DAY = 24 * 3600 * 1000;

// Google 登入用的 OAuth Client ID（公開資訊，不是密碼）
const GOOGLE_CLIENT_ID = '925174537220-kp3aqvar48kl9cu475puk58cga7v0gv0.apps.googleusercontent.com';

const FUEL_HEADERS = ['時間', '里程', '金額', '油價', '公升', '加滿', '備註'];
const MAINT_HEADERS = ['時間', '里程', '項目', '金額', '備註'];
const ITEM_HEADERS = ['項目', '間隔公里', '間隔月數', '備註'];

// SYM JET SL 158 參考值，請依保養手冊／車行建議在「保養項目」工作表調整
const DEFAULT_ITEMS = [
  ['機油', 1000, 3, '新車首次 300 km'],
  ['齒輪油', 3000, '', ''],
  ['空氣濾清器', 6000, 12, ''],
  ['火星塞', 10000, '', ''],
  ['驅動皮帶', 15000, '', '順便檢查普利珠、離合器'],
  ['冷卻液', 20000, 24, ''],
  ['煞車油', '', 24, ''],
  ['電瓶', '', 24, '檢查電壓'],
  ['輪胎', 15000, '', '依胎紋磨耗為準'],
];

const CONF_DEFAULT = [
  ['油種', '92'],
  ['手動油價', ''],      // 填數字則固定用這個油價，留空自動抓中油牌價
  ['上次油價', ''],
  ['上次油價時間', ''],
];

/* ---------------- 進入點（PWA 用的 JSON API） ---------------- */

/**
 * 第一次使用：在 Apps Script 編輯器上方選「getToken」→ 執行，
 * 再到「執行記錄」複製密鑰，貼到 PWA 的設定畫面。
 */
function getToken() {
  const t = token_();
  setup_();
  Logger.log('你的密鑰：' + t);
  return t;
}

function token_() {
  const props = PropertiesService.getScriptProperties();
  let t = props.getProperty('TOKEN');
  if (!t) {
    t = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('TOKEN', t);
  }
  return t;
}

/** 驗證 Google 登入的 ID token，確認是試算表擁有者本人，才發給密鑰 */
function login_(idToken) {
  if (!GOOGLE_CLIENT_ID) throw new Error('後端還沒設定 GOOGLE_CLIENT_ID');
  if (!idToken) throw new Error('缺少登入資料');
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Google 登入驗證失敗');
  const info = JSON.parse(r.getContentText());
  const owner = String(Session.getEffectiveUser().getEmail()).toLowerCase();
  if (info.aud !== GOOGLE_CLIENT_ID) throw new Error('Client ID 不符');
  if (String(info.email_verified) !== 'true') throw new Error('Email 未驗證');
  if (String(info.email).toLowerCase() !== owner) throw new Error('這個 Google 帳號（' + info.email + '）沒有權限');
  if (Number(info.exp) * 1000 < Date.now()) throw new Error('登入已過期，請再試一次');
  setup_();
  return { token: token_() };
}

/** 想換密鑰（例如手機遺失）時執行這個，舊密鑰立刻失效 */
function resetToken() {
  PropertiesService.getScriptProperties().deleteProperty('TOKEN');
  return getToken();
}

function doGet() {
  return ContentService.createTextOutput('油耗本 API 運作中');
}

function doPost(e) {
  let res;
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'login') {
      return ContentService.createTextOutput(JSON.stringify({ ok: true, data: login_(req.data && req.data.idToken) }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
    if (!token || req.token !== token) throw new Error('密鑰錯誤');
    const actions = {
      dashboard: () => getDashboard_(),
      addFuel: () => addFuel_(req.data || {}),
      undoLastFuel: () => undoLastFuel_(),
      addMaint: () => addMaint_(req.data || {}),
      undoLastMaint: () => undoLastMaint_(),
    };
    const fn = actions[req.action];
    if (!fn) throw new Error('未知的動作');
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { res = { ok: true, data: fn() }; } finally { lock.releaseLock(); }
  } catch (err) {
    res = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- 初始化 ---------------- */

function setup_() {
  const ss = SpreadsheetApp.getActive();
  const ensure = (name, headers, rows) => {
    let sh = ss.getSheetByName(name);
    if (sh) return sh;
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (rows && rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    return sh;
  };
  ensure(SHEET_FUEL, FUEL_HEADERS);
  ensure(SHEET_MAINT, MAINT_HEADERS);
  ensure(SHEET_ITEMS, ITEM_HEADERS, DEFAULT_ITEMS);
  ensure(SHEET_CONF, ['設定', '值'], CONF_DEFAULT);
}

function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function getConf_() {
  const sh = sheet_(SHEET_CONF);
  const n = sh.getLastRow();
  const conf = {};
  if (n >= 2) sh.getRange(2, 1, n - 1, 2).getValues().forEach(r => { conf[String(r[0]).trim()] = r[1]; });
  return conf;
}

function setConf_(key, val) {
  const sh = sheet_(SHEET_CONF);
  const n = sh.getLastRow();
  const keys = n >= 2 ? sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  const i = keys.indexOf(key);
  if (i >= 0) sh.getRange(i + 2, 2).setValue(val);
  else sh.appendRow([key, val]);
}

/* ---------------- 油價 ---------------- */

function getFuelPrice_() {
  const conf = getConf_();
  const manual = parseFloat(conf['手動油價']);
  if (manual > 0) return { price: manual, source: '手動設定' };

  const cache = CacheService.getScriptCache();
  const cached = cache.get('price');
  if (cached) return JSON.parse(cached);

  const type = String(conf['油種'] || '92').trim();
  try {
    const xml = UrlFetchApp.fetch(
      'https://vipmbr.cpc.com.tw/CPCSTN/ListPriceWebService.asmx/getCPCMainProdListPrice_XML',
      { muteHttpExceptions: true }
    ).getContentText();
    const blocks = xml.split(/<\/Table>/i);
    for (const b of blocks) {
      const name = (b.match(/<[^>]*產品名稱[^>]*>([^<]*)</) || [])[1] || '';
      if (name.indexOf(type + '無鉛') < 0) continue;
      const p = parseFloat((b.match(/<[^>]*牌價[^>]*>\s*([\d.]+)\s*</) || [])[1]);
      if (p > 0) {
        const r = { price: p, source: '中油牌價' };
        cache.put('price', JSON.stringify(r), 6 * 3600);
        setConf_('上次油價', p);
        setConf_('上次油價時間', new Date());
        return r;
      }
    }
  } catch (e) { /* 抓不到就用上次的 */ }

  const last = parseFloat(conf['上次油價']);
  if (last > 0) return { price: last, source: '上次油價' };
  return { price: 0, source: '無' };
}

/* ---------------- 讀取 ---------------- */

function toMs_(d) {
  if (d instanceof Date) return d.getTime();
  const t = new Date(d).getTime();
  return isNaN(t) ? 0 : t;
}

function readFuel_() {
  const sh = sheet_(SHEET_FUEL);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const out = [];
  sh.getRange(2, 1, n - 1, 7).getValues().forEach((r, i) => {
    const odo = Number(r[1]);
    if (!(odo > 0)) return;
    const amount = Number(r[2]) || 0;
    const price = Number(r[3]) || 0;
    let liters = Number(r[4]) || 0;
    if (!liters && price && amount) liters = amount / price;
    const f = String(r[5]).trim().toUpperCase();
    const full = !(r[5] === false || f === 'FALSE' || f === '否' || f === 'N');
    out.push({ row: i + 2, time: toMs_(r[0]), odo, amount, price, liters, full, note: String(r[6] || '') });
  });
  out.sort((a, b) => a.odo - b.odo || a.time - b.time);
  return out;
}

/** 跳停（加滿）法：兩次加滿之間的里程 ÷ 這段期間加的油 */
function computeFuel_(fuel) {
  let baseOdo = null, accL = 0, accAmt = 0;
  fuel.forEach(f => {
    accL += f.liters;
    accAmt += f.amount;
    if (!f.full) return;
    if (baseOdo != null && accL > 0 && f.odo > baseOdo) {
      f.dist = f.odo - baseOdo;
      f.segLiters = accL;
      f.segAmount = accAmt;
      f.kmpl = f.dist / accL;
    }
    baseOdo = f.odo; accL = 0; accAmt = 0;
  });
  return fuel;
}

function readMaint_() {
  const sh = sheet_(SHEET_MAINT);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const out = [];
  sh.getRange(2, 1, n - 1, 5).getValues().forEach((r, i) => {
    const odo = Number(r[1]) || 0;
    const items = String(r[2] || '').trim();
    if (!items) return;
    out.push({ row: i + 2, time: toMs_(r[0]), odo, items, amount: Number(r[3]) || 0, note: String(r[4] || '') });
  });
  out.sort((a, b) => a.time - b.time || a.odo - b.odo);
  return out;
}

function readItems_() {
  const sh = sheet_(SHEET_ITEMS);
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 4).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => ({ name: String(r[0]).trim(), km: Number(r[1]) || 0, months: Number(r[2]) || 0, note: String(r[3] || '') }));
}

/* ---------------- 主畫面資料 ---------------- */

function getDashboard_() {
  setup_();
  const tz = Session.getScriptTimeZone();
  const now = Date.now();
  const fuel = computeFuel_(readFuel_());
  const maint = readMaint_();
  const items = readItems_();
  const price = getFuelPrice_();

  let curOdo = 0;
  fuel.forEach(f => { curOdo = Math.max(curOdo, f.odo); });
  maint.forEach(m => { curOdo = Math.max(curOdo, m.odo); });

  // 依最近 90 天的騎乘量推估目前里程
  const lastFuel = fuel.length ? fuel.reduce((a, b) => (b.time > a.time ? b : a)) : null;
  let kmPerDay = 0;
  const recent = fuel.filter(f => f.time > now - 90 * DAY);
  if (recent.length >= 2) {
    const a = recent[0], b = recent[recent.length - 1];
    const days = (b.time - a.time) / DAY;
    if (days >= 1 && b.odo > a.odo) kmPerDay = (b.odo - a.odo) / days;
  }
  let estOdo = curOdo;
  if (lastFuel && kmPerDay > 0) {
    estOdo = Math.max(curOdo, Math.round(lastFuel.odo + kmPerDay * (now - lastFuel.time) / DAY));
  }

  // 油耗統計
  const segs = fuel.filter(f => f.kmpl);
  const sum = (arr, k) => arr.reduce((s, x) => s + (x[k] || 0), 0);
  const avgKmpl = segs.length ? sum(segs, 'dist') / sum(segs, 'segLiters') : null;
  const last5 = segs.slice(-5);
  const recentKmpl = last5.length ? sum(last5, 'dist') / sum(last5, 'segLiters') : null;
  const costPerKm = segs.length ? sum(segs, 'segAmount') / sum(segs, 'dist') : null;
  const lastKmpl = segs.length ? segs[segs.length - 1].kmpl : null;

  // 每月花費（含保養）
  const monthKey = t => Utilities.formatDate(new Date(t), tz, 'yyyy-MM');
  const months = {};
  for (let i = 5; i >= 0; i--) {
    const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - i);
    months[monthKey(d.getTime())] = { fuel: 0, maint: 0, liters: 0 };
  }
  fuel.forEach(f => { const m = months[monthKey(f.time)]; if (m) { m.fuel += f.amount; m.liters += f.liters; } });
  maint.forEach(x => { const m = months[monthKey(x.time)]; if (m) m.maint += x.amount; });
  const thisMonth = months[monthKey(now)];

  // 常用金額
  const freq = {};
  fuel.slice(-30).forEach(f => { if (f.amount) freq[f.amount] = (freq[f.amount] || 0) + 1; });
  let quick = Object.keys(freq).sort((a, b) => freq[b] - freq[a]).slice(0, 4).map(Number);
  if (quick.length < 3) [100, 150, 200].forEach(v => { if (quick.length < 4 && quick.indexOf(v) < 0) quick.push(v); });
  quick.sort((a, b) => a - b);

  // 保養狀態
  const maintStatus = items.map(it => {
    let last = null;
    maint.forEach(m => {
      if (m.items.split(/[、,，\s]+/).indexOf(it.name) >= 0) {
        if (!last || m.time > last.time || (m.time === last.time && m.odo > last.odo)) last = m;
      }
    });
    const s = { name: it.name, km: it.km, months: it.months, note: it.note, level: 'unknown' };
    if (!last) return s;
    s.lastOdo = last.odo;
    s.lastTime = last.time;
    let level = 'ok';
    if (it.km) {
      s.remainKm = it.km - (estOdo - last.odo);
      s.pctKm = Math.min(1, Math.max(0, (estOdo - last.odo) / it.km));
      if (s.remainKm <= 0) level = 'over';
      else if (s.remainKm <= Math.max(100, it.km * 0.1)) level = 'soon';
    }
    if (it.months) {
      const due = new Date(last.time); due.setMonth(due.getMonth() + it.months);
      s.remainDays = Math.round((due.getTime() - now) / DAY);
      s.pctTime = Math.min(1, Math.max(0, (now - last.time) / (due.getTime() - last.time)));
      if (s.remainDays <= 0) level = 'over';
      else if (s.remainDays <= 14 && level !== 'over') level = 'soon';
    }
    s.level = level;
    return s;
  });
  const order = { over: 0, soon: 1, unknown: 2, ok: 3 };
  maintStatus.sort((a, b) => order[a.level] - order[b.level]);

  return {
    price,
    fuelType: String(getConf_()['油種'] || '92'),
    curOdo, estOdo, kmPerDay,
    lastFuelTime: lastFuel ? lastFuel.time : null,
    avgKmpl, recentKmpl, lastKmpl, costPerKm,
    thisMonth,
    months: Object.keys(months).map(k => Object.assign({ month: k }, months[k])),
    quick,
    maintStatus,
    itemNames: items.map(i => i.name),
    fuelList: fuel.slice(-40).reverse().map(f => ({
      time: f.time, odo: f.odo, amount: f.amount, liters: f.liters, full: f.full, kmpl: f.kmpl || null, dist: f.dist || null, note: f.note,
    })),
    maintList: maint.slice(-30).reverse(),
    totalFuel: fuel.length,
  };
}

/* ---------------- 寫入 ---------------- */

function addFuel_(d) {
  const odo = Number(d.odo), amount = Number(d.amount);
  if (!(odo > 0)) throw new Error('請輸入里程');
  if (!(amount > 0)) throw new Error('請輸入金額');
  const fuel = readFuel_();
  const lastOdo = fuel.length ? fuel[fuel.length - 1].odo : 0;
  if (odo <= lastOdo && !d.force) throw new Error('里程 ' + odo + ' 沒有比上一筆 ' + lastOdo + ' 大，確定要記嗎？');

  const p = getFuelPrice_().price;
  let liters = Number(d.liters) || 0;
  if (!liters && p) liters = amount / p;
  const t = Number(d.time);
  sheet_(SHEET_FUEL).appendRow([
    t > 0 ? new Date(t) : new Date(), odo, amount, p || '', liters ? Math.round(liters * 100) / 100 : '', d.full !== false, d.note || '',
  ]);
  return getDashboard_();
}

function undoLastFuel_() {
  const sh = sheet_(SHEET_FUEL);
  if (sh.getLastRow() >= 2) sh.deleteRow(sh.getLastRow());
  return getDashboard_();
}

function addMaint_(d) {
  const odo = Number(d.odo);
  const items = (d.items || []).filter(String);
  if (!items.length) throw new Error('請至少選一個保養項目');
  if (!(odo > 0)) throw new Error('請輸入里程');
  const date = d.date ? new Date(d.date + 'T12:00:00') : new Date();
  sheet_(SHEET_MAINT).appendRow([date, odo, items.join('、'), Number(d.amount) || '', d.note || '']);
  return getDashboard_();
}

function undoLastMaint_() {
  const sh = sheet_(SHEET_MAINT);
  if (sh.getLastRow() >= 2) sh.deleteRow(sh.getLastRow());
  return getDashboard_();
}
