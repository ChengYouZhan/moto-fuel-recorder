/**
 * 油耗本 — 機車油耗 & 保養管理（Google Apps Script 後端 API）
 * 資料全部存在綁定的這份 Google 試算表裡，可直接在試算表中修改。
 * 前端是另外架設的 PWA，透過 doPost 呼叫這裡。
 */

const SHEET_FUEL = '加油紀錄';
const SHEET_MAINT = '保養紀錄';
const SHEET_ITEMS = '保養項目';
const SHEET_CONF = '設定';
const SHEET_CARS = '車輛';
const SHEET_DUE = '期限';
const DAY = 24 * 3600 * 1000;
const SCHEMA = '3';

// Google 登入用的 OAuth Client ID（公開資訊，不是密碼）
const GOOGLE_CLIENT_ID = '925174537220-kp3aqvar48kl9cu475puk58cga7v0gv0.apps.googleusercontent.com';

const FUEL_HEADERS = ['時間', '里程', '金額', '油價', '公升', '加滿', '備註', '車輛'];
const MAINT_HEADERS = ['時間', '里程', '項目', '金額', '備註', '車輛'];
const ITEM_HEADERS = ['項目', '間隔公里', '間隔月數', '備註', '車輛（空白=全部車）'];
const CAR_HEADERS = ['名稱', '油種', '手動油價', '備註'];
const DUE_HEADERS = ['車輛', '項目', '到期日', '週期月數', '提前提醒天數', '備註'];
const DEFAULT_CAR = 'JET SL 158';
const FUEL_TYPES = ['92', '95', '98', '柴油'];

// SYM JET SL 158 參考值，請依保養手冊／車行建議在「保養項目」工作表調整
const DEFAULT_ITEMS = [
  ['機油', 1000, 3, '新車首次 300 km', ''],
  ['齒輪油', 3000, '', '', ''],
  ['空氣濾清器', 6000, 12, '', ''],
  ['火星塞', 10000, '', '', ''],
  ['驅動皮帶', 15000, '', '順便檢查普利珠、離合器', ''],
  ['冷卻液', 20000, 24, '', ''],
  ['煞車油', '', 24, '', ''],
  ['電瓶', '', 24, '檢查電壓', ''],
  ['輪胎', 15000, '', '依胎紋磨耗為準', ''],
];

/* ---------------- 密鑰與登入 ---------------- */

/** 手動取得密鑰：選 getToken → 執行 → 看執行記錄 */
function getToken() {
  const t = token_();
  setup_();
  Logger.log('你的密鑰：' + t);
  return t;
}

/** 想換密鑰（例如手機遺失）時執行這個，舊密鑰立刻失效，各裝置重新 Google 登入即可 */
function resetToken() {
  PropertiesService.getScriptProperties().deleteProperty('TOKEN');
  return getToken();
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

/* ---------------- 進入點 ---------------- */

function doGet() {
  return ContentService.createTextOutput('油耗本 API 運作中');
}

function doPost(e) {
  let res;
  try {
    const req = JSON.parse(e.postData.contents);
    const d = req.data || {};
    if (req.action === 'login') {
      res = { ok: true, data: login_(d.idToken) };
    } else {
      const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
      if (!token || req.token !== token) throw new Error('密鑰錯誤');
      const actions = {
        dashboard: () => getDashboard_(d.vehicle),
        addFuel: () => addFuel_(d),
        undoLastFuel: () => undoLast_(SHEET_FUEL, 8, d.vehicle),
        addMaint: () => addMaint_(d),
        undoLastMaint: () => undoLast_(SHEET_MAINT, 6, d.vehicle),
        addVehicle: () => addVehicle_(d),
        updateVehicle: () => updateVehicle_(d),
        deleteVehicle: () => deleteVehicle_(d),
        saveDeadline: () => saveDeadline_(d),
        deleteDeadline: () => deleteDeadline_(d),
        completeDeadline: () => completeDeadline_(d),
        importFuel: () => importFuel_(d),
        importMaint: () => importMaint_(d),
      };
      const fn = actions[req.action];
      if (!fn) throw new Error('未知的動作');
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { setup_(); res = { ok: true, data: fn() }; } finally { lock.releaseLock(); }
    }
  } catch (err) {
    res = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- 初始化／升級 ---------------- */

function setup_() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.getActive();
  if (props.getProperty('SCHEMA') === SCHEMA && ss.getSheetByName(SHEET_CARS) && ss.getSheetByName(SHEET_DUE)) return;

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
  ensure(SHEET_CONF, ['設定', '值'], [['手動油價', '']]);
  const oldType = String(getConf_()['油種'] || '92').trim();
  ensure(SHEET_CARS, CAR_HEADERS, [[DEFAULT_CAR, FUEL_TYPES.indexOf(oldType) >= 0 ? oldType : '92', '', '']]);
  ensure(SHEET_DUE, DUE_HEADERS);

  // 舊版資料表補上「車輛」欄標題（舊資料的車輛欄空白 = 第一台車）
  [[SHEET_FUEL, FUEL_HEADERS], [SHEET_MAINT, MAINT_HEADERS], [SHEET_ITEMS, ITEM_HEADERS]].forEach(([name, h]) => {
    ss.getSheetByName(name).getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
  });
  props.setProperty('SCHEMA', SCHEMA);
}

function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function getConf_() {
  const sh = sheet_(SHEET_CONF);
  const conf = {};
  if (!sh) return conf;
  const n = sh.getLastRow();
  if (n >= 2) sh.getRange(2, 1, n - 1, 2).getValues().forEach(r => { conf[String(r[0]).trim()] = r[1]; });
  return conf;
}

/* ---------------- 車輛 ---------------- */

function getCars_() {
  const sh = sheet_(SHEET_CARS);
  const n = sh.getLastRow();
  const cars = n < 2 ? [] : sh.getRange(2, 1, n - 1, 3).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => {
      const fuel = String(r[1]).trim();
      return { name: String(r[0]).trim(), fuel: FUEL_TYPES.indexOf(fuel) >= 0 ? fuel : '92', manual: Number(r[2]) || 0 };
    });
  return cars.length ? cars : [{ name: DEFAULT_CAR, fuel: '92', manual: 0 }];
}

function resolveCar_(name, cars) {
  cars = cars || getCars_();
  name = String(name || '').trim();
  return cars.find(c => c.name === name) || cars[0];
}

/** 車輛欄空白的舊資料算第一台車 */
function carOf_(v, defName) { return String(v || '').trim() || defName; }

function addVehicle_(d) {
  const name = String(d.name || '').trim();
  if (!name) throw new Error('請輸入車輛名稱');
  if (name.length > 30) throw new Error('名稱太長');
  const cars = getCars_();
  if (cars.some(c => c.name === name)) throw new Error('已經有「' + name + '」了');
  const fuel = FUEL_TYPES.indexOf(String(d.fuel)) >= 0 ? String(d.fuel) : '92';
  sheet_(SHEET_CARS).appendRow([name, fuel, '', '']);
  return getDashboard_(name);
}

/** 修改車輛名稱／油種／手動油價；改名時一併更新所有紀錄的車輛欄 */
function updateVehicle_(d) {
  const cars = getCars_();
  const car = resolveCar_(d.vehicle, cars);
  const newName = String(d.name || '').trim() || car.name;
  if (newName.length > 30) throw new Error('名稱太長');
  if (newName !== car.name && cars.some(c => c.name === newName)) throw new Error('已經有「' + newName + '」了');
  const fuel = FUEL_TYPES.indexOf(String(d.fuel)) >= 0 ? String(d.fuel) : car.fuel;
  const manual = Number(d.manual) > 0 ? Number(d.manual) : '';

  const sh = sheet_(SHEET_CARS);
  const n = sh.getLastRow();
  const names = n >= 2 ? sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  const i = names.indexOf(car.name);
  if (i >= 0) sh.getRange(i + 2, 1, 1, 3).setValues([[newName, fuel, manual]]);
  else sh.appendRow([newName, fuel, manual, '']);

  if (newName !== car.name) {
    const isFirst = cars[0].name === car.name;
    [[SHEET_FUEL, 8], [SHEET_MAINT, 6], [SHEET_ITEMS, 5], [SHEET_DUE, 1]].forEach(([name, col]) => {
      const s2 = sheet_(name);
      const m = s2.getLastRow();
      if (m < 2) return;
      const rg = s2.getRange(2, col, m - 1, 1);
      const vals = rg.getValues();
      let changed = false;
      vals.forEach(r => {
        const v = String(r[0]).trim();
        // 保養項目的空白代表「全部車」，不要動；紀錄的空白代表第一台車，一起改名
        if (v === car.name || (!v && isFirst && name !== SHEET_ITEMS)) { r[0] = newName; changed = true; }
      });
      if (changed) rg.setValues(vals);
    });
  }
  return getDashboard_(newName);
}

/** 刪除車輛：只允許沒有任何紀錄的車，避免資料「消失」 */
function deleteVehicle_(d) {
  const cars = getCars_();
  if (cars.length <= 1) throw new Error('至少要保留一台車');
  const car = resolveCar_(d.vehicle, cars);
  const def = cars[0].name;
  if (readFuel_(car.name, def).length || readMaint_(car.name, def).length || readDue_(car.name, def).length) {
    throw new Error('「' + car.name + '」還有紀錄，請先到試算表刪除或改到其他車，再刪除車輛');
  }
  const sh = sheet_(SHEET_CARS);
  const names = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim());
  const i = names.indexOf(car.name);
  if (i >= 0) sh.deleteRow(i + 2);
  return getDashboard_(cars.find(c => c.name !== car.name).name);
}

/* ---------------- 期限提醒（驗車、保險、稅） ---------------- */

const tz_ = () => Session.getScriptTimeZone();
const ymd_ = d => Utilities.formatDate(d, tz_(), 'yyyy-MM-dd');
const parseYmd_ = s => {
  const m = String(s || '').match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) throw new Error('日期格式錯誤');
  return new Date(+m[1], m[2] - 1, +m[3]);
};
function addMonthsDate_(d, n) {
  const r = new Date(d.getFullYear(), d.getMonth() + n, 1);
  const last = new Date(r.getFullYear(), r.getMonth() + 1, 0).getDate();
  r.setDate(Math.min(d.getDate(), last));
  return r;
}
function todayMid_() { return parseYmd_(ymd_(new Date())); }

function readDue_(carName, defName) {
  const sh = sheet_(SHEET_DUE);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const today = todayMid_().getTime();
  const out = [];
  sh.getRange(2, 1, n - 1, 6).getValues().forEach((r, i) => {
    if (carOf_(r[0], defName) !== carName || !String(r[1]).trim()) return;
    const due = r[2] instanceof Date ? r[2] : (r[2] ? new Date(r[2]) : null);
    if (!due || isNaN(due)) return;
    const dueMid = parseYmd_(ymd_(due));
    const notify = r[4] === '' ? 30 : Number(r[4]) || 0;
    const daysLeft = Math.round((dueMid.getTime() - today) / DAY);
    out.push({
      row: i + 2, name: String(r[1]).trim(), due: ymd_(dueMid), months: Number(r[3]) || 0, notify,
      note: String(r[5] || ''), daysLeft, level: daysLeft < 0 ? 'over' : daysLeft <= notify ? 'soon' : 'ok',
    });
  });
  out.sort((a, b) => a.daysLeft - b.daysLeft);
  return out;
}

/** 取得並確認這一列屬於這台車、項目名稱相符，避免試算表被改過後改錯列 */
function dueRow_(d, car, defName) {
  const row = Number(d.row);
  const sh = sheet_(SHEET_DUE);
  if (!(row >= 2) || row > sh.getLastRow()) throw new Error('找不到這個項目，請重新整理');
  const r = sh.getRange(row, 1, 1, 2).getValues()[0];
  if (carOf_(r[0], defName) !== car.name || String(r[1]).trim() !== String(d.oldName || d.name).trim()) throw new Error('資料已變動，請重新整理');
  return row;
}

function saveDeadline_(d) {
  const cars = getCars_();
  const car = resolveCar_(d.vehicle, cars);
  const name = String(d.name || '').trim();
  if (!name) throw new Error('請輸入項目名稱');
  const due = parseYmd_(d.due);
  const months = Math.max(0, Math.round(Number(d.months) || 0));
  const notify = Math.max(0, Math.round(Number(d.notify) || 0));
  const vals = [car.name, name, due, months || '', notify, String(d.note || '')];
  const sh = sheet_(SHEET_DUE);
  if (d.row) sh.getRange(dueRow_(d, car, cars[0].name), 1, 1, 6).setValues([vals]);
  else sh.appendRow(vals);
  return getDashboard_(car.name);
}

function deleteDeadline_(d) {
  const cars = getCars_();
  const car = resolveCar_(d.vehicle, cars);
  sheet_(SHEET_DUE).deleteRow(dueRow_(d, car, cars[0].name));
  return getDashboard_(car.name);
}

/** 完成：到期日往後推一個週期（推到今天之後）；一次性項目直接刪除；有金額就記到保養紀錄 */
function completeDeadline_(d) {
  const cars = getCars_();
  const car = resolveCar_(d.vehicle, cars);
  const sh = sheet_(SHEET_DUE);
  const row = dueRow_(d, car, cars[0].name);
  const r = sh.getRange(row, 1, 1, 6).getValues()[0];
  const months = Number(r[3]) || 0;
  if (months > 0) {
    let next = addMonthsDate_(parseYmd_(ymd_(new Date(r[2]))), months);
    const today = todayMid_();
    while (next <= today) next = addMonthsDate_(next, months);
    sh.getRange(row, 3).setValue(next);
  } else {
    sh.deleteRow(row);
  }
  const amount = Number(d.amount) || 0;
  if (amount > 0) {
    sheet_(SHEET_MAINT).appendRow([d.date ? parseYmd_(d.date) : new Date(), Number(d.odo) || '', String(r[1]).trim(), amount, '期限項目', car.name]);
  }
  return getDashboard_(car.name);
}

/* ---------------- 油價 ---------------- */

function getPrices_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('prices');
  if (cached) return JSON.parse(cached);
  const props = PropertiesService.getScriptProperties();
  try {
    const xml = UrlFetchApp.fetch(
      'https://vipmbr.cpc.com.tw/CPCSTN/ListPriceWebService.asmx/getCPCMainProdListPrice_XML',
      { muteHttpExceptions: true }
    ).getContentText();
    const map = {};
    xml.split(/<\/Table>/i).forEach(b => {
      const name = (b.match(/<[^>]*產品名稱[^>]*>([^<]*)</) || [])[1] || '';
      const p = parseFloat((b.match(/<[^>]*牌價[^>]*>\s*([\d.]+)\s*</) || [])[1]);
      if (!(p > 0)) return;
      const m = name.match(/(9[258])無鉛/);
      if (m && !map[m[1]]) map[m[1]] = p;
      else if (/超級柴油/.test(name) && !map['柴油']) map['柴油'] = p;
    });
    if (Object.keys(map).length) {
      const r = { map, source: '中油牌價' };
      cache.put('prices', JSON.stringify(r), 6 * 3600);
      props.setProperty('LASTPRICES', JSON.stringify(map));
      return r;
    }
  } catch (e) { /* 抓不到就用上次的 */ }
  const last = JSON.parse(props.getProperty('LASTPRICES') || '{}');
  if (!last['92']) { const old = parseFloat(getConf_()['上次油價']); if (old > 0) last['92'] = old; }
  return { map: last, source: '上次油價' };
}

function fuelPrice_(car) {
  if (car.manual > 0) return { price: car.manual, source: '手動設定' };
  const g = parseFloat(getConf_()['手動油價']);
  if (g > 0) return { price: g, source: '手動設定' };
  const pr = getPrices_();
  const p = Number(pr.map[car.fuel]) || 0;
  return p ? { price: p, source: pr.source } : { price: 0, source: '無' };
}

/* ---------------- 讀取 ---------------- */

function toMs_(d) {
  if (d instanceof Date) return d.getTime();
  const t = new Date(d).getTime();
  return isNaN(t) ? 0 : t;
}

function readFuel_(carName, defName) {
  const sh = sheet_(SHEET_FUEL);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const out = [];
  sh.getRange(2, 1, n - 1, 8).getValues().forEach((r, i) => {
    if (carOf_(r[7], defName) !== carName) return;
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

/** 跳停（加滿）法：兩次加滿之間的里程 ÷ 這段期間加的油；不合理的值（<3 或 >120 km/L）標為異常 */
function computeFuel_(fuel) {
  let baseOdo = null, accL = 0, accAmt = 0;
  fuel.forEach(f => {
    accL += f.liters;
    accAmt += f.amount;
    if (!f.full) return;
    if (baseOdo != null && accL > 0 && f.odo > baseOdo) {
      const k = (f.odo - baseOdo) / accL;
      if (k >= 3 && k <= 120) {
        f.dist = f.odo - baseOdo;
        f.segLiters = accL;
        f.segAmount = accAmt;
        f.kmpl = k;
      } else {
        f.anomaly = true;   // 多半是里程打錯或中間漏記，不列入平均
      }
    }
    baseOdo = f.odo; accL = 0; accAmt = 0;
  });
  return fuel;
}

function readMaint_(carName, defName) {
  const sh = sheet_(SHEET_MAINT);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const out = [];
  sh.getRange(2, 1, n - 1, 6).getValues().forEach((r, i) => {
    if (carOf_(r[5], defName) !== carName) return;
    const items = String(r[2] || '').trim();
    if (!items) return;
    out.push({ row: i + 2, time: toMs_(r[0]), odo: Number(r[1]) || 0, items, amount: Number(r[3]) || 0, note: String(r[4] || '') });
  });
  out.sort((a, b) => a.time - b.time || a.odo - b.odo);
  return out;
}

function readItems_(carName) {
  const sh = sheet_(SHEET_ITEMS);
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 5).getValues()
    .filter(r => String(r[0]).trim() && (!String(r[4]).trim() || String(r[4]).trim() === carName))
    .map(r => ({ name: String(r[0]).trim(), km: Number(r[1]) || 0, months: Number(r[2]) || 0, note: String(r[3] || '') }));
}

/* ---------------- 主畫面資料 ---------------- */

function getDashboard_(vehicle) {
  const tz = Session.getScriptTimeZone();
  const now = Date.now();
  const cars = getCars_();
  const car = resolveCar_(vehicle, cars);
  const def = cars[0].name;
  const fuel = computeFuel_(readFuel_(car.name, def));
  const maint = readMaint_(car.name, def);
  const items = readItems_(car.name);
  const price = fuelPrice_(car);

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
    vehicle: car.name,
    vehicles: cars.map(c => ({ name: c.name, fuel: c.fuel, manual: c.manual })),
    price,
    fuelType: car.fuel,
    curOdo, estOdo, kmPerDay,
    lastFuelTime: lastFuel ? lastFuel.time : null,
    avgKmpl, recentKmpl, lastKmpl, costPerKm,
    segCount: segs.length,
    thisMonth,
    months: Object.keys(months).map(k => Object.assign({ month: k }, months[k])),
    quick,
    maintStatus,
    deadlines: readDue_(car.name, def),
    itemNames: items.map(i => i.name),
    fuelList: fuel.slice(-40).reverse().map(f => ({
      time: f.time, odo: f.odo, amount: f.amount, liters: f.liters, full: f.full, kmpl: f.kmpl || null, dist: f.dist || null, anomaly: !!f.anomaly, note: f.note,
    })),
    maintList: maint.slice(-30).reverse(),
    totalFuel: fuel.length,
    // 趨勢圖用的完整序列：[時間, 里程, 金額, 公升, 油耗(0=無), 異常(0/1)]
    series: fuel.map(f => [f.time, f.odo, f.amount, Math.round(f.liters * 100) / 100, f.kmpl ? Math.round(f.kmpl * 100) / 100 : 0, f.anomaly ? 1 : 0]),
    maintSeries: maint.map(m => [m.time, m.odo, m.amount]),
  };
}

/* ---------------- 寫入 ---------------- */

function addFuel_(d) {
  const cars = getCars_();
  const car = resolveCar_(d.vehicle, cars);
  const odo = Number(d.odo), amount = Number(d.amount);
  if (!(odo > 0)) throw new Error('請輸入里程');
  if (!(amount > 0)) throw new Error('請輸入金額');
  const fuel = readFuel_(car.name, cars[0].name);
  const lastOdo = fuel.length ? fuel[fuel.length - 1].odo : 0;
  if (odo <= lastOdo && !d.force) throw new Error('里程 ' + odo + ' 沒有比上一筆 ' + lastOdo + ' 大，確定要記嗎？');

  const p = fuelPrice_(car).price;
  let liters = Number(d.liters) || 0;
  if (!liters && p) liters = amount / p;
  const t = Number(d.time);
  sheet_(SHEET_FUEL).appendRow([
    t > 0 ? new Date(t) : new Date(), odo, amount, p || '', liters ? Math.round(liters * 100) / 100 : '', d.full !== false, d.note || '', car.name,
  ]);
  return getDashboard_(car.name);
}

function addMaint_(d) {
  const car = resolveCar_(d.vehicle);
  const odo = Number(d.odo);
  const items = (d.items || []).filter(String);
  if (!items.length) throw new Error('請至少選一個保養項目');
  if (!(odo > 0)) throw new Error('請輸入里程');
  const date = d.date ? new Date(d.date + 'T12:00:00') : new Date();
  sheet_(SHEET_MAINT).appendRow([date, odo, items.join('、'), Number(d.amount) || '', d.note || '', car.name]);
  return getDashboard_(car.name);
}

/** 刪除這台車在試算表中最下面的一列 */
function undoLast_(sheetName, carCol, vehicle) {
  const cars = getCars_();
  const car = resolveCar_(vehicle, cars);
  const sh = sheet_(sheetName);
  const n = sh.getLastRow();
  if (n >= 2) {
    const col = sh.getRange(2, carCol, n - 1, 1).getValues();
    for (let i = col.length - 1; i >= 0; i--) {
      if (carOf_(col[i][0], cars[0].name) === car.name) { sh.deleteRow(i + 2); break; }
    }
  }
  return getDashboard_(car.name);
}

/* ---------------- CSV 匯入 ---------------- */

function appendRows_(sh, rows) {
  if (!rows.length) return;
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function importFuel_(d) {
  const cars = getCars_();
  const car = resolveCar_(d.vehicle, cars);
  const existing = new Set(readFuel_(car.name, cars[0].name).map(f => f.odo));
  const nowPrice = fuelPrice_(car).price;
  const out = [];
  let skipped = 0;
  (d.rows || []).forEach(r => {
    const odo = Number(r.odo), t = Number(r.time);
    let amount = Number(r.amount) || 0, liters = Number(r.liters) || 0, price = Number(r.price) || 0;
    if (!(odo > 0) || !(t > 0) || existing.has(odo)) { skipped++; return; }
    let note = String(r.note || '');
    if (!price && amount && liters) price = amount / liters;
    if (!amount && liters && price) amount = liters * price;
    if (!liters && amount && price) liters = amount / price;
    if (!liters && amount && nowPrice) { price = nowPrice; liters = amount / price; note = (note ? note + ' ' : '') + '(油價估算)'; }
    if (!amount && !liters) { skipped++; return; }
    existing.add(odo);
    out.push([new Date(t), odo, Math.round(amount * 100) / 100 || '', price ? Math.round(price * 100) / 100 : '',
      liters ? Math.round(liters * 100) / 100 : '', r.full !== false, note, car.name]);
  });
  out.sort((a, b) => a[1] - b[1]);
  appendRows_(sheet_(SHEET_FUEL), out);
  return { imported: out.length, skipped, dash: getDashboard_(car.name) };
}

function importMaint_(d) {
  const cars = getCars_();
  const car = resolveCar_(d.vehicle, cars);
  const key = (t, odo, items) => new Date(t).toDateString() + '|' + odo + '|' + items;
  const existing = new Set(readMaint_(car.name, cars[0].name).map(m => key(m.time, m.odo, m.items)));
  const out = [];
  let skipped = 0;
  (d.rows || []).forEach(r => {
    const t = Number(r.time), odo = Number(r.odo) || 0, items = String(r.items || '').trim();
    if (!(t > 0) || !items) { skipped++; return; }
    const k = key(t, odo, items);
    if (existing.has(k)) { skipped++; return; }
    existing.add(k);
    out.push([new Date(t), odo || '', items, Number(r.amount) || '', String(r.note || ''), car.name]);
  });
  out.sort((a, b) => a[0] - b[0]);
  appendRows_(sheet_(SHEET_MAINT), out);
  return { imported: out.length, skipped, dash: getDashboard_(car.name) };
}
