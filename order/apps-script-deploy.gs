/*************************************************
 * 旺寶鹹酥雞｜客人預訂點餐 後端（Google Apps Script）
 * 資料庫：這支程式綁定的 Google 試算表，分頁 orders / config
 * 部署方式見同資料夾 README.md
 *************************************************/

// ★ 部署時改成一組只有老闆知道的字串（管理者動作要用它核對身分）
const OWNER_KEY = "OWNER_KEY_PLACEHOLDER";

const TZ = "Asia/Taipei";
const SHOP_PHONE = "0925-068-086";

// 店休日預設值（config 分頁沒有資料時用這個，並寫回 config）
const DEFAULT_CLOSED_DATES = ["2027-01-08", "2027-01-09", "2027-01-10", "2027-01-23", "2027-01-24"];

// 後端菜單（驗算用，不信任前端傳來的價錢）
const MENU = {
  "雞排": 75, "鹹酥雞": 60, "紅燒肉": 40, "脆皮肥腸": 120, "雞脖子": 15,
  "雞胗": 25, "雞屁股": 30, "雞心": 30, "雞皮": 25, "甜不辣": 35,
  "米血": 30, "米腸": 25, "魚板": 25, "柳葉魚": 40, "芋頭粿": 25,
  "甜芋籤": 25, "百頁豆腐": 20, "雞蛋豆腐": 70, "台式蘿蔔糕": 25, "港式蘿蔔糕": 20,
  "貢丸": 30, "花枝丸": 30, "雞塊": 40, "豆干": 20, "豆皮": 40,
  "皮蛋": 45, "銀絲卷": 25, "湯圓": 30, "薯餅": 15, "地瓜": 30,
  "小熱狗": 20, "薯條": 30, "脆薯": 40, "杏鮑菇": 30, "青花椰": 30,
  "青椒": 30, "四季豆": 30, "小黃瓜": 40, "玉米筍": 40,
  "雞腿(蔥)肉串": 40, "三層肉串": 40
};
const SKEWER_NAMES = ["雞腿(蔥)肉串", "三層肉串"];
const SPICES = ["不辣", "小辣", "中辣", "大辣"];

// ---------- 小工具 ----------
function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function pad(n) { return String(n).padStart(2, "0"); }
function nowTaipeiStr() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm:ss"); }
function todayTaipeiStr() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd"); }
function parseDateParts(ds) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(ds || ""));
  if (!m) return null;
  return { y: Number(m[1]), mo: Number(m[2]), d: Number(m[3]) };
}
function weekdayOf(ds) { // 0=日 1=一 ... 6=六（用 UTC 算，不受伺服器時區影響）
  const p = parseDateParts(ds); if (!p) return -1;
  return new Date(Date.UTC(p.y, p.mo - 1, p.d)).getUTCDay();
}
function dayDiff(fromDs, toDs) {
  const a = parseDateParts(fromDs), b = parseDateParts(toDs);
  if (!a || !b) return NaN;
  return Math.round((Date.UTC(b.y, b.mo - 1, b.d) - Date.UTC(a.y, a.mo - 1, a.d)) / 86400000);
}
function timeToMin(t) {
  const m = /^(\d{2}):(\d{2})$/.exec(String(t || ""));
  if (!m) return NaN;
  return Number(m[1]) * 60 + Number(m[2]);
}
function minToTime(min) { return pad(Math.floor(min / 60)) + ":" + pad(min % 60); }

// 肉串混搭最便宜計價（與前端同一個算法）
function skewerCost(n) {
  const dp = [0];
  for (let i = 1; i <= n; i++) {
    let best = dp[i - 1] + 40;
    if (i >= 3) best = Math.min(best, dp[i - 3] + 110);
    if (i >= 4) best = Math.min(best, dp[i - 4] + 150);
    if (i >= 7) best = Math.min(best, dp[i - 7] + 260);
    dp[i] = best;
  }
  return dp[n];
}
// 後端驗算總金額；items 不合法回傳 null
function computeTotal(items) {
  if (!Array.isArray(items) || !items.length) return null;
  let total = 0, skewers = 0;
  for (const it of items) {
    const name = String(it && it.name || "");
    const q = Number(it && it.qty);
    if (!(name in MENU)) return null;
    if (!Number.isInteger(q) || q < 1 || q > 99) return null;
    if (SKEWER_NAMES.indexOf(name) >= 0) skewers += q;
    else total += MENU[name] * q;
  }
  return total + skewerCost(skewers);
}

// ---------- 試算表 ----------
function getSheet(name, headers) {
  const ss = SpreadsheetApp.openById("1XA4_HzDTa02q_MaP0N8BKw8RAK1Uyn2ya5TmwGMb7wc");
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers) sh.appendRow(headers);
  }
  return sh;
}
function ordersSheet() {
  return getSheet("orders", ["code", "name", "phone", "date", "time", "items", "spice", "total", "status", "transferred", "createdAt", "cancelledAt", "note"]);
}
function getClosedDates() {
  const sh = getSheet("config", ["key", "value"]);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === "closedDates") {
      try { const v = JSON.parse(rows[i][1]); if (Array.isArray(v)) return v; } catch (e) {}
      return DEFAULT_CLOSED_DATES.slice();
    }
  }
  sh.appendRow(["closedDates", JSON.stringify(DEFAULT_CLOSED_DATES)]);
  return DEFAULT_CLOSED_DATES.slice();
}
function setClosedDatesStore(list) {
  const sh = getSheet("config", ["key", "value"]);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === "closedDates") { sh.getRange(i + 1, 2).setValue(JSON.stringify(list)); return; }
  }
  sh.appendRow(["closedDates", JSON.stringify(list)]);
}
// 黑名單（店主 2026-12-30 要求加）：存在 config 分頁 blacklist 列
function getBlacklist() {
  const sh = getSheet("config", ["key", "value"]);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === "blacklist") {
      try { const v = JSON.parse(rows[i][1]); if (Array.isArray(v)) return v.map(String); } catch (e) {}
      return [];
    }
  }
  return [];
}
function setBlacklistStore(list) {
  const sh = getSheet("config", ["key", "value"]);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === "blacklist") { sh.getRange(i + 1, 2).setValue(JSON.stringify(list)); return; }
  }
  sh.appendRow(["blacklist", JSON.stringify(list)]);
}
// 讀全部訂單（含列號），status: active / cancelled
function readOrders() {
  const sh = ordersSheet();
  const rows = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    let items = [];
    try { items = JSON.parse(r[5]); } catch (e) {}
    let ph = String(r[2]);
    if (/^9\d{8}$/.test(ph)) ph = "0" + ph;
    const dv = r[3] instanceof Date ? Utilities.formatDate(r[3], TZ, "yyyy-MM-dd") : String(r[3]);
    const tv = r[4] instanceof Date ? Utilities.formatDate(r[4], TZ, "HH:mm") : String(r[4]).slice(0, 5);
    const cav = r[10] instanceof Date ? Utilities.formatDate(r[10], TZ, "yyyy-MM-dd HH:mm:ss") : String(r[10] || "");
    const cbv = r[11] instanceof Date ? Utilities.formatDate(r[11], TZ, "yyyy-MM-dd HH:mm:ss") : String(r[11] || "");
    out.push({
      row: i + 1,
      code: String(r[0]), name: String(r[1]), phone: ph,
      date: dv, time: tv, items: items,
      spice: String(r[6] || "不辣"), total: Number(r[7] || 0),
      status: String(r[8] || "active"),
      transferred: r[9] === true || String(r[9]).toUpperCase() === "TRUE",
      createdAt: cav, cancelledAt: cbv, note: String(r[12] || "")
    });
  }
  return out;
}
function publicOrder(o) {
  return { code: o.code, name: o.name, phone: o.phone, date: o.date, time: o.time, items: o.items, spice: o.spice, total: o.total, note: o.note || "" };
}
// 取消期限：現在（台北）要早於取餐日 15:00
function canCancelNow(o) {
  return nowTaipeiStr() < (o.date + " 15:00:00");
}

// ---------- 入口 ----------
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || "";
  if (action === "getConfig") {
    return jsonOut({ ok: true, closedDates: getClosedDates(), menu: MENU });
  }
  if (action === "getBookedTimes") {
    const date = (e && e.parameter && e.parameter.date) || "";
    const times = readOrders().filter(o => o.status === "active" && o.date === date).map(o => o.time);
    return jsonOut({ ok: true, date: date, times: times });
  }
  return jsonOut({ ok: false, error: "unknown action" });
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return jsonOut({ ok: false, error: "bad json" }); }
  const action = body.action || "";
  try {
    switch (action) {
      case "submitOrder": return jsonOut(submitOrder(body));
      case "pingView": return jsonOut(pingView(body));
      case "lookupOrder": return jsonOut(lookupOrder(body));
      case "cancelOrder": return jsonOut(cancelOrder(body));
      case "listPendingOrders":
      case "markTransferred":
      case "listCancellations":
      case "setClosedDates":
      case "addExternalBooking":
      case "removeExternalBooking":
      case "addToBlacklist":
      case "removeFromBlacklist":
      case "listBlacklist":
      case "getViewStats": {
        if (!body.ownerKey || body.ownerKey !== OWNER_KEY) return jsonOut({ ok: false, error: "unauthorized" });
        if (action === "listPendingOrders") return jsonOut(listPendingOrders());
        if (action === "markTransferred") return jsonOut(markTransferred(body));
        if (action === "listCancellations") return jsonOut(listCancellations());
        if (action === "addExternalBooking") return jsonOut(addExternalBooking(body));
        if (action === "removeExternalBooking") return jsonOut(removeExternalBooking(body));
        if (action === "addToBlacklist") return jsonOut(addToBlacklist(body));
        if (action === "removeFromBlacklist") return jsonOut(removeFromBlacklist(body));
        if (action === "listBlacklist") return jsonOut({ ok: true, blacklist: getBlacklist() });
        if (action === "getViewStats") return jsonOut(getViewStats());
        return jsonOut(setClosedDatesAction(body));
      }
      default: return jsonOut({ ok: false, error: "unknown action" });
    }
  } catch (err) {
    return jsonOut({ ok: false, error: "server error: " + err.message });
  }
}

// ---------- 客人動作 ----------
function submitOrder(b) {
  // 防機器人：隱藏欄位有值就是機器人（驗證問題已依店主 2026-12-30 要求移除）
  if (b.website) return { ok: false, error: "送出失敗，請再試一次" };
  const name = String(b.name || "").trim();
  const phone = String(b.phone || "").trim();
  const date = String(b.date || ""), time = String(b.time || "");
  const spice = SPICES.indexOf(String(b.spice || "")) >= 0 ? String(b.spice) : "不辣";
  const note = String(b.note || "").trim();
  if (note.length > 20) return { ok: false, error: "備註最多 20 個字" };
  if (!/^.{1,4}(先生|小姐)$/.test(name)) return { ok: false, error: "請填寫姓氏並選擇先生或小姐" };
  if (!/^09\d{8}$/.test(phone)) return { ok: false, error: "手機號碼格式不對，要 09 開頭共 10 碼" };
  if (getBlacklist().indexOf(phone) >= 0) return { ok: false, error: "這個電話號碼目前無法線上預訂，請直接來電 " + SHOP_PHONE + " 訂購，謝謝" };

  // 日期：7 天內、非禮拜日、非店休日（店主 2026-12-30 改 7 天：休假太臨時，訂太遠怕撞休）
  // 2027-01-01 起開放當日預訂，當天單最晚當天 15:00 前（店主 2026-12-31 交代：跨年當天不接單，改版明天才生效）
  const todayStr = todayTaipeiStr();
  const diff = dayDiff(todayStr, date);
  if (date >= "2027-01-01") {
    if (!Number.isFinite(diff) || diff < 0 || diff > 7) return { ok: false, error: "只接受今天起 7 天內的預訂" };
    if (diff === 0) {
      const ntp = nowTaipeiStr();
      const nowMin = Number(ntp.slice(11, 13)) * 60 + Number(ntp.slice(14, 16));
      if (nowMin >= 15 * 60) return { ok: false, error: "今天的預訂已截止（最晚下午 3 點前），請改訂明天或來電 " + SHOP_PHONE + "，謝謝" };
    }
  } else if (!Number.isFinite(diff) || diff < 1 || diff > 7) {
    return { ok: false, error: "只接受明天起 7 天內的預訂，不接受當天點餐" };
  }
  if (weekdayOf(date) === 0) return { ok: false, error: "禮拜日店休，請改選其他日期" };
  if (getClosedDates().indexOf(date) >= 0) return { ok: false, error: "這天店休，請改選其他日期" };

  // 時間：17:10–22:30（店主交代：17:00 做不出來、22:30 之後已收攤）
  const tmin = timeToMin(time);
  if (!Number.isFinite(tmin) || tmin < 17 * 60 + 10 || tmin > 22 * 60 + 30 || tmin % 5 !== 0) return { ok: false, error: "取餐時間只能選 17:10–22:30" };

  // 價錢：後端驗算
  const total = computeTotal(b.items);
  if (total === null) return { ok: false, error: "餐點內容有問題，請重新選一次" };
  const items = b.items.map(it => ({ name: String(it.name), qty: Number(it.qty), unitPrice: MENU[String(it.name)] }));

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const orders = readOrders();
    const sameDay = orders.filter(o => o.status === "active" && o.date === date);
    // 同手機同日最多 3 張（取消的不算）
    if (sameDay.filter(o => o.phone === phone).length >= 3) {
      return { ok: false, error: "這個手機號碼今天已經訂了 3 張，超過上限了" };
    }
    // 與既有訂單前後 10 分鐘內都不能選（例：17:30 被訂，17:20–17:40 都不行）
    const clash = sameDay.some(o => { const diff = tmin - timeToMin(o.time); return diff >= -15 && diff <= 10; });
    if (clash) {
      return { ok: false, error: "這個時間跟其他訂單太近了（15 分鐘內），請改選建議時間", suggestions: findSuggestions(sameDay, tmin) };
    }
    // 隨機六碼編號（不重複）
    const used = {};
    orders.forEach(o => used[o.code] = true);
    let code = "";
    do { code = String(100000 + Math.floor(Math.random() * 900000)); } while (used[code]);
    const osh = ordersSheet();
    osh.appendRow([code, name, phone, date, time, JSON.stringify(items), spice, total, "active", false, nowTaipeiStr(), "", note]);
    const lastRow = osh.getLastRow();
    osh.getRange(lastRow, 3, 1, 3).setNumberFormat("@");
    osh.getRange(lastRow, 3).setValue(phone);
    osh.getRange(lastRow, 4).setValue(date);
    osh.getRange(lastRow, 5).setValue(time);
    return { ok: true, code: code, total: total };
  } finally {
    lock.releaseLock();
  }
}
function findSuggestions(sameDay, tmin) {
  const taken = sameDay.map(o => timeToMin(o.time));
  const okSlot = m => m >= 17 * 60 + 10 && m <= 22 * 60 + 30 && taken.every(t => (m - t > 10) || (m - t < -15));
  const out = [];
  for (let d = 5; d <= 360; d += 5) { if (okSlot(tmin - d)) { out.push(minToTime(tmin - d)); break; } }
  for (let d = 5; d <= 360; d += 5) { if (okSlot(tmin + d)) { out.push(minToTime(tmin + d)); break; } }
  return out;
}
function findOrder(code, phone) {
  code = String(code || ""); phone = String(phone || "");
  return readOrders().filter(o => o.code === code && o.phone === phone)[0] || null;
}
function lookupOrder(b) {
  const o = findOrder(b.code, b.phone);
  if (!o || o.status !== "active") return { ok: false, error: "資料不正確或查無此訂單" };
  const out = publicOrder(o);
  out.canCancel = canCancelNow(o);
  return { ok: true, order: out };
}
function cancelOrder(b) {
  const o = findOrder(b.code, b.phone);
  if (!o || o.status !== "active") return { ok: false, error: "資料不正確或查無此訂單" };
  if (!canCancelNow(o)) return { ok: false, error: "已超過線上取消時間，請直接打電話到店裡取消：" + SHOP_PHONE };
  const sh = ordersSheet();
  sh.getRange(o.row, 9).setValue("cancelled");
  sh.getRange(o.row, 12).setValue(nowTaipeiStr());
  return { ok: true };
}

// ---------- 管理者動作（要 ownerKey） ----------
function listPendingOrders() {
  const list = readOrders()
    .filter(o => o.status === "active" && !o.transferred)
    .map(publicOrder);
  return { ok: true, orders: list };
}
function markTransferred(b) {
  const code = String(b.code || "");
  const o = readOrders().filter(x => x.code === code)[0];
  if (!o) return { ok: false, error: "找不到這張訂單" };
  if (o.transferred) return { ok: true, alreadyTransferred: true };
  ordersSheet().getRange(o.row, 10).setValue(true);
  return { ok: true };
}
function listCancellations() {
  const list = readOrders()
    .filter(o => o.status === "cancelled")
    .map(o => { const p = publicOrder(o); p.cancelledAt = o.cancelledAt; p.wasTransferred = o.transferred; return p; });
  return { ok: true, orders: list };
}
function setClosedDatesAction(b) {
  const list = b.closedDates;
  if (!Array.isArray(list) || list.some(ds => !parseDateParts(ds))) {
    return { ok: false, error: "closedDates 格式不對，要 YYYY-MM-DD 陣列" };
  }
  setClosedDatesStore(list);
  return { ok: true, closedDates: list };
}

function addToBlacklist(b) {
  const phone = String(b.phone || "").trim();
  if (!/^09\d{8}$/.test(phone)) return { ok: false, error: "電話格式不對" };
  const list = getBlacklist();
  if (list.indexOf(phone) < 0) { list.push(phone); setBlacklistStore(list); }
  return { ok: true, blacklist: list };
}
function removeFromBlacklist(b) {
  const phone = String(b.phone || "").trim();
  const list = getBlacklist().filter(p => p !== phone);
  setBlacklistStore(list);
  return { ok: true, blacklist: list };
}

function addExternalBooking(b) {
  const date = String(b.date || ""), time = String(b.time || "");
  if (!parseDateParts(date)) return { ok: false, error: "date 格式不對" };
  if (!Number.isFinite(timeToMin(time))) return { ok: false, error: "time 格式不對" };
  const label = String(b.label || "店內預訂");
  const dup = readOrders().filter(o => o.status === "active" && o.date === date && o.time === time && o.code.indexOf("EXT-") === 0)[0];
  if (dup) return { ok: true, alreadyExists: true };
  const code = "EXT-" + date.replace(/-/g, "") + "-" + time.replace(":", "");
  const osh = ordersSheet();
  osh.appendRow([code, label, "0000000000", date, time, "[]", "不辣", 0, "active", true, nowTaipeiStr(), ""]);
  const lastRow = osh.getLastRow();
  osh.getRange(lastRow, 3, 1, 3).setNumberFormat("@");
  osh.getRange(lastRow, 3).setValue("0000000000");
  osh.getRange(lastRow, 4).setValue(date);
  osh.getRange(lastRow, 5).setValue(time);
  return { ok: true, code: code };
}
function removeExternalBooking(b) {
  const date = String(b.date || ""), time = String(b.time || "");
  const o = readOrders().filter(x => x.status === "active" && x.date === date && x.time === time && x.code.indexOf("EXT-") === 0)[0];
  if (!o) return { ok: false, error: "找不到這筆外部預訂" };
  ordersSheet().deleteRow(o.row);
  return { ok: true };
}

// ---------- 訪客紀錄（客人頁面打開時回報，用來統計不重複訪客數） ----------
function pingView(b) {
  const vid = String(b && b.vid || "");
  if (!/^v-[a-z0-9-]{6,40}$/i.test(vid) && !/^test-[a-z0-9-]{3,40}$/i.test(vid)) return { ok: false };
  const sh = getSheet("views", ["time", "vid", "date"]);
  sh.appendRow([nowTaipeiStr(), vid, todayTaipeiStr()]);
  return { ok: true };
}
function getViewStats() {
  const sh = getSheet("views", ["time", "vid", "date"]);
  const rows = sh.getDataRange().getValues();
  const today = todayTaipeiStr();
  const firstSeen = {};
  for (let i = 1; i < rows.length; i++) {
    const vid = String(rows[i][1] || "");
    if (!vid || vid.indexOf("test-") === 0) continue;
    const d = rows[i][2] instanceof Date ? Utilities.formatDate(rows[i][2], TZ, "yyyy-MM-dd") : String(rows[i][2] || "");
    if (!(vid in firstSeen) || d < firstSeen[vid]) firstSeen[vid] = d;
  }
  let totalUnique = 0, newToday = 0;
  for (const vid in firstSeen) {
    totalUnique++;
    if (firstSeen[vid] === today) newToday++;
  }
  return { ok: true, totalUnique: totalUnique, newToday: newToday, date: today };
}
