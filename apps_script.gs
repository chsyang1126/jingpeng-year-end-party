/**
 * 敬鵬工業 2026 尾牙 報到／中獎查詢 後端 v3
 * 變更：
 *  - 報到只驗證工號（不再驗證生日）
 *  - 報到需同時輸入工號與部門代號，兩者須對應同一位員工
 *  - 報到限活動當天 16:00 – 19:00（Asia/Taipei）
 *  - 員工名單分頁名稱容錯：敬鵬尾牙_員工名單 或 員工名單
 *  - 中獎名單若在另一份試算表「敬鵬尾牙_中獎名單」也能讀取
 *  - 回傳加上 部門（dept）、部門代號（deptCode）
 *  - 移除年資（years），系統簡化為報到＋中獎查詢
 *  - 後台可上傳中獎名單（uploadPrizes，需管理密碼）
 *  - 回傳加上 課別（section）；部門／部門代號與報到驗證維持不變
 *  - 後台 getAdminData 回傳中獎名單（含空白工號名額，並對照員工姓名／部門／課別／部門代號）
 *  - 後台可匯入參加名單（uploadEmployees，需管理密碼；覆寫員工名單並保留既有報到狀態）
 *
 * 員工名單欄位：A 工號｜B 姓名｜C 生日｜D 年資｜E 已報到｜F 報到時間｜G 部門｜H 部門代號｜I 課別
 * 中獎名單欄位：A 工號｜B 獎項名稱｜C 備註
 */

const EMP_SHEET_NAMES = ["敬鵬尾牙_員工名單", "員工名單"];
const PRIZE_SHEET_NAMES = ["敬鵬尾牙_中獎名單", "中獎名單"];
const PRIZE_SPREADSHEET_ID = "1tRvfetEbcx5Bi0-ChDJ2h5s5JP7acgKMpv8LfcLoGaw";

// 後台（admin.html）管理密碼，可自行修改；修改後記得同步告知後台使用者
const ADMIN_KEY = "1126";

// 報到時間限制開關：測試期間設為 false；正式活動改為 true（開放時段 16:00–19:00 台灣時間）
const CHECKIN_TIME_LIMIT = false;

const COL_ID = 0;        // A 工號
const COL_NAME = 1;      // B 姓名
const COL_BIRTHDAY = 2;  // C 生日
const COL_YEARS = 3;     // D 年資
const COL_CHECKED = 4;   // E 已報到
const COL_TIME = 5;      // F 報到時間
const COL_DEPT = 6;      // G 部門
const COL_DEPT_CODE = 7; // H 部門代號
const COL_SECTION = 8;   // I 課別
const EMP_COL_COUNT = 9; // A–I
const STATS_CACHE_KEY = "jp_party_stats_v1";
const STATS_CACHE_SECONDS = 10;

const BUSY_MSG = "系統忙碌，請稍後再試";
const CHECKIN_FAIL_MSG = "報到失敗，請稍後再試";
const GENERIC_FAIL_MSG = "系統發生錯誤，請稍後再試";

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = p.action;
    const empId = normalizeId(p.empId);

    if (action === "checkin") return checkIn(empId, normalizeDeptCode(p.deptCode));
    if (action === "query") return queryPrize(empId);
    if (action === "stats") return getStats();
    if (action === "admin") return getAdminData(p.key);
    if (action === "checkStatus") return checkStatus(empId);
    return json({error: "invalid action"});
  } catch (err) {
    return json({success: false, retry: true, message: GENERIC_FAIL_MSG});
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = body && body.action;
    if (action === "uploadPrizes") return uploadPrizes(body);
    if (action === "uploadEmployees") return uploadEmployees(body);
    return json({success: false, message: "invalid action"});
  } catch (err) {
    return json({success: false, message: "無法解析上傳資料"});
  }
}

// 全形英數／符號轉半形，避免手機輸入法打出 Ａ２０９４ 這類字元
function toHalfWidth(v) {
  return String(v == null ? "" : v).replace(/[\uFF01-\uFF5E]/g, function (ch) {
    return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
  }).replace(/\u3000/g, " ");
}

function stripInvisible(v) {
  return String(v == null ? "" : v)
    .replace(/^\uFEFF/, "")
    .replace(/[\u200B-\u200D\u2060\uFEFF]/g, "")
    .replace(/\u00A0/g, " ");
}

// 工號：全形轉半形、去除不可見字元與所有空白、轉大寫。絕不補零。
function normalizeId(v) {
  return stripInvisible(toHalfWidth(v)).toUpperCase().replace(/\s+/g, "");
}

// 部門代號：全形轉半形、去空白、轉大寫（不分大小寫比對）
function normalizeDeptCode(v) {
  return stripInvisible(toHalfWidth(v)).toUpperCase().replace(/\s+/g, "");
}

function busyJson() {
  return json({success: false, retry: true, message: BUSY_MSG});
}

// 以 tryLock 取代 waitLock：逾時回傳 JSON，避免 Apps Script 丟例外變成 HTML 錯誤頁
function withScriptLock(timeoutMs, fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(timeoutMs)) return busyJson();
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// 先寫入新資料再清掉多餘舊列，避免 clearContents 後寫入失敗造成整張表被清空
function replaceSheetValues(sheet, values, colCount) {
  const rows = values.length;
  sheet.getRange(1, 1, rows, colCount).setValues(values);
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), colCount);
  if (lastRow > rows) {
    sheet.getRange(rows + 1, 1, lastRow - rows, lastCol).clearContent();
  }
}

function getEmpSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (let i = 0; i < EMP_SHEET_NAMES.length; i++) {
    const s = ss.getSheetByName(EMP_SHEET_NAMES[i]);
    if (s) return s;
  }
  return null;
}

// 先找目前試算表內的中獎名單分頁；沒有的話改開另一份「敬鵬尾牙_中獎名單」試算表
function getPrizeSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (let i = 0; i < PRIZE_SHEET_NAMES.length; i++) {
    const s = ss.getSheetByName(PRIZE_SHEET_NAMES[i]);
    if (s) return s;
  }
  try {
    const ext = SpreadsheetApp.openById(PRIZE_SPREADSHEET_ID);
    for (let j = 0; j < PRIZE_SHEET_NAMES.length; j++) {
      const s2 = ext.getSheetByName(PRIZE_SHEET_NAMES[j]);
      if (s2) return s2;
    }
    const sheets = ext.getSheets();
    return sheets.length ? sheets[0] : null;
  } catch (err) {
    return null;
  }
}

function isChecked(v) {
  return String(v == null ? "" : v).trim() === "已報到" || v === true;
}

// I 欄課別：空白或缺少時回傳空字串
function empSection(row) {
  if (!row || row.length <= COL_SECTION) return "";
  const v = row[COL_SECTION];
  return v == null ? "" : String(v).trim();
}

// 檢查是否在報到時間內（當天 16:00 – 19:00 台灣時間）
function isWithinCheckinTime() {
  if (!CHECKIN_TIME_LIMIT) return true;
  const now = new Date();
  const tz = "Asia/Taipei";
  const hour = parseInt(Utilities.formatDate(now, tz, "H"), 10);
  // 16:00 起至 19:00 前（含 18:59）
  return hour >= 16 && hour < 19;
}

function findEmpRow(data, empId) {
  for (let i = 1; i < data.length; i++) {
    if (normalizeId(data[i][COL_ID]) === empId) return i;
  }
  return -1;
}

// 只讀工號欄找列號，找到後再讀該列 A–I，縮短報到鎖持有時間。
// 仍走 normalizeId，全形／空白／大小寫規則不變，且不補零。
function findEmpSheetRow(sheet, empId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, COL_ID + 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (normalizeId(ids[i][0]) === empId) return i + 2;
  }
  return -1;
}

function readEmpRowValues(sheet, sheetRow) {
  return sheet.getRange(sheetRow, 1, 1, EMP_COL_COUNT).getValues()[0];
}

function readStatsCache() {
  try {
    const hit = CacheService.getScriptCache().get(STATS_CACHE_KEY);
    return hit ? JSON.parse(hit) : null;
  } catch (err) {
    return null;
  }
}

function writeStatsCache(payload) {
  try {
    CacheService.getScriptCache().put(STATS_CACHE_KEY, JSON.stringify(payload), STATS_CACHE_SECONDS);
  } catch (err) {}
}

function invalidateStatsCache() {
  try {
    CacheService.getScriptCache().remove(STATS_CACHE_KEY);
  } catch (err) {}
}

function checkIn(empId, deptCode) {
  if (!isWithinCheckinTime()) {
    return json({
      success: false,
      message: "目前非報到時間（開放時段：當天 16:00 – 19:00）"
    });
  }
  if (!empId) return json({success: false, message: "請輸入工號"});
  if (!deptCode) return json({success: false, message: "請輸入部門代號"});

  return withScriptLock(30000, function () {
    try {
      const sheet = getEmpSheet();
      if (!sheet) return json({success: false, message: "找不到工作表：員工名單"});

      const sheetRow = findEmpSheetRow(sheet, empId);
      if (sheetRow < 0) return json({success: false, field: "empId", message: "工號錯誤：查無此工號，請確認後再試"});

      const row = readEmpRowValues(sheet, sheetRow);
      // 工號與部門代號必須對應同一列，且須在回覆報到狀態之前檢查
      if (normalizeDeptCode(row[COL_DEPT_CODE]) !== deptCode) {
        return json({success: false, field: "deptCode", message: "部門代號錯誤：與此工號不符，請確認後再試"});
      }

      const info = {
        empId: normalizeId(row[COL_ID]),
        name: row[COL_NAME],
        dept: row[COL_DEPT] || "",
        deptCode: row[COL_DEPT_CODE] == null ? "" : String(row[COL_DEPT_CODE]),
        section: empSection(row)
      };

      if (isChecked(row[COL_CHECKED])) {
        return json(Object.assign({success: true, already: true}, info));
      }

      sheet.getRange(sheetRow, COL_CHECKED + 1).setValue("已報到");
      sheet.getRange(sheetRow, COL_TIME + 1).setValue(new Date());
      SpreadsheetApp.flush();
      invalidateStatsCache();

      return json(Object.assign({success: true, message: "報到成功"}, info));
    } catch (err) {
      return json({success: false, retry: true, message: CHECKIN_FAIL_MSG});
    }
  });
}

function queryPrize(empId) {
  if (!empId) return json({success: false, message: "請輸入工號"});

  const empSheet = getEmpSheet();
  if (!empSheet) return json({success: false, message: "找不到員工名單"});

  const sheetRow = findEmpSheetRow(empSheet, empId);
  if (sheetRow < 0) return json({success: false, message: "查無此工號"});

  const empRow = readEmpRowValues(empSheet, sheetRow);
  const name = empRow[COL_NAME];
  const dept = empRow[COL_DEPT] || "";
  const deptCode = empRow[COL_DEPT_CODE] == null ? "" : String(empRow[COL_DEPT_CODE]);
  const section = empSection(empRow);

  const prizes = [];
  const prizeSheet = getPrizeSheet();
  if (prizeSheet) {
    const prizeData = prizeSheet.getDataRange().getValues();
    // 依標題找欄位，找不到就用預設 A 工號、B 獎項名稱、C 備註
    const header = prizeData.length ? prizeData[0].map(function (h) { return String(h || "").trim(); }) : [];
    let cId = header.indexOf("工號");
    let cName = header.indexOf("獎項名稱");
    let cNote = header.indexOf("備註");
    if (cId < 0) cId = 0;
    if (cName < 0) cName = 1;
    if (cNote < 0) cNote = 2;

    for (let r = 1; r < prizeData.length; r++) {
      if (normalizeId(prizeData[r][cId]) === empId) {
        prizes.push({
          name: prizeData[r][cName] || "",
          note: prizeData[r][cNote] || ""
        });
      }
    }
  }

  return json({success: true, name, dept, deptCode, section, prizes});
}

function getStats() {
  const cached = readStatsCache();
  if (cached && cached.total != null && cached.checked != null && cached.rate != null) {
    return json(cached);
  }

  const sheet = getEmpSheet();
  if (!sheet) return json({total: 0, checked: 0, rate: 0});

  const lastRow = sheet.getLastRow();
  let total = 0;
  let checked = 0;
  if (lastRow >= 2) {
    const ids = sheet.getRange(2, COL_ID + 1, lastRow - 1, 1).getValues();
    const flags = sheet.getRange(2, COL_CHECKED + 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (!normalizeId(ids[i][0])) continue; // 略過空白列
      total++;
      if (isChecked(flags[i][0])) checked++;
    }
  }

  const payload = {
    total: total,
    checked: checked,
    rate: total ? Math.round(checked / total * 1000) / 10 : 0
  };
  writeStatsCache(payload);
  return json(payload);
}

function prizeSheetColumns(prizeData) {
  const header = prizeData.length ? prizeData[0].map(function (h) { return String(h || "").trim(); }) : [];
  let cId = header.indexOf("工號");
  let cName = header.indexOf("獎項名稱");
  let cNote = header.indexOf("備註");
  if (cId < 0) cId = 0;
  if (cName < 0) cName = 1;
  if (cNote < 0) cNote = 2;
  return {cId: cId, cName: cName, cNote: cNote};
}

// 後台：依中獎名單列順序回傳全部獎項（含空白工號名額），並對照員工資料
function getAdminPrizes(empLookup) {
  const prizes = [];
  const prizeSheet = getPrizeSheet();
  if (!prizeSheet) return prizes;

  const prizeData = prizeSheet.getDataRange().getValues();
  if (!prizeData.length) return prizes;

  const cols = prizeSheetColumns(prizeData);
  for (let r = 1; r < prizeData.length; r++) {
    const empId = normalizeId(prizeData[r][cols.cId]);
    const prize = prizeCellText(prizeData[r][cols.cName]);
    const note = prizeCellText(prizeData[r][cols.cNote]);
    if (!empId && !prize && !note) continue;

    const emp = empId && empLookup[empId] ? empLookup[empId] : null;
    prizes.push({
      empId: empId,
      prize: prize,
      note: note,
      name: emp ? emp.name : "",
      dept: emp ? emp.dept : "",
      section: emp ? emp.section : "",
      deptCode: emp ? emp.deptCode : ""
    });
  }
  return prizes;
}

// 後台：回傳全部員工的報到狀況與統計
function getAdminData(key) {
  if (String(key == null ? "" : key).trim() !== ADMIN_KEY) {
    return json({success: false, message: "管理密碼錯誤"});
  }

  const sheet = getEmpSheet();
  if (!sheet) return json({success: false, message: "找不到員工名單"});

  const tz = "Asia/Taipei";
  const data = sheet.getDataRange().getValues();
  const employees = [];
  const empLookup = {};
  let checked = 0;

  for (let i = 1; i < data.length; i++) {
    const id = normalizeId(data[i][COL_ID]);
    if (!id) continue; // 略過空白列
    const done = isChecked(data[i][COL_CHECKED]);
    if (done) checked++;

    let t = data[i][COL_TIME];
    let timeStr = "";
    if (t instanceof Date && !isNaN(t.getTime())) {
      timeStr = Utilities.formatDate(t, tz, "yyyy/MM/dd HH:mm:ss");
    } else if (t !== "" && t != null) {
      const d = new Date(t);
      timeStr = isNaN(d.getTime()) ? String(t) : Utilities.formatDate(d, tz, "yyyy/MM/dd HH:mm:ss");
    }

    const rec = {
      empId: id,
      name: data[i][COL_NAME] == null ? "" : String(data[i][COL_NAME]),
      dept: data[i][COL_DEPT] == null ? "" : String(data[i][COL_DEPT]),
      deptCode: data[i][COL_DEPT_CODE] == null ? "" : String(data[i][COL_DEPT_CODE]),
      section: empSection(data[i]),
      checked: done,
      checkinTime: timeStr
    };
    employees.push(rec);
    empLookup[id] = rec;
  }

  const total = employees.length;
  return json({
    success: true,
    generatedAt: Utilities.formatDate(new Date(), tz, "yyyy/MM/dd HH:mm:ss"),
    summary: {
      total: total,
      checked: checked,
      unchecked: total - checked,
      rate: total ? Math.round(checked / total * 1000) / 10 : 0
    },
    employees: employees,
    prizes: getAdminPrizes(empLookup)
  });
}

// 查詢報到狀況（唯讀，不會寫入任何資料）
function checkStatus(empId) {
  if (!empId) return json({success: false, message: "請輸入工號"});

  const sheet = getEmpSheet();
  if (!sheet) return json({success: false, message: "找不到員工名單"});

  const sheetRow = findEmpSheetRow(sheet, empId);
  if (sheetRow < 0) return json({success: false, field: "empId", message: "工號錯誤：查無此工號，請確認後再試"});

  const row = readEmpRowValues(sheet, sheetRow);
  const tz = "Asia/Taipei";
  let t = row[COL_TIME];
  let timeStr = "";
  if (t instanceof Date && !isNaN(t.getTime())) {
    timeStr = Utilities.formatDate(t, tz, "yyyy/MM/dd HH:mm:ss");
  } else if (t !== "" && t != null) {
    const d = new Date(t);
    timeStr = isNaN(d.getTime()) ? String(t) : Utilities.formatDate(d, tz, "yyyy/MM/dd HH:mm:ss");
  }

  return json({
    success: true,
    empId: normalizeId(row[COL_ID]),
    name: row[COL_NAME] == null ? "" : String(row[COL_NAME]),
    dept: row[COL_DEPT] == null ? "" : String(row[COL_DEPT]),
    deptCode: row[COL_DEPT_CODE] == null ? "" : String(row[COL_DEPT_CODE]),
    section: empSection(row),
    checked: isChecked(row[COL_CHECKED]),
    checkTime: timeStr
  });
}

function prizeCellText(v) {
  if (v == null) return "";
  if (typeof v === "number" && isFinite(v)) {
    if (Math.abs(v - Math.round(v)) < 1e-9) return String(Math.round(v));
    return String(v);
  }
  return String(v).trim();
}

function normalizePrizeRow(row) {
  let id = "";
  let name = "";
  let note = "";
  if (Array.isArray(row)) {
    id = row[0];
    name = row[1];
    note = row[2];
  } else if (row && typeof row === "object") {
    id = row.empId != null ? row.empId : row["工號"];
    name = row.prizeName != null ? row.prizeName : row["獎項名稱"];
    note = row.note != null ? row.note : row["備註"];
  }
  return [prizeCellText(id), prizeCellText(name), prizeCellText(note)];
}

// 後台：覆寫中獎名單（需管理密碼）
function uploadPrizes(body) {
  const key = body && body.key;
  if (String(key == null ? "" : key).trim() !== ADMIN_KEY) {
    return json({success: false, message: "管理密碼錯誤"});
  }

  const rowsIn = body && body.rows;
  if (!Array.isArray(rowsIn) || !rowsIn.length) {
    return json({success: false, message: "缺少中獎名單資料"});
  }
  if (rowsIn.length > 5000) {
    return json({success: false, message: "中獎名單筆數過多"});
  }

  return withScriptLock(30000, function () {
    try {
      const sheet = getPrizeSheet();
      if (!sheet) return json({success: false, message: "找不到工作表：中獎名單"});

      const values = [["工號", "獎項名稱", "備註"]];
      let filledCount = 0;
      for (let i = 0; i < rowsIn.length; i++) {
        const row = normalizePrizeRow(rowsIn[i]);
        if (row[0]) filledCount++;
        values.push(row);
      }

      const range = sheet.getRange(1, 1, values.length, 3);
      // 工號欄強制純文字，避免短工號或前導格式被試算表改寫
      sheet.getRange(1, 1, values.length, 1).setNumberFormat("@");
      range.setNumberFormat("@");
      replaceSheetValues(sheet, values, 3);
      SpreadsheetApp.flush();

      return json({
        success: true,
        totalRows: rowsIn.length,
        filledCount: filledCount
      });
    } catch (err) {
      return json({success: false, message: "寫入中獎名單失敗"});
    }
  });
}

function empImportText(v) {
  if (v == null) return "";
  if (typeof v === "number" && isFinite(v)) {
    if (Math.abs(v - Math.round(v)) < 1e-9) return String(Math.round(v));
    return String(v);
  }
  return String(v).replace(/^\uFEFF/, "").trim();
}

function normalizeEmployeeImportRow(row) {
  let id = "";
  let name = "";
  let birthday = "";
  let years = "";
  let dept = "";
  let deptCode = "";
  let section = "";
  if (Array.isArray(row)) {
    id = row[0];
    name = row[1];
    birthday = row[2];
    years = row[3];
    dept = row[4];
    deptCode = row[5];
    section = row[6];
  } else if (row && typeof row === "object") {
    id = row.empId != null ? row.empId : row["工號"];
    name = row.name != null ? row.name : row["姓名"];
    birthday = row.birthday != null ? row.birthday : row["生日"];
    years = row.years != null ? row.years : row["年資"];
    dept = row.dept != null ? row.dept : row["部門"];
    deptCode = row.deptCode != null ? row.deptCode : row["部門代號"];
    section = row.section != null ? row.section : row["課別"];
  }
  return {
    empId: stripInvisible(toHalfWidth(empImportText(id))).replace(/\s+/g, ""),
    name: empImportText(name),
    birthday: empImportText(birthday),
    years: empImportText(years),
    dept: empImportText(dept),
    deptCode: empImportText(deptCode),
    section: empImportText(section)
  };
}

// 後台：覆寫參加名單（需管理密碼）。既有已報到工號保留報到狀態與時間。
function uploadEmployees(body) {
  const key = body && body.key;
  if (String(key == null ? "" : key).trim() !== ADMIN_KEY) {
    return json({success: false, message: "管理密碼錯誤"});
  }

  const rowsIn = body && body.rows;
  if (!Array.isArray(rowsIn) || !rowsIn.length) {
    return json({success: false, message: "缺少參加名單資料"});
  }
  if (rowsIn.length > 10000) {
    return json({success: false, message: "參加名單筆數過多"});
  }

  const parsed = [];
  const seen = {};
  for (let i = 0; i < rowsIn.length; i++) {
    const rec = normalizeEmployeeImportRow(rowsIn[i]);
    if (!rec.empId) return json({success: false, message: "第 " + (i + 1) + " 筆缺少工號"});
    if (!rec.name) return json({success: false, message: "工號 " + rec.empId + " 缺少姓名"});
    if (!rec.dept) return json({success: false, message: "工號 " + rec.empId + " 缺少部門"});
    if (!rec.deptCode) return json({success: false, message: "工號 " + rec.empId + " 缺少部門代號"});
    const keyId = normalizeId(rec.empId);
    if (seen[keyId]) return json({success: false, message: "重複工號：" + rec.empId});
    seen[keyId] = true;
    parsed.push(rec);
  }

  return withScriptLock(30000, function () {
    try {
      const sheet = getEmpSheet();
      if (!sheet) return json({success: false, message: "找不到工作表：員工名單"});

      const existingData = sheet.getDataRange().getValues();
      const existing = {};
      let existingCount = 0;
      for (let i = 1; i < existingData.length; i++) {
        const id = normalizeId(existingData[i][COL_ID]);
        if (!id) continue;
        existingCount++;
        existing[id] = {
          checked: isChecked(existingData[i][COL_CHECKED]),
          time: existingData[i][COL_TIME]
        };
      }

      const values = [["工號", "姓名", "生日", "年資", "已報到", "報到時間", "部門", "部門代號", "課別"]];
      let keptCheckins = 0;
      let added = 0;
      const incoming = {};

      for (let i = 0; i < parsed.length; i++) {
        const rec = parsed[i];
        const keyId = normalizeId(rec.empId);
        incoming[keyId] = true;
        const prev = existing[keyId];
        let checkedVal = "";
        let timeVal = "";
        if (prev) {
          if (prev.checked) {
            checkedVal = "已報到";
            timeVal = prev.time == null ? "" : prev.time;
            keptCheckins++;
          }
        } else {
          added++;
        }
        values.push([
          rec.empId,
          rec.name,
          rec.birthday,
          rec.years,
          checkedVal,
          timeVal,
          rec.dept,
          rec.deptCode,
          rec.section
        ]);
      }

      let removed = 0;
      Object.keys(existing).forEach(function (id) {
        if (!incoming[id]) removed++;
      });

      // 工號、部門代號強制純文字，避免短工號被試算表改寫或補零
      sheet.getRange(1, 1, values.length, 1).setNumberFormat("@");
      sheet.getRange(1, 8, values.length, 1).setNumberFormat("@");
      replaceSheetValues(sheet, values, 9);
      SpreadsheetApp.flush();
      invalidateStatsCache();

      return json({
        success: true,
        total: parsed.length,
        keptCheckins: keptCheckins,
        added: added,
        removed: removed,
        previousTotal: existingCount
      });
    } catch (err) {
      return json({success: false, message: "寫入參加名單失敗"});
    }
  });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
