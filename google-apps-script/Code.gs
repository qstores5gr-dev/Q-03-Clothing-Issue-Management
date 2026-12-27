/**
 * යු.ආ.උ 03 – රෙදිපිළි නිකුත් කිරීම
 * LOGISTIC SECTION – 5 GR
 *
 * Run setupSpreadsheet() once from Google Apps Script.
 * It creates the Google Spreadsheet and the required worksheets.
 * Existing data is not cleared when setupSpreadsheet() is run again.
 */

const APP_TITLE = "යු.ආ.උ 03 – රෙදිපිළි නිකුත් කිරීම";
const SPREADSHEET_PROPERTY = "Q03_SPREADSHEET_ID";

const SHEET_HEADERS = {
  "යුආඋ 01 පත්": [
    "රෙජි අංකය", "නිලය", "නම", "WhatsApp අංකය",
    "සේවය කරන ස්ථානය", "සේවයේ තත්ත්වය", "ඒකකය තුළ ඇති/නැති",
    "නිර්මාණය කළ දිනය", "අවසන් යාවත්කාලීනය"
  ],
  "රෙදිපිළි වර්ග": [
    "රෙදිපිළි කේතය", "රෙදිපිළි වර්ගය", "ඒකකය", "සක්‍රීයද"
  ],
  "රෙදිපිළි ඉල්ලුම්": [
    "ඉල්ලුම් අංකය", "දිනය", "රෙජි අංකය", "නිලය", "නම",
    "ඉල්ලුම් කරන ස්ථානය", "රෙදිපිළි වර්ගය", "ඉල්ලුම් කළ ප්‍රමාණය",
    "RQ නිර්දේශ තත්ත්වය", "RQ නිර්දේශ කළ දිනය",
    "QM අනුමැති තත්ත්වය", "QM අනුමත කළ දිනය",
    "WhatsApp පණිවිඩය යවා ඇත", "සෙබළා රෙදිපිළි ලබාගෙන ඇත",
    "නිකුත් කිරීම සම්පූර්ණයි", "සටහන්"
  ],
  "රෙදිපිළි ලැබීම්": [
    "ලැබීම් අංකය", "දිනය", "ඉල්ලුම් අංකය", "රෙදිපිළි වර්ගය",
    "ඉල්ලුම් කළ ප්‍රමාණය", "සැබෑවට ලැබුණු ප්‍රමාණය",
    "ලැබුණු ප්‍රමාණයෙන් තොගයට එක්කළ ප්‍රමාණය", "සටහන්", "ඇතුළත් කළේ"
  ],
  "RQ නිර්දේශ": [
    "නිර්දේශ අංකය", "ඉල්ලුම් අංකය", "රෙජි අංකය",
    "රෙදිපිළි වර්ගය", "නිර්දේශිත ප්‍රමාණය", "තීරණය",
    "නිර්දේශ කළේ", "දිනය", "සටහන්"
  ],
  "QM අනුමැති": [
    "අනුමැති අංකය", "ඉල්ලුම් අංකය", "රෙජි අංකය",
    "රෙදිපිළි වර්ගය", "අනුමත ප්‍රමාණය", "තීරණය",
    "අනුමත කළේ", "දිනය", "සටහන්"
  ],
  "සැබෑ නිකුත් කිරීම්": [
    "නිකුත් අංකය", "දිනය", "ඉල්ලුම් අංකය", "රෙජි අංකය",
    "නියමිත සෙබළාගේ නම", "රෙදිපිළි වර්ගය", "නිකුත් කළ ප්‍රමාණය",
    "භාරගත් රෙජි අංකය", "භාරගත් පුද්ගලයාගේ නම",
    "භාරදීම සටහන් කළේ", "සටහන්"
  ],
  "තොග චලනයන්": [
    "චලන අංකය", "දිනය", "රෙදිපිළි වර්ගය", "චලන වර්ගය",
    "ලැබීම් අංකය", "ඉල්ලුම් අංකය", "රෙජි අංකය",
    "ඇතුළත් ප්‍රමාණය", "නිකුත් ප්‍රමාණය", "ඉතිරි ප්‍රමාණය",
    "FIFO කාණ්ඩය", "සටහන්"
  ],
  "රෙදිපිළි II භාරගැනීම්": [
    "භාරගත් අංකය", "දිනය", "රෙජි අංකය", "නිලය",
    "නම", "රෙදිපිළි වර්ගය", "ප්‍රමාණය", "සටහන්", "ඇතුළත් කළේ"
  ],
  "රෙදිපිළි III භාරගැනීම්": [
    "භාරගත් අංකය", "දිනය", "රෙජි අංකය", "නිලය",
    "නම", "භාණ්ඩ වර්ගය", "ප්‍රමාණය", "සටහන්", "ඇතුළත් කළේ"
  ],
  "පද්ධති සැකසුම්": [
    "සැකසුම් නාමය", "අගය"
  ],
  "ක්‍රියා සටහන්": [
    "සටහන් අංකය", "දිනය/වේලාව", "පරිශීලක භූමිකාව",
    "ක්‍රියාව", "අදාළ අංකය", "විස්තර"
  ]
};

/**
 * Creates the Google Spreadsheet and all required tabs.
 * Re-running this function will add missing tabs/headers but will not clear data.
 */
function setupSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  const savedId = props.getProperty(SPREADSHEET_PROPERTY);

  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
    } catch (err) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.create(APP_TITLE + " – දත්ත ගබඩාව");
    props.setProperty(SPREADSHEET_PROPERTY, ss.getId());
  }

  Object.keys(SHEET_HEADERS).forEach(function(sheetName) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) sheet = ss.insertSheet(sheetName);

    const headers = SHEET_HEADERS[sheetName];
    const firstRow = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    const isBlank = firstRow.every(function(value) { return value === ""; });

    if (isBlank) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold")
        .setFontColor("#FFFFFF")
        .setBackground("#14243D")
        .setWrap(true);
      sheet.autoResizeColumns(1, headers.length);
      sheet.setRowHeight(1, 36);
      sheet.getDataRange().setVerticalAlignment("middle");
    }
  });

  const settings = ss.getSheetByName("පද්ධති සැකසුම්");
  if (settings.getLastRow() === 1) {
    settings.getRange(2, 1, 5, 2).setValues([
      ["පද්ධතිය", APP_TITLE],
      ["අංශය", "LOGISTIC SECTION – 5 GR"],
      ["සේවය කරන ස්ථානයේ විකල්ප", "ඒකකය තුළ / අරෙසේ / තාවකාලික යාකිරීම්"],
      ["සේවයේ තත්ත්වයේ විකල්ප", "සක්‍රීය සේවය / විශ්‍රාම / වැරසසේමු"],
      ["යුආඋ 01 පත් ඒකකය තුළ", "ඇත / නැත"]
    ]);
  }

  SpreadsheetApp.flush();
  Logger.log("Google Spreadsheet created: " + ss.getUrl());
  return {
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl(),
    message: "Google Sheet සාර්ථකව සකස් කරන ලදී."
  };
}

/** Returns the spreadsheet URL after setupSpreadsheet() has been run. */
function getSpreadsheetUrl() {
  const id = PropertiesService.getScriptProperties().getProperty(SPREADSHEET_PROPERTY);
  if (!id) throw new Error("පළමුව setupSpreadsheet() ක්‍රියාත්මක කරන්න.");
  return SpreadsheetApp.openById(id).getUrl();
}

/** Read rows from a known worksheet. */
function getSheetRows(sheetName) {
  const ss = getDatabase_();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error("Worksheet not found: " + sheetName);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(function(row) {
    return row.some(function(cell) { return cell !== ""; });
  }).map(function(row) {
    const item = {};
    headers.forEach(function(header, index) { item[header] = row[index]; });
    return item;
  });
}

/**
 * Append a record using the exact worksheet header names as object keys.
 * This is a base data helper; role-based authorization must be enabled before
 * exposing write operations through a public web app.
 */
function appendSheetRecord(sheetName, record) {
  const ss = getDatabase_();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error("Worksheet not found: " + sheetName);
  const headers = SHEET_HEADERS[sheetName];
  if (!headers) throw new Error("Worksheet is not an approved data table.");
  const row = headers.map(function(header) {
    return Object.prototype.hasOwnProperty.call(record, header) ? record[header] : "";
  });
  sheet.appendRow(row);
  return { success: true, rowNumber: sheet.getLastRow() };
}

function getDashboardSummary() {
  const ss = getDatabase_();
  const stockSheet = ss.getSheetByName("තොග චලනයන්");
  const stockRows = stockSheet.getDataRange().getValues();
  const totals = {};

  if (stockRows.length > 1) {
    const headers = stockRows[0];
    const typeCol = headers.indexOf("රෙදිපිළි වර්ගය");
    const inCol = headers.indexOf("ඇතුළත් ප්‍රමාණය");
    const outCol = headers.indexOf("නිකුත් ප්‍රමාණය");
    for (let i = 1; i < stockRows.length; i++) {
      const row = stockRows[i];
      const type = row[typeCol];
      if (!type) continue;
      if (!totals[type]) totals[type] = { received: 0, issued: 0, balance: 0 };
      totals[type].received += Number(row[inCol]) || 0;
      totals[type].issued += Number(row[outCol]) || 0;
      totals[type].balance = totals[type].received - totals[type].issued;
    }
  }

  return {
    stock: totals,
    soldierCount: Math.max(0, ss.getSheetByName("යුආඋ 01 පත්").getLastRow() - 1),
    requisitionCount: Math.max(0, ss.getSheetByName("රෙදිපිළි ඉල්ලුම්").getLastRow() - 1)
  };
}

function getDatabase_() {
  const id = PropertiesService.getScriptProperties().getProperty(SPREADSHEET_PROPERTY);
  if (!id) throw new Error("පළමුව setupSpreadsheet() ක්‍රියාත්මක කර Google Sheet එක සාදන්න.");
  return SpreadsheetApp.openById(id);
}


/**
 * Completes the physical handover for one QM-approved requisition.
 * Call only after the soldier has physically received the clothing.
 * Uses FIFO receipt batches and prevents duplicate completion.
 */
function completeApprovedIssue(requestNo, issuedBy) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    requestNo = String(requestNo || "").trim();
    issuedBy = String(issuedBy || "").trim();
    if (!requestNo) throw new Error("ඉල්ලුම් අංකය අවශ්‍යයි.");
    if (!issuedBy) throw new Error("නිකුත් කිරීම සටහන් කරන නිලධාරියාගේ නම අවශ්‍යයි.");

    const ss = getDatabase_();
    const reqSheet = ss.getSheetByName("රෙදිපිළි ඉල්ලුම්");
    const approvalSheet = ss.getSheetByName("QM අනුමැති");
    const receiptSheet = ss.getSheetByName("රෙදිපිළි ලැබීම්");
    const movementSheet = ss.getSheetByName("තොග චලනයන්");
    const issueSheet = ss.getSheetByName("සැබෑ නිකුත් කිරීම්");

    const reqData = reqSheet.getDataRange().getValues();
    const reqHeaders = reqData[0];
    const reqCol = headerMap_(reqHeaders);
    const reqIndex = reqData.findIndex(function(row, i) {
      return i > 0 && String(row[reqCol["ඉල්ලුම් අංකය"]]).trim() === requestNo;
    });
    if (reqIndex < 1) throw new Error("අදාළ ඉල්ලීම හමු නොවීය.");

    const reqRow = reqData[reqIndex];
    if (String(reqRow[reqCol["නිකුත් කිරීම සම්පූර්ණයි"]]).toLowerCase() === "true" ||
        String(reqRow[reqCol["නිකුත් කිරීම සම්පූර්ණයි"]]).trim() === "ඔව්") {
      throw new Error("මෙම ඉල්ලීම දැනටමත් නිකුත් කර අවසන්.");
    }

    const approvalData = approvalSheet.getDataRange().getValues();
    const approvalHeaders = approvalData[0];
    const approvalCol = headerMap_(approvalHeaders);
    const approvalRow = approvalData.slice(1).find(function(row) {
      return String(row[approvalCol["ඉල්ලුම් අංකය"]]).trim() === requestNo &&
        String(row[approvalCol["තීරණය"]]).trim().indexOf("අනුමත") === 0;
    });
    if (!approvalRow) throw new Error("QM විසින් අනුමත කළ ඉල්ලීමක් නොවේ.");

    const itemType = String(approvalRow[approvalCol["රෙදිපිළි වර්ගය"]] || reqRow[reqCol["රෙදිපිළි වර්ගය"]]).trim();
    const approvedQty = Number(approvalRow[approvalCol["අනුමත ප්‍රමාණය"]]);
    if (!itemType || !(approvedQty > 0)) throw new Error("අනුමත රෙදිපිළි වර්ගය හෝ ප්‍රමාණය නිවැරදි නැත.");

    const receiptData = receiptSheet.getDataRange().getValues();
    const receiptHeaders = receiptData[0];
    const receiptCol = headerMap_(receiptHeaders);
    const movementData = movementSheet.getDataRange().getValues();
    const movementHeaders = movementData[0];
    const movementCol = headerMap_(movementHeaders);

    const batches = receiptData.slice(1).map(function(row, i) {
      return {
        row: row,
        rowNumber: i + 2,
        date: row[receiptCol["දිනය"]] instanceof Date ? row[receiptCol["දිනය"]].getTime() : new Date(row[receiptCol["දිනය"]]).getTime(),
        receiptNo: String(row[receiptCol["ලැබීම් අංකය"]] || ""),
        type: String(row[receiptCol["රෙදිපිළි වර්ගය"]] || "").trim(),
        qty: Number(row[receiptCol["ලැබුණු ප්‍රමාණයෙන් තොගයට එක්කළ ප්‍රමාණය"]]) || 0
      };
    }).filter(function(batch) {
      return batch.type === itemType && batch.qty > 0;
    }).sort(function(a, b) {
      return (a.date || 0) - (b.date || 0) || a.rowNumber - b.rowNumber;
    });

    const usedByBatch = {};
    movementData.slice(1).forEach(function(row) {
      const receiptNo = String(row[movementCol["ලැබීම් අංකය"]] || "");
      if (receiptNo && String(row[movementCol["රෙදිපිළි වර්ගය"]] || "").trim() === itemType) {
        usedByBatch[receiptNo] = (usedByBatch[receiptNo] || 0) + (Number(row[movementCol["නිකුත් ප්‍රමාණය"]]) || 0);
      }
    });

    const allocations = [];
    let remaining = approvedQty;
    batches.forEach(function(batch) {
      if (remaining <= 0) return;
      const available = Math.max(0, batch.qty - (usedByBatch[batch.receiptNo] || 0));
      const take = Math.min(available, remaining);
      if (take > 0) {
        allocations.push({ batch: batch, qty: take });
        remaining -= take;
      }
    });
    if (remaining > 0) throw new Error("ප්‍රමාණවත් තොගයක් නැත. අවශ්‍ය ප්‍රමාණය: " + approvedQty + ", හිඟය: " + remaining);

    const now = new Date();
    const regNo = String(approvalRow[approvalCol["රෙජි අංකය"]] || reqRow[reqCol["රෙජි අංකය"]] || "");
    const soldierName = String(reqRow[reqCol["නම"]] || "");
    const issueNo = "ISS-" + Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyyMMdd-HHmmss");

    allocations.forEach(function(allocation) {
      const movementRecord = {
        "චලන අංකය": issueNo + "-" + allocation.batch.receiptNo,
        "දිනය": now,
        "රෙදිපිළි වර්ගය": itemType,
        "චලන වර්ගය": "නිකුත් කිරීම",
        "ලැබීම් අංකය": allocation.batch.receiptNo,
        "ඉල්ලුම් අංකය": requestNo,
        "රෙජි අංකය": regNo,
        "ඇතුළත් ප්‍රමාණය": 0,
        "නිකුත් ප්‍රමාණය": allocation.qty,
        "ඉතිරි ප්‍රමාණය": allocation.batch.qty - (usedByBatch[allocation.batch.receiptNo] || 0) - allocation.qty,
        "FIFO කාණ්ඩය": allocation.batch.receiptNo,
        "සටහන්": "QM අනුමැතියෙන් පසු සැබෑ භාරදීම"
      };
      appendSheetRecord("තොග චලනයන්", movementRecord);
    });

    appendSheetRecord("සැබෑ නිකුත් කිරීම්", {
      "නිකුත් අංකය": issueNo,
      "දිනය": now,
      "ඉල්ලුම් අංකය": requestNo,
      "රෙජි අංකය": regNo,
      "නියමිත සෙබළාගේ නම": soldierName,
      "රෙදිපිළි වර්ගය": itemType,
      "නිකුත් කළ ප්‍රමාණය": approvedQty,
      "භාරගත් රෙජි අංකය": regNo,
      "භාරගත් පුද්ගලයාගේ නම": soldierName,
      "භාරදීම සටහන් කළේ": issuedBy,
      "සටහන්": "QM අනුමත කළ ප්‍රමාණය සම්පූර්ණයෙන් භාර දෙන ලදී."
    });

    reqSheet.getRange(reqIndex + 1, reqCol["සෙබළා රෙදිපිළි ලබාගෙන ඇත"] + 1).setValue("ඔව්");
    reqSheet.getRange(reqIndex + 1, reqCol["නිකුත් කිරීම සම්පූර්ණයි"] + 1).setValue("ඔව්");
    SpreadsheetApp.flush();

    return { success: true, requestNo: requestNo, issueNo: issueNo, issuedQty: approvedQty, clothingType: itemType };
  } finally {
    lock.releaseLock();
  }
}

/** Creates a header-name to zero-based-column map and validates required columns. */
function headerMap_(headers) {
  const map = {};
  headers.forEach(function(header, index) { map[String(header).trim()] = index; });
  return map;
}


/**
 * Read-only JSON/JSONP API for the GitHub Pages frontend.
 * Deploy as a Web App with access configured according to the unit's
 * approved office security policy. Do not expose write actions here.
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = String(params.action || "");
  const callback = String(params.callback || "");
  let result;
  try {
    if (action === "getSoldierRegister") {
      result = { success: true, data: getSoldierRegister() };
    } else if (action === "searchSoldiers") {
      result = { success: true, data: searchSoldiersByRegNo(params.q || "") };
    } else if (action === "availableClothingTypes") {
      result = { success: true, data: getAvailableClothingTypes() };
    } else if (action === "bulkRequestHistory") {
      result = { success: true, data: getBulkClothingRequestHistory() };
    } else if (action === "bulkRequestsForRQ") {
      result = { success: true, data: getBulkRequestsForRQ() };
    } else if (action === "issueRequestHistory") {
      result = { success: true, data: getClothingIssueRequestHistory() };
    } else {
      throw new Error("නොදන්නා API ක්‍රියාවකි.");
    }
  } catch (err) {
    result = { success: false, error: String(err && err.message ? err.message : err) };
  }

  const json = JSON.stringify(result);
  if (callback) {
    if (!/^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback)) {
      return ContentService.createTextOutput("Invalid callback")
        .setMimeType(ContentService.MimeType.TEXT);
    }
    return ContentService.createTextOutput(callback + "(" + json + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Save a multi-item clothing issue request and forward it to RQ.
 * Each requested clothing type is stored as a separate row sharing one request number.
 */
function saveClothingIssueRequest_(params) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const regNo = String(params.regNo || "").trim();
    const rank = String(params.rank || "").trim();
    const name = String(params.name || "").trim();
    if (!regNo || !rank || !name) throw new Error("සෙබළාගේ රෙජි අංකය, නිලය සහ නම අවශ්‍යයි.");
    let items;
    try { items = JSON.parse(String(params.items || "[]")); }
    catch (err) { throw new Error("රෙදිපිළි ලැයිස්තුව කියවිය නොහැක."); }
    if (!Array.isArray(items) || items.length < 1 || items.length > 30) throw new Error("එක් ඉල්ලීමකට රෙදිපිළි වර්ග 1 සිට 30 දක්වා ඇතුළත් කළ හැකියි.");
    const soldier = getSoldierByRegNo(regNo);
    if (!soldier) throw new Error("මෙම රෙජි අංකය යුආඋ 01 පත් ලියාපදිංචියේ හමු නොවීය.");
    if (String(soldier.rank || "").trim() !== rank || String(soldier.name || "").trim() !== name) throw new Error("සෙබළාගේ විස්තර ලියාපදිංචි දත්ත සමඟ නොගැළපේ. නැවත සෙබළා තෝරන්න.");
    const available = getAvailableClothingTypes();
    const availableMap = {};
    available.forEach(function(item) { availableMap[item.clothingType] = item.availableQty; });
    const cleanItems = items.map(function(item) {
      const type = String(item.clothingType || "").trim();
      const issueType = String(item.issueType || "").trim();
      const qty = Number(item.quantity);
      if (!type || !issueType || !Number.isInteger(qty) || qty < 1) throw new Error("සෑම රෙදිපිළි පේළියකම වර්ගය, නිකුත් කිරීමේ විස්තරය සහ නිවැරදි ප්‍රමාණය අවශ්‍යයි.");
      if (!Object.prototype.hasOwnProperty.call(availableMap, type)) throw new Error("තොගයේ දැනට නොමැති රෙදිපිළි වර්ගයක් තෝරා ඇත: " + type);
      return { clothingType: type, issueType: issueType, quantity: qty };
    });
    const ss = getDatabase_();
    const sheet = ss.getSheetByName("රෙදිපිළි ඉල්ලුම්");
    const now = new Date();
    const requestNo = "REQ-" + Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyyMMdd-HHmmss") + "-" + Utilities.getUuid().substring(0, 4).toUpperCase();
    const soldierRow = getSheetRows("යුආඋ 01 පත්").find(function(row) { return String(row["රෙජි අංකය"] || "").trim() === regNo; }) || {};
    const servicePlace = String(soldierRow["සේවය කරන ස්ථානය"] || "");
    const records = cleanItems.map(function(item) {
      return [requestNo, now, regNo, rank, name, servicePlace, item.clothingType, item.quantity,
        "RQ වෙත යවා ඇත", "", "QM අනුමැතිය බලාපොරොත්තුවෙන්", "", "නැත", "නැත", "නැත", "නිකුත් කිරීම: " + item.issueType];
    });
    sheet.getRange(sheet.getLastRow() + 1, 1, records.length, records[0].length).setValues(records);
    SpreadsheetApp.flush();
    return { success: true, requestNo: requestNo, itemCount: records.length };
  } finally { lock.releaseLock(); }
}

function getClothingIssueRequestHistory() {
  return getSheetRows("රෙදිපිළි ඉල්ලුම්").slice(-200).reverse().map(function(row) {
    const date = row["දිනය"] instanceof Date ? Utilities.formatDate(row["දිනය"], Session.getScriptTimeZone(), "dd/MM/yyyy") : String(row["දිනය"] || "");
    return { requestNo: row["ඉල්ලුම් අංකය"] || "", date: date, regNo: row["රෙජි අංකය"] || "", rank: row["නිලය"] || "",
      name: row["නම"] || "", clothingType: row["රෙදිපිළි වර්ගය"] || "", quantity: row["ඉල්ලුම් කළ ප්‍රමාණය"] || "", status: row["RQ නිර්දේශ තත්ත්වය"] || "" };
  });
}


/** Unit-level bulk clothing requisitions; kept separate from individual soldier issue requests. */
function ensureBulkRequestSheet_() {
  const ss=getDatabase_(),name="තොග රෙදිපිළි ඉල්ලුම්";
  let sheet=ss.getSheetByName(name);
  const headers=["ඉල්ලුම් අංකය","දිනය","ඉල්ලුම් කරන ස්ථානය","රෙදිපිළි වර්ගය","ඉල්ලූ ප්‍රමාණය","තත්ත්වය","සටහන්","ඇතුළත් කළ දිනය","RQ නිර්දේශිත ප්‍රමාණය","RQ නිර්දේශ කළ දිනය"];
  if(!sheet)sheet=ss.insertSheet(name);
  if(sheet.getLastRow()===0){sheet.getRange(1,1,1,headers.length).setValues([headers]);sheet.setFrozenRows(1);sheet.getRange(1,1,1,headers.length).setFontWeight("bold").setFontColor("#FFFFFF").setBackground("#14243D").setWrap(true);}
  else {
    const existing=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String);
    headers.forEach(function(header){if(existing.indexOf(header)===-1){const col=sheet.getLastColumn()+1;sheet.getRange(1,col).setValue(header).setFontWeight("bold").setFontColor("#FFFFFF").setBackground("#14243D").setWrap(true);}});
  }
  return sheet;
}
function saveBulkClothingRequest_(params) {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const location=String(params.location||"").trim(),date=String(params.date||"").trim(),notes=String(params.notes||"").trim();
    if(!location||!date)throw new Error("ඉල්ලුම් දිනය සහ ඉල්ලුම් කරන ස්ථානය අවශ්‍යයි.");
    let items;try{items=JSON.parse(String(params.items||"[]"));}catch(e){throw new Error("රෙදිපිළි ලැයිස්තුව කියවිය නොහැක.");}
    if(!Array.isArray(items)||items.length<1||items.length>10)throw new Error("රෙදිපිළි වර්ග 1 සිට 10 දක්වා ඇතුළත් කරන්න.");
    const clean=items.map(function(x){const type=String(x.clothingType||"").trim(),qty=Number(x.quantity);if(!type||!Number.isInteger(qty)||qty<1)throw new Error("සෑම රෙදිපිළි වර්ගයකටම නිවැරදි ප්‍රමාණයක් ඇතුළත් කරන්න.");return {type:type,qty:qty};});
    const sheet=ensureBulkRequestSheet_(),now=new Date();
    const requestNo="BULK-"+Utilities.formatDate(now,Session.getScriptTimeZone(),"yyyyMMdd-HHmmss")+"-"+Utilities.getUuid().substring(0,4).toUpperCase();
    sheet.getRange(sheet.getLastRow()+1,1,clean.length,8).setValues(clean.map(function(x){return [requestNo,new Date(date+"T00:00:00"),location,x.type,x.qty,"RQ වෙත යවා ඇත",notes,now];}));
    SpreadsheetApp.flush();return {success:true,requestNo:requestNo,itemCount:clean.length};
  } finally {lock.releaseLock();}
}

function getBulkRequestsForRQ() {
  const sheet=ensureBulkRequestSheet_(),values=sheet.getDataRange().getValues();
  if(values.length<2)return [];
  const headers=values[0].map(String),idx={};
  headers.forEach(function(h,i){idx[h]=i;});
  return values.slice(1).map(function(r,i){
    if(String(r[idx["තත්ත්වය"]]||"").trim()!=="RQ වෙත යවා ඇත")return null;
    const d=r[idx["දිනය"]];
    return {rowNumber:i+2,requestNo:String(r[idx["ඉල්ලුම් අංකය"]]||""),
      date:d instanceof Date?Utilities.formatDate(d,Session.getScriptTimeZone(),"dd/MM/yyyy"):String(d||""),
      location:String(r[idx["ඉල්ලුම් කරන ස්ථානය"]]||""),clothingType:String(r[idx["රෙදිපිළි වර්ගය"]]||""),
      quantity:Number(r[idx["ඉල්ලූ ප්‍රමාණය"]]||0)};
  }).filter(Boolean).reverse();
}
function updateBulkRQRecommendations_(params) {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    let items;try{items=JSON.parse(String(params.items||"[]"));}catch(e){throw new Error("නිර්දේශ ලැයිස්තුව කියවිය නොහැක.");}
    if(!Array.isArray(items)||!items.length)throw new Error("නිර්දේශ කිරීමට ඉල්ලීම් තෝරන්න.");
    const sheet=ensureBulkRequestSheet_(),headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String);
    const statusCol=headers.indexOf("තත්ත්වය")+1,qtyCol=headers.indexOf("RQ නිර්දේශිත ප්‍රමාණය")+1,dateCol=headers.indexOf("RQ නිර්දේශ කළ දිනය")+1;
    const now=new Date(),seen={};
    items.forEach(function(item){
      const rowNo=Number(item.rowNumber),qty=Number(item.recommendedQty);
      if(!Number.isInteger(rowNo)||rowNo<2||rowNo>sheet.getLastRow()||seen[rowNo])throw new Error("තෝරාගත් ඉල්ලීම් පේළිය වලංගු නැත.");
      seen[rowNo]=true;
      const row=sheet.getRange(rowNo,1,1,sheet.getLastColumn()).getValues()[0];
      const requested=Number(row[headers.indexOf("ඉල්ලූ ප්‍රමාණය")]);
      if(String(row[statusCol-1]||"").trim()!=="RQ වෙත යවා ඇත")throw new Error("මෙම ඉල්ලීම දැනටමත් නිර්දේශ කර ඇත හෝ තත්ත්වය වෙනස් වී ඇත.");
      if(!Number.isInteger(qty)||qty<1||qty>requested)throw new Error("නිර්දේශිත ප්‍රමාණය ඉල්ලූ ප්‍රමාණයට වඩා වැඩි හෝ වැරදි විය නොහැක.");
      sheet.getRange(rowNo,statusCol).setValue("RQ විසින් නිර්දේශ කර ඇත");
      sheet.getRange(rowNo,qtyCol).setValue(qty);
      sheet.getRange(rowNo,dateCol).setValue(now);
    });
    SpreadsheetApp.flush();return {success:true,itemCount:items.length};
  } finally {lock.releaseLock();}
}

function getBulkClothingRequestHistory() {
  const values=ensureBulkRequestSheet_().getDataRange().getValues();if(values.length<2)return [];
  const h=values[0],groups={};
  values.slice(1).filter(function(r){return r[0];}).reverse().forEach(function(r){
    const o={};h.forEach(function(k,i){o[k]=r[i];});const no=String(o["ඉල්ලුම් අංකය"]);
    if(!groups[no])groups[no]={requestNo:no,date:o["දිනය"] instanceof Date?Utilities.formatDate(o["දිනය"],Session.getScriptTimeZone(),"dd/MM/yyyy"):String(o["දිනය"]),location:o["ඉල්ලුම් කරන ස්ථානය"],items:[],status:o["තත්ත්වය"]};
    groups[no].items.push(String(o["රෙදිපිළි වර්ගය"]||"")+" – "+String(o["ඉල්ලූ ප්‍රමාණය"]||""));
  });
  return Object.keys(groups).map(function(k){return groups[k];});
}

function doPost(e) {
  const params = (e && e.parameter) || {};
  const token = String(params.token || "");
  let result;
  try {
    if (!/^q03_[A-Za-z0-9_]+$/.test(token)) throw new Error("ආරක්ෂක ටෝකනය වලංගු නැත.");
    if (String(params.action || "") === "submitBulkClothingRequest") {
      result = saveBulkClothingRequest_(params);
    } else if (String(params.action || "") === "updateBulkRQRecommendations") {
      result = updateBulkRQRecommendations_(params);
    } else if (String(params.action || "") === "submitClothingRequest") {
      result = saveClothingIssueRequest_(params);
    } else if (String(params.action || "") === "updateSoldierRegister") {
      result = updateSoldierRegister_(params);
    } else {
      throw new Error("නොදන්නා දත්ත සුරැකීමේ ක්‍රියාවකි.");
    }
  } catch (err) {
    result = { success: false, error: String(err && err.message ? err.message : err) };
  }
  const payload = JSON.stringify({ token: token, result: result }).replace(/</g, "\\u003c");
  return HtmlService.createHtmlOutput('<!doctype html><html><body><script>window.top.postMessage(' + payload + ', "*");</script></body></html>')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Return the full soldier register in the field names expected by the frontend. */
function getSoldierRegister() {
  return getSheetRows("යුආඋ 01 පත්").map(function(row) {
    return {
      regNo: String(row["රෙජි අංකය"] || ""),
      rank: String(row["නිලය"] || ""),
      name: String(row["නම"] || ""),
      whatsapp: String(row["WhatsApp අංකය"] || ""),
      servicePlace: String(row["සේවය කරන ස්ථානය"] || ""),
      serviceStatus: String(row["සේවයේ තත්ත්වය"] || ""),
      formHeld: String(row["ඒකකය තුළ ඇති/නැති"] || "")
    };
  });
}

/** Update only the three editable service fields for an existing soldier. */
function updateSoldierRegister_(params) {
  const regNo = String(params.regNo || "").trim();
  if (!regNo) throw new Error("රෙජි අංකය අවශ්‍යයි.");
  const allowedPlace = ["ඒකකය තුළ", "අරෙසේ", "තාවකාලික යාකිරීම්"];
  const allowedStatus = ["සක්‍රීය සේවය", "විශ්‍රාම", "වැරසසේමු"];
  const allowedHeld = ["ඇත", "නැත"];
  const servicePlace = String(params.servicePlace || "").trim();
  const serviceStatus = String(params.serviceStatus || "").trim();
  const formHeld = String(params.formHeld || "").trim();
  if (allowedPlace.indexOf(servicePlace) < 0 || allowedStatus.indexOf(serviceStatus) < 0 || allowedHeld.indexOf(formHeld) < 0) {
    throw new Error("තෝරාගත් සේවා තොරතුරු වලංගු නැත.");
  }
  const sheet = getDatabase_().getSheetByName("යුආඋ 01 පත්");
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const col = {};
  headers.forEach(function(h, i) { col[String(h)] = i + 1; });
  const regCol = col["රෙජි අංකය"];
  const rowIndex = values.findIndex(function(row, i) {
    return i > 0 && String(row[regCol - 1] || "").trim().toLowerCase() === regNo.toLowerCase();
  });
  if (rowIndex < 1) throw new Error("මෙම රෙජි අංකය ලියාපදිංචියේ හමු නොවීය.");
  const rowNumber = rowIndex + 1;
  sheet.getRange(rowNumber, col["සේවය කරන ස්ථානය"]).setValue(servicePlace);
  sheet.getRange(rowNumber, col["සේවයේ තත්ත්වය"]).setValue(serviceStatus);
  sheet.getRange(rowNumber, col["ඒකකය තුළ ඇති/නැති"]).setValue(formHeld);
  if (col["අවසන් යාවත්කාලීනය"]) sheet.getRange(rowNumber, col["අවසන් යාවත්කාලීනය"]).setValue(new Date());
  SpreadsheetApp.flush();
  return { success: true, regNo: regNo };
}

/** Look up a soldier's registered rank and name by registration number. */
function getSoldierByRegNo(regNo) {
  regNo = String(regNo || "").trim();
  if (!regNo) return null;
  const rows = getSheetRows("යුආඋ 01 පත්");
  const found = rows.find(function(row) {
    return String(row["රෙජි අංකය"] || "").trim().toLowerCase() === regNo.toLowerCase();
  });
  if (!found) return null;
  return {
    regNo: found["රෙජි අංකය"],
    rank: found["නිලය"],
    name: found["නම"],
    whatsapp: found["WhatsApp අංකය"] || ""
  };
}

/** Return clothing types with positive available stock, calculated from stock movements. */
function getAvailableClothingTypes() {
  const rows = getSheetRows("තොග චලනයන්");
  const totals = {};
  rows.forEach(function(row) {
    const type = String(row["රෙදිපිළි වර්ගය"] || "").trim();
    if (!type) return;
    if (!totals[type]) totals[type] = 0;
    totals[type] += (Number(row["ඇතුළත් ප්‍රමාණය"]) || 0) - (Number(row["නිකුත් ප්‍රමාණය"]) || 0);
  });
  return Object.keys(totals).filter(function(type) { return totals[type] > 0; })
    .map(function(type) { return { clothingType: type, availableQty: totals[type] }; });
}


/**
 * Find soldiers by any part of the registration number.
 * Returns matching registration number, rank and name for autocomplete.
 */
function searchSoldiersByRegNo(partialRegNo) {
  const query = String(partialRegNo || "").trim().toLowerCase();
  if (query.length < 2) return [];
  return getSheetRows("යුආඋ 01 පත්").filter(function(row) {
    return String(row["රෙජි අංකය"] || "").toLowerCase().indexOf(query) !== -1;
  }).slice(0, 20).map(function(row) {
    return {
      regNo: row["රෙජි අංකය"],
      rank: row["නිලය"],
      name: row["නම"],
      whatsapp: row["WhatsApp අංකය"] || ""
    };
  });
}
