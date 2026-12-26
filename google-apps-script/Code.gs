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
