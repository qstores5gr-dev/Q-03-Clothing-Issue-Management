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

const Q03_ROLE_KEY_PROPERTIES = {
  qm: "Q03_QM_ADMIN_KEY_SHA256",
  rq: "Q03_RQ_KEY_SHA256",
  operator: "Q03_OPERATOR_KEY_SHA256"
};

function q03HashAccessKey_(key) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(key), Utilities.Charset.UTF_8);
  return bytes.map(function(b) { const v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? "0" + v : v; }).join("");
}

/**
 * Run ONCE from the Apps Script editor to generate the three role keys.
 * Running it again rotates/replaces all existing keys.
 * Copy the three values from the execution log and keep them private.
 */
function setupQ03RoleKeys() {
  const props = PropertiesService.getScriptProperties();
  const qm = "Q03-QM-" + Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "").substring(0, 8);
  const rq = "Q03-RQ-" + Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "").substring(0, 8);
  const operator = "Q03-CO-" + Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "").substring(0, 8);
  props.setProperty(Q03_ROLE_KEY_PROPERTIES.qm, q03HashAccessKey_(qm));
  props.setProperty(Q03_ROLE_KEY_PROPERTIES.rq, q03HashAccessKey_(rq));
  props.setProperty(Q03_ROLE_KEY_PROPERTIES.operator, q03HashAccessKey_(operator));
  Logger.log("QM Admin Key: " + qm);
  Logger.log("RQ Key: " + rq);
  Logger.log("Computer Operator Key: " + operator);
  return "ප්‍රවේශ යතුරු තුන සකස් කළා. Execution log එකෙන් යතුරු පිටපත් කර ආරක්ෂිතව තබාගන්න.";
}

function getQ03RoleFromKey_(key) {
  key = String(key || "").trim();
  if (!key) throw new Error("ප්‍රවේශ යතුර ඇතුළත් කරන්න.");
  const props = PropertiesService.getScriptProperties();
  const checks = [
    ["qm", Q03_ROLE_KEY_PROPERTIES.qm],
    ["rq", Q03_ROLE_KEY_PROPERTIES.rq],
    ["operator", Q03_ROLE_KEY_PROPERTIES.operator]
  ];
  const hash = q03HashAccessKey_(key);
  for (let i = 0; i < checks.length; i++) {
    const saved = props.getProperty(checks[i][1]);
    if (saved && saved === hash) return checks[i][0];
  }
  throw new Error("ප්‍රවේශ යතුර වැරදියි. නිවැරදි යතුර පරීක්ෂා කරන්න.");
}

function assertQ03RolePermission_(role, action, method) {
  if (action === "whoAmI") return;
  if (role === "qm") return;
  if (role === "rq") {
    if (method === "GET" && action === "rqIssueQueue") return;
    if (method === "POST" && action === "recommendClothingIssue") return;
    throw new Error("RQ ප්‍රවේශයෙන් මෙම ක්‍රියාව සිදු කිරීමට අවසර නැත.");
  }
  if (role === "operator") {
    if (method === "POST" && (action === "recommendClothingIssue" || action === "approveClothingIssue")) {
      throw new Error("Computer Operator ප්‍රවේශයෙන් RQ නිර්දේශ හෝ QM අනුමැති කළ නොහැක.");
    }
    if (method === "GET" && (action === "rqIssueQueue" || action === "qmIssueQueue")) {
      throw new Error("මෙම කාර්යභාරයට අදාළ නොවන අනුමැති පෝලිමකට අවසර නැත.");
    }
    return;
  }
  throw new Error("භූමිකාව හඳුනාගත නොහැක.");
}


const SHEET_HEADERS = {
  "යුආඋ 01 පත්": [
    "රෙජි අංකය", "නිලය", "නම", "WhatsApp අංකය",
    "සේවය කරන ස්ථානය", "මාරුවී ගිය ඒකකය / ස්ථානය", "සේවයේ තත්ත්වය", "ඒකකය තුළ ඇති/නැති",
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
  const soldiers=getSheetRows("යුආඋ 01 පත්"),receipts=getSheetRows("රෙදිපිළි ලැබීම්"),issues=getSheetRows("සැබෑ නිකුත් කිරීම්");
  const ledger2=getSheetRows("රෙදිපිළි II භාරගැනීම්"),ledger3=getSheetRows("රෙදිපිළි III භාරගැනීම්"),movements=getSheetRows("තොග චලනයන්"),totals={};
  movements.forEach(function(row){const type=String(row["රෙදිපිළි වර්ගය"]||"").trim();if(!type)return;if(!totals[type])totals[type]={received:0,issued:0,balance:0};totals[type].received+=Number(row["ඇතුළත් ප්‍රමාණය"])||0;totals[type].issued+=Number(row["නිකුත් ප්‍රමාණය"])||0;totals[type].balance=totals[type].received-totals[type].issued;});
  const stock=Object.keys(totals).map(function(type){return {clothingType:type,received:totals[type].received,issued:totals[type].issued,balance:totals[type].balance};}).sort(function(a,b){return b.balance-a.balance||a.clothingType.localeCompare(b.clothingType,"si");});
  return {connected:true,updatedAt:Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"dd/MM/yyyy HH:mm:ss"),soldierCount:soldiers.length,receiptCount:receipts.length,issueCount:issues.length,ledger1Count:receipts.length+issues.length,ledger2Count:ledger2.length,ledger3Count:ledger3.length,totalStock:stock.reduce(function(sum,item){return sum+item.balance;},0),stock:stock};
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

/**
 * Completes physical handover for one approved clothing line.
 * FIFO stock is reduced only after explicit Computer Operator confirmation.
 */
function completeApprovedIssue(requestNo, issuedBy, clothingType) {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    requestNo=String(requestNo||"").trim();issuedBy=String(issuedBy||"").trim();clothingType=String(clothingType||"").trim();
    if(!requestNo||!issuedBy||!clothingType)throw new Error("ඉල්ලුම් අංකය, රෙදිපිළි වර්ගය සහ භාරදීම සටහන් කරන නිලධාරියාගේ නම අවශ්‍යයි.");
    const ss=getDatabase_(),reqSheet=ss.getSheetByName("රෙදිපිළි ඉල්ලුම්"),approvalSheet=ss.getSheetByName("QM අනුමැති");
    const receiptSheet=ss.getSheetByName("රෙදිපිළි ලැබීම්"),movementSheet=ss.getSheetByName("තොග චලනයන්");
    const reqData=reqSheet.getDataRange().getValues(),reqCol=headerMap_(reqData[0]);
    const reqIndex=reqData.findIndex(function(row,i){return i>0&&String(row[reqCol["ඉල්ලුම් අංකය"]]).trim()===requestNo&&String(row[reqCol["රෙදිපිළි වර්ගය"]]).trim()===clothingType;});
    if(reqIndex<1)throw new Error("අදාළ සෙබළාගේ රෙදිපිළි ඉල්ලීම හමු නොවීය.");
    const reqRow=reqData[reqIndex];
    if(String(reqRow[reqCol["නිකුත් කිරීම සම්පූර්ණයි"]]||"").trim()==="ඔව්")throw new Error("මෙම රෙදිපිළි වර්ගය දැනටමත් භාරදී අවසන්.");
    const approvalData=approvalSheet.getDataRange().getValues(),approvalCol=headerMap_(approvalData[0]);
    const approvalRow=approvalData.slice(1).find(function(row){
      return String(row[approvalCol["ඉල්ලුම් අංකය"]]).trim()===requestNo&&String(row[approvalCol["රෙදිපිළි වර්ගය"]]).trim()===clothingType&&String(row[approvalCol["තීරණය"]]).trim()==="අනුමත කර ඇත";
    });
    if(!approvalRow)throw new Error("මෙම රෙදිපිළි වර්ගය QM විසින් අනුමත කර නැත.");
    const approvedQty=Number(approvalRow[approvalCol["අනුමත ප්‍රමාණය"]]);
    if(!(approvedQty>0))throw new Error("අනුමත ප්‍රමාණය නිවැරදි නැත.");
    const receiptData=receiptSheet.getDataRange().getValues(),receiptCol=headerMap_(receiptData[0]);
    const movementData=movementSheet.getDataRange().getValues(),movementCol=headerMap_(movementData[0]);
    const batches=receiptData.slice(1).map(function(row,i){return{
      rowNumber:i+2,date:row[receiptCol["දිනය"]] instanceof Date?row[receiptCol["දිනය"]].getTime():new Date(row[receiptCol["දිනය"]]).getTime(),
      receiptNo:String(row[receiptCol["ලැබීම් අංකය"]]||""),type:String(row[receiptCol["රෙදිපිළි වර්ගය"]]||"").trim(),
      qty:Number(row[receiptCol["ලැබුණු ප්‍රමාණයෙන් තොගයට එක්කළ ප්‍රමාණය"]])||0
    };}).filter(function(batch){return batch.type===clothingType&&batch.qty>0;}).sort(function(a,b){return(a.date||0)-(b.date||0)||a.rowNumber-b.rowNumber;});
    const usedByBatch={};
    movementData.slice(1).forEach(function(row){const receiptNo=String(row[movementCol["ලැබීම් අංකය"]]||"");if(receiptNo&&String(row[movementCol["රෙදිපිළි වර්ගය"]]||"").trim()===clothingType)usedByBatch[receiptNo]=(usedByBatch[receiptNo]||0)+(Number(row[movementCol["නිකුත් ප්‍රමාණය"]])||0);});
    const allocations=[];let remaining=approvedQty;
    batches.forEach(function(batch){if(remaining<=0)return;const available=Math.max(0,batch.qty-(usedByBatch[batch.receiptNo]||0));const take=Math.min(available,remaining);if(take>0){allocations.push({batch:batch,qty:take});remaining-=take;}});
    if(remaining>0)throw new Error("ප්‍රමාණවත් තොගයක් නැත. අවශ්‍ය ප්‍රමාණය: "+approvedQty+", හිඟය: "+remaining);
    const now=new Date(),regNo=String(approvalRow[approvalCol["රෙජි අංකය"]]||reqRow[reqCol["රෙජි අංකය"]]||""),soldierName=String(reqRow[reqCol["නම"]]||"");
    const issueNo="ISS-"+Utilities.formatDate(now,Session.getScriptTimeZone(),"yyyyMMdd-HHmmss")+"-"+Utilities.getUuid().substring(0,4).toUpperCase();
    allocations.forEach(function(allocation){appendSheetRecord("තොග චලනයන්",{
      "චලන අංකය":issueNo+"-"+allocation.batch.receiptNo,"දිනය":now,"රෙදිපිළි වර්ගය":clothingType,"චලන වර්ගය":"නිකුත් කිරීම",
      "ලැබීම් අංකය":allocation.batch.receiptNo,"ඉල්ලුම් අංකය":requestNo,"රෙජි අංකය":regNo,
      "ඇතුළත් ප්‍රමාණය":0,"නිකුත් ප්‍රමාණය":allocation.qty,
      "ඉතිරි ප්‍රමාණය":allocation.batch.qty-(usedByBatch[allocation.batch.receiptNo]||0)-allocation.qty,
      "FIFO කාණ්ඩය":allocation.batch.receiptNo,"සටහන්":"QM අනුමැතියෙන් පසු සැබෑ භාරදීම"
    });});
    appendSheetRecord("සැබෑ නිකුත් කිරීම්",{
      "නිකුත් අංකය":issueNo,"දිනය":now,"ඉල්ලුම් අංකය":requestNo,"රෙජි අංකය":regNo,
      "නියමිත සෙබළාගේ නම":soldierName,"රෙදිපිළි වර්ගය":clothingType,"නිකුත් කළ ප්‍රමාණය":approvedQty,
      "භාරගත් රෙජි අංකය":regNo,"භාරගත් පුද්ගලයාගේ නම":soldierName,
      "භාරදීම සටහන් කළේ":issuedBy,"සටහන්":"QM අනුමත කළ ප්‍රමාණය සම්පූර්ණයෙන් භාර දෙන ලදී."
    });
    reqSheet.getRange(reqIndex+1,reqCol["සෙබළා රෙදිපිළි ලබාගෙන ඇත"]+1).setValue("ඔව්");
    reqSheet.getRange(reqIndex+1,reqCol["නිකුත් කිරීම සම්පූර්ණයි"]+1).setValue("ඔව්");
    SpreadsheetApp.flush();
    return{success:true,requestNo:requestNo,issueNo:issueNo,issuedQty:approvedQty,clothingType:clothingType};
  } finally {lock.releaseLock();}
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
    const role = getQ03RoleFromKey_(params.accessKey);
    assertQ03RolePermission_(role, action, "GET");
    if (action === "whoAmI") {
      result = { success: true, data: { role: role } };
    } else if (action === "dashboardSummary") {
      result = { success: true, data: getDashboardSummary() };
    } else if (action === "getSoldierRegister") {
      result = { success: true, data: getSoldierRegister() };
    } else if (action === "searchSoldiers") {
      result = { success: true, data: searchSoldiersByRegNo(params.q || "") };
    } else if (action === "clothingTypeOptions") {
      result = { success: true, data: getClothingTypeOptions() };
    } else if (action === "bulkReceiptRequestOptions") {
      result = { success: true, data: getBulkReceiptRequestOptions() };
    } else if (action === "requestedClothingTypeOptions") {
      result = { success: true, data: getRequestedClothingTypeOptions() };
    } else if (action === "availableClothingTypes") {
      result = { success: true, data: getAvailableClothingTypes() };
    } else if (action === "clothingReceiptHistory") {
      result = { success: true, data: getClothingReceiptHistory() };
    } else if (action === "bulkRequestHistory") {
      result = { success: true, data: getBulkClothingRequestHistory() };
    } else if (action === "issueRequestHistory") {
      result = { success: true, data: getClothingIssueRequestHistory() };
    } else if (action === "ledger2ReturnHistory") {
      result = { success: true, data: getLedger2ReturnHistory() };
    } else if (action === "ledger3ReturnHistory") {
      result = { success: true, data: getLedger3ReturnHistory() };
    } else if (action === "rqIssueQueue") {
      result = { success: true, data: getIssueWorkflowRows_("rq") };
    } else if (action === "qmIssueQueue") {
      result = { success: true, data: getIssueWorkflowRows_("qm") };
    } else if (action === "approvedIssueReports") {
      result = { success: true, data: getIssueWorkflowRows_("approved") };
    } else if (action === "actualClothingIssueHistory") {
      result = { success: true, data: getActualClothingIssueHistory() };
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
    const whatsapp = String(params.whatsapp || "").trim();
    if (whatsapp) {
      if (!/^[+0-9()\\-\\s]{7,20}$/.test(whatsapp)) throw new Error("WhatsApp අංකය නිවැරදිව ඇතුළත් කරන්න.");
      const soldierSheet = getDatabase_().getSheetByName("යුආඋ 01 පත්");
      const soldierValues = soldierSheet.getDataRange().getValues();
      const soldierHeaders = soldierValues[0].map(function(h) { return String(h).trim(); });
      const whatsappCol = soldierHeaders.indexOf("WhatsApp අංකය") + 1;
      const regCol = soldierHeaders.indexOf("රෙජි අංකය");
      if (!whatsappCol || regCol < 0) throw new Error("සෙබළුන් ලියාපදිංචි පත්‍රයේ WhatsApp අංකය හෝ රෙජි අංකය තීරුව හමු නොවීය.");
      const soldierIndex = soldierValues.findIndex(function(row, index) { return index > 0 && String(row[regCol] || "").trim() === regNo; });
      if (soldierIndex < 1) throw new Error("සෙබළාගේ ලියාපදිංචි වාර්තාව හමු නොවීය.");
      soldierSheet.getRange(soldierIndex + 1, whatsappCol).setValue(whatsapp);
    }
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


function getActualClothingIssueHistory() {
  const rows=getSheetRows("සැබෑ නිකුත් කිරීම්");
  return rows.map(function(row) {
    const date=row["දිනය"];
    return {
      issueNo:String(row["නිකුත් අංකය"]||""),
      date:date instanceof Date?Utilities.formatDate(date,Session.getScriptTimeZone(),"dd/MM/yyyy"):String(date||""),
      regNo:String(row["භාරගත් රෙජි අංකය"]||row["රෙජි අංකය"]||""),
      name:String(row["භාරගත් පුද්ගලයාගේ නම"]||row["නියමිත සෙබළාගේ නම"]||""),
      clothingType:String(row["රෙදිපිළි වර්ගය"]||""),
      quantity:Number(row["නිකුත් කළ ප්‍රමාණය"])||0
    };
  }).filter(function(row){return row.issueNo&&row.clothingType&&row.quantity>0;}).reverse();
}

function getClothingIssueRequestHistory() {
  return getSheetRows("රෙදිපිළි ඉල්ලුම්").slice(-200).reverse().map(function(row) {
    const date = row["දිනය"] instanceof Date ? Utilities.formatDate(row["දිනය"], Session.getScriptTimeZone(), "dd/MM/yyyy") : String(row["දිනය"] || "");
    return { requestNo: row["ඉල්ලුම් අංකය"] || "", date: date, regNo: row["රෙජි අංකය"] || "", rank: row["නිලය"] || "",
      name: row["නම"] || "", clothingType: row["රෙදිපිළි වර්ගය"] || "", quantity: row["ඉල්ලුම් කළ ප්‍රමාණය"] || "", status: row["RQ නිර්දේශ තත්ත්වය"] || "", qmStatus: row["QM අනුමැති තත්ත්වය"] || "" };
  });
}


/** Unit-level bulk clothing requisitions; kept separate from individual soldier issue requests. */

/** Returns individual soldier clothing requests in the correct RQ/QM/operator queue. */
function getIssueWorkflowRows_(mode) {
  const ss=getDatabase_(),sh=ss.getSheetByName("රෙදිපිළි ඉල්ලුම්");
  if(!sh)throw new Error("රෙදිපිළි ඉල්ලුම් පත්‍රය හමු නොවීය.");
  const values=sh.getDataRange().getValues();if(values.length<2)return [];
  const col=headerMap_(values[0]),rqRows=getSheetRows("RQ නිර්දේශ"),qmRows=getSheetRows("QM අනුමැති");
  const soldiers=getSoldierRegister(),soldierMap={};soldiers.forEach(s=>soldierMap[String(s.regNo).trim()]=s);
  return values.slice(1).map(function(row){
    const requestNo=String(row[col["ඉල්ලුම් අංකය"]]||"").trim();
    const clothingType=String(row[col["රෙදිපිළි වර්ගය"]]||"").trim();
    if(!requestNo||!clothingType)return null;
    const rqStatus=String(row[col["RQ නිර්දේශ තත්ත්වය"]]||"").trim();
    const qmStatus=String(row[col["QM අනුමැති තත්ත්වය"]]||"").trim();
    const completed=String(row[col["නිකුත් කිරීම සම්පූර්ණයි"]]||"").trim()==="ඔව්";
    if(mode==="rq"&&rqStatus!=="RQ වෙත යවා ඇත")return null;
    if(mode==="qm"&&(rqStatus!=="නිර්දේශ කර ඇත"||qmStatus!=="QM අනුමැතිය බලාපොරොත්තුවෙන්"))return null;
    if(mode==="approved"&&!((qmStatus==="අනුමත කර ඇත"&&!completed)||qmStatus==="ප්‍රතික්ෂේප කර ඇත"))return null;
    const regNo=String(row[col["රෙජි අංකය"]]||"").trim();
    const rq=rqRows.filter(x=>String(x["ඉල්ලුම් අංකය"]).trim()===requestNo&&String(x["රෙදිපිළි වර්ගය"]).trim()===clothingType).slice(-1)[0]||{};
    const qm=qmRows.filter(x=>String(x["ඉල්ලුම් අංකය"]).trim()===requestNo&&String(x["රෙදිපිළි වර්ගය"]).trim()===clothingType).slice(-1)[0]||{};
    const soldier=soldierMap[regNo]||{},date=row[col["දිනය"]];
    return {
      requestNo:requestNo,
      date:date instanceof Date?Utilities.formatDate(date,Session.getScriptTimeZone(),"dd/MM/yyyy"):String(date||""),
      regNo:regNo,rank:String(row[col["නිලය"]]||""),name:String(row[col["නම"]]||""),
      clothingType:clothingType,quantity:Number(row[col["ඉල්ලුම් කළ ප්‍රමාණය"]])||0,
      status:rqStatus,qmStatus:qmStatus,
      recommendedQty:Number(rq["නිර්දේශිත ප්‍රමාණය"])||0,
      approvedQty:Number(qm["අනුමත ප්‍රමාණය"])||0,
      whatsapp:String(soldier.whatsapp||""),completed:completed
    };
  }).filter(Boolean).reverse();
}

/** Record RQ's decision for one clothing line only; no stock movement occurs. */
function saveRqRecommendation_(params) {
  const requestNo=String(params.requestNo||"").trim(),type=String(params.clothingType||"").trim();
  const qty=Number(params.recommendedQty),decision=String(params.decision||"").trim(),officer=String(params.officer||"").trim();
  if(!requestNo||!type||!officer||["නිර්දේශ කර ඇත","නිර්දේශ නොකළේය"].indexOf(decision)<0)throw new Error("RQ තීරණයේ තොරතුරු අසම්පූර්ණයි.");
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const sh=getDatabase_().getSheetByName("රෙදිපිළි ඉල්ලුම්"),values=sh.getDataRange().getValues(),col=headerMap_(values[0]);
    const index=values.findIndex(function(row,i){return i>0&&String(row[col["ඉල්ලුම් අංකය"]]).trim()===requestNo&&String(row[col["රෙදිපිළි වර්ගය"]]).trim()===type&&String(row[col["RQ නිර්දේශ තත්ත්වය"]]).trim()==="RQ වෙත යවා ඇත";});
    if(index<1)throw new Error("RQ වෙත යොමු කළ ඉල්ලීම හමු නොවීය හෝ දැනටමත් තීරණය කර ඇත.");
    const requested=Number(values[index][col["ඉල්ලුම් කළ ප්‍රමාණය"]])||0;
    if(decision==="නිර්දේශ කර ඇත"&&(!Number.isInteger(qty)||qty<1||qty>requested))throw new Error("නිර්දේශිත ප්‍රමාණය ඉල්ලූ ප්‍රමාණයට වඩා වැඩි විය නොහැක.");
    const now=new Date();
    appendSheetRecord("RQ නිර්දේශ",{
      "නිර්දේශ අංකය":"RQ-"+Utilities.getUuid().substring(0,8),
      "ඉල්ලුම් අංකය":requestNo,"රෙජි අංකය":values[index][col["රෙජි අංකය"]],
      "රෙදිපිළි වර්ගය":type,"නිර්දේශිත ප්‍රමාණය":decision==="නිර්දේශ කර ඇත"?qty:0,
      "තීරණය":decision,"නිර්දේශ කළේ":officer,"දිනය":now,"සටහන්":""
    });
    sh.getRange(index+1,col["RQ නිර්දේශ තත්ත්වය"]+1).setValue(decision);
    sh.getRange(index+1,col["RQ නිර්දේශ කළ දිනය"]+1).setValue(now);
    sh.getRange(index+1,col["QM අනුමැති තත්ත්වය"]+1).setValue(decision==="නිර්දේශ කර ඇත"?"QM අනුමැතිය බලාපොරොත්තුවෙන්":"RQ විසින් නිර්දේශ නොකළේය");
    SpreadsheetApp.flush();return {success:true};
  } finally {lock.releaseLock();}
}

/** Record QM's decision for an RQ-recommended clothing line; stock remains unchanged. */
function saveQmApproval_(params) {
  const requestNo=String(params.requestNo||"").trim(),type=String(params.clothingType||"").trim();
  const qty=Number(params.approvedQty),decision=String(params.decision||"").trim(),officer=String(params.officer||"").trim();
  if(!requestNo||!type||!officer||["අනුමත කර ඇත","ප්‍රතික්ෂේප කර ඇත"].indexOf(decision)<0)throw new Error("QM තීරණයේ තොරතුරු අසම්පූර්ණයි.");
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const sh=getDatabase_().getSheetByName("රෙදිපිළි ඉල්ලුම්"),values=sh.getDataRange().getValues(),col=headerMap_(values[0]);
    const index=values.findIndex(function(row,i){return i>0&&String(row[col["ඉල්ලුම් අංකය"]]).trim()===requestNo&&String(row[col["රෙදිපිළි වර්ගය"]]).trim()===type&&String(row[col["RQ නිර්දේශ තත්ත්වය"]]).trim()==="නිර්දේශ කර ඇත"&&String(row[col["QM අනුමැති තත්ත්වය"]]||"").trim()==="QM අනුමැතිය බලාපොරොත්තුවෙන්";});
    if(index<1)throw new Error("QM සඳහා RQ නිර්දේශිත ඉල්ලීම හමු නොවීය හෝ දැනටමත් තීරණය කර ඇත.");
    const rq=getSheetRows("RQ නිර්දේශ").filter(x=>String(x["ඉල්ලුම් අංකය"]).trim()===requestNo&&String(x["රෙදිපිළි වර්ගය"]).trim()===type).slice(-1)[0]||{};
    const max=Number(rq["නිර්දේශිත ප්‍රමාණය"])||0;
    if(decision==="අනුමත කර ඇත"&&(!Number.isInteger(qty)||qty<1||qty>max))throw new Error("අනුමත ප්‍රමාණය RQ නිර්දේශිත ප්‍රමාණයට වඩා වැඩි විය නොහැක.");
    const now=new Date();
    appendSheetRecord("QM අනුමැති",{
      "අනුමැති අංකය":"QM-"+Utilities.getUuid().substring(0,8),
      "ඉල්ලුම් අංකය":requestNo,"රෙජි අංකය":values[index][col["රෙජි අංකය"]],
      "රෙදිපිළි වර්ගය":type,"අනුමත ප්‍රමාණය":decision==="අනුමත කර ඇත"?qty:0,
      "තීරණය":decision,"අනුමත කළේ":officer,"දිනය":now,"සටහන්":""
    });
    sh.getRange(index+1,col["QM අනුමැති තත්ත්වය"]+1).setValue(decision);
    sh.getRange(index+1,col["QM අනුමත කළ දිනය"]+1).setValue(now);
    SpreadsheetApp.flush();return {success:true};
  } finally {lock.releaseLock();}
}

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
function saveLedger2Return_(params) {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const dateText=String(params.date||"").trim(),regNo=String(params.regNo||"").trim(),rank=String(params.rank||"").trim(),name=String(params.name||"").trim(),itemType=String(params.itemType||"").trim(),quantity=Number(params.quantity),notes=String(params.notes||"").trim();
    if(!dateText||!regNo||!rank||!name||!itemType||!Number.isInteger(quantity)||quantity<1)throw new Error("දිනය, සෙබළාගේ විස්තර, රෙදිපිළි වර්ගය සහ නිවැරදි ප්‍රමාණය ඇතුළත් කරන්න.");
    const soldier=getSoldierByRegNo(regNo);if(!soldier)throw new Error("මෙම රෙජි අංකය යුආඋ 01 පත් ලියාපදිංචියේ හමු නොවීය.");
    if(String(soldier.rank||"").trim()!==rank||String(soldier.name||"").trim()!==name)throw new Error("සෙබළාගේ නිලය සහ නම ලියාපදිංචි දත්ත සමඟ නොගැළපේ. නැවත සෙබළා තෝරන්න.");
    const parts=dateText.split("-");if(parts.length!==3)throw new Error("දිනය නිවැරදිව ඇතුළත් කරන්න.");
    const returnDate=new Date(Number(parts[0]),Number(parts[1])-1,Number(parts[2]));if(isNaN(returnDate.getTime())||returnDate.getFullYear()!==Number(parts[0])||returnDate.getMonth()!==Number(parts[1])-1||returnDate.getDate()!==Number(parts[2]))throw new Error("දිනය නිවැරදි නොවේ.");
    const sheet=getDatabase_().getSheetByName("රෙදිපිළි II භාරගැනීම්");if(!sheet)throw new Error("රෙදිපිළි II භාරගැනීම් පත්‍රය හමු නොවීය.");
    const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String),col=headerMap_(headers),required=["භාරගත් අංකය","දිනය","රෙජි අංකය","නිලය","නම","රෙදිපිළි වර්ගය","ප්‍රමාණය","සටහන්","ඇතුළත් කළේ"],missing=required.filter(h=>col[h]===undefined);if(missing.length)throw new Error("රෙදිපිළි II පත්‍රයේ අවශ්‍ය තීරු නොමැත: "+missing.join(", "));
    const now=new Date(),returnNo="L2-"+Utilities.formatDate(now,Session.getScriptTimeZone(),"yyyyMMdd-HHmmss")+"-"+Utilities.getUuid().substring(0,4).toUpperCase(),row=new Array(headers.length).fill("");
    row[col["භාරගත් අංකය"]]=returnNo;row[col["දිනය"]]=returnDate;row[col["රෙජි අංකය"]]=regNo;row[col["නිලය"]]=rank;row[col["නම"]]=name;row[col["රෙදිපිළි වර්ගය"]]=itemType;row[col["ප්‍රමාණය"]]=quantity;row[col["සටහන්"]]=notes;row[col["ඇතුළත් කළේ"]]=Session.getActiveUser().getEmail()||"Computer Operator";
    sheet.getRange(sheet.getLastRow()+1,1,1,row.length).setValues([row]);SpreadsheetApp.flush();return {success:true,returnNo:returnNo};
  } finally {lock.releaseLock();}
}
function getLedger2ReturnHistory() {
  const sheet=getDatabase_().getSheetByName("රෙදිපිළි II භාරගැනීම්");if(!sheet)throw new Error("රෙදිපිළි II භාරගැනීම් පත්‍රය හමු නොවීය.");
  const values=sheet.getDataRange().getValues();if(values.length<2)return [];const col=headerMap_(values[0]),required=["භාරගත් අංකය","දිනය","රෙජි අංකය","නිලය","නම","රෙදිපිළි වර්ගය","ප්‍රමාණය"],missing=required.filter(h=>col[h]===undefined);if(missing.length)throw new Error("රෙදිපිළි II පත්‍රයේ අවශ්‍ය තීරු නොමැත: "+missing.join(", "));
  return values.slice(1).filter(row=>String(row[col["භාරගත් අංකය"]]||"").trim()).reverse().map(row=>{const d=row[col["දිනය"]];return {returnNo:String(row[col["භාරගත් අංකය"]]||""),date:d instanceof Date?Utilities.formatDate(d,Session.getScriptTimeZone(),"dd/MM/yyyy"):String(d||""),regNo:String(row[col["රෙජි අංකය"]]||""),rank:String(row[col["නිලය"]]||""),name:String(row[col["නම"]]||""),itemType:String(row[col["රෙදිපිළි වර්ගය"]]||""),quantity:Number(row[col["ප්‍රමාණය"]])||0};});
}

function saveLedger3Return_(params) {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const dateText=String(params.date||"").trim(),regNo=String(params.regNo||"").trim(),rank=String(params.rank||"").trim(),name=String(params.name||"").trim(),itemType=String(params.itemType||"").trim(),quantity=Number(params.quantity),notes=String(params.notes||"").trim();
    if(!dateText||!regNo||!rank||!name||!itemType||!Number.isInteger(quantity)||quantity<1)throw new Error("දිනය, සෙබළාගේ විස්තර, භාණ්ඩ වර්ගය සහ නිවැරදි ප්‍රමාණය ඇතුළත් කරන්න.");
    const soldier=getSoldierByRegNo(regNo);if(!soldier)throw new Error("මෙම රෙජි අංකය යුආඋ 01 පත් ලියාපදිංචියේ හමු නොවීය.");
    if(String(soldier.rank||"").trim()!==rank||String(soldier.name||"").trim()!==name)throw new Error("සෙබළාගේ නිලය සහ නම ලියාපදිංචි දත්ත සමඟ නොගැළපේ. නැවත සෙබළා තෝරන්න.");
    const parts=dateText.split("-");if(parts.length!==3)throw new Error("දිනය නිවැරදිව ඇතුළත් කරන්න.");
    const returnDate=new Date(Number(parts[0]),Number(parts[1])-1,Number(parts[2]));if(isNaN(returnDate.getTime())||returnDate.getFullYear()!==Number(parts[0])||returnDate.getMonth()!==Number(parts[1])-1||returnDate.getDate()!==Number(parts[2]))throw new Error("දිනය නිවැරදි නොවේ.");
    const sheet=getDatabase_().getSheetByName("රෙදිපිළි III භාරගැනීම්");if(!sheet)throw new Error("රෙදිපිළි III භාරගැනීම් පත්‍රය හමු නොවීය.");
    const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String),col=headerMap_(headers),required=["භාරගත් අංකය","දිනය","රෙජි අංකය","නිලය","නම","භාණ්ඩ වර්ගය","ප්‍රමාණය","සටහන්","ඇතුළත් කළේ"],missing=required.filter(h=>col[h]===undefined);if(missing.length)throw new Error("රෙදිපිළි III පත්‍රයේ අවශ්‍ය තීරු නොමැත: "+missing.join(", "));
    const now=new Date(),returnNo="L3-"+Utilities.formatDate(now,Session.getScriptTimeZone(),"yyyyMMdd-HHmmss")+"-"+Utilities.getUuid().substring(0,4).toUpperCase(),row=new Array(headers.length).fill("");
    row[col["භාරගත් අංකය"]]=returnNo;row[col["දිනය"]]=returnDate;row[col["රෙජි අංකය"]]=regNo;row[col["නිලය"]]=rank;row[col["නම"]]=name;row[col["භාණ්ඩ වර්ගය"]]=itemType;row[col["ප්‍රමාණය"]]=quantity;row[col["සටහන්"]]=notes;row[col["ඇතුළත් කළේ"]]=Session.getActiveUser().getEmail()||"Computer Operator";
    sheet.getRange(sheet.getLastRow()+1,1,1,row.length).setValues([row]);SpreadsheetApp.flush();return {success:true,returnNo:returnNo};
  } finally {lock.releaseLock();}
}
function getLedger3ReturnHistory() {
  const sheet=getDatabase_().getSheetByName("රෙදිපිළි III භාරගැනීම්");if(!sheet)throw new Error("රෙදිපිළි III භාරගැනීම් පත්‍රය හමු නොවීය.");
  const values=sheet.getDataRange().getValues();if(values.length<2)return [];const col=headerMap_(values[0]),required=["භාරගත් අංකය","දිනය","රෙජි අංකය","නිලය","නම","භාණ්ඩ වර්ගය","ප්‍රමාණය"],missing=required.filter(h=>col[h]===undefined);if(missing.length)throw new Error("රෙදිපිළි III පත්‍රයේ අවශ්‍ය තීරු නොමැත: "+missing.join(", "));
  return values.slice(1).filter(row=>String(row[col["භාරගත් අංකය"]]||"").trim()).reverse().map(row=>{const d=row[col["දිනය"]];return {returnNo:String(row[col["භාරගත් අංකය"]]||""),date:d instanceof Date?Utilities.formatDate(d,Session.getScriptTimeZone(),"dd/MM/yyyy"):String(d||""),regNo:String(row[col["රෙජි අංකය"]]||""),rank:String(row[col["නිලය"]]||""),name:String(row[col["නම"]]||""),itemType:String(row[col["භාණ්ඩ වර්ගය"]]||""),quantity:Number(row[col["ප්‍රමාණය"]])||0};});
}

function saveClothingReceipt_(params) {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const requestNo=String(params.requestNo||"").trim(),clothingType=String(params.clothingType||"").trim();
    const dateText=String(params.date||"").trim(),orderedQty=Number(params.orderedQty),receivedQty=Number(params.receivedQty),notes=String(params.notes||"").trim();
    if(!requestNo||!clothingType||!dateText||!Number.isInteger(receivedQty)||receivedQty<1)throw new Error("අවශ්‍ය සියලු විස්තර සහ ලැබුණු ධන පූර්ණ සංඛ්‍යා ප්‍රමාණයක් ඇතුළත් කරන්න.");
    const requestLine=getBulkReceiptRequestOptions().find(function(x){return x.requestNo===requestNo&&x.clothingType===clothingType;});
    if(!requestLine)throw new Error("තෝරාගත් ඉල්ලුම් අංකයට අදාළ රෙදිපිළි වර්ගය හමු නොවීය.");
    if(Number(requestLine.requestedQty)!==orderedQty)throw new Error("ඉල්ලූ ප්‍රමාණය ඉල්ලීම් පත්‍රයේ දත්ත සමඟ නොගැළපේ. නැවත තෝරන්න.");
    const parts=dateText.split("-");if(parts.length!==3)throw new Error("දිනය නිවැරදිව ඇතුළත් කරන්න.");
    const receiptDate=new Date(Number(parts[0]),Number(parts[1])-1,Number(parts[2]));if(isNaN(receiptDate.getTime()))throw new Error("දිනය නිවැරදි නොවේ.");
    const ss=getDatabase_(),receiptSheet=ss.getSheetByName("රෙදිපිළි ලැබීම්"),movementSheet=ss.getSheetByName("තොග චලනයන්");
    if(!receiptSheet||!movementSheet)throw new Error("ලැබීම් හෝ තොග චලන පත්‍රය හමු නොවීය.");
    const now=new Date(),receiptNo="REC-"+Utilities.formatDate(now,Session.getScriptTimeZone(),"yyyyMMdd-HHmmss")+"-"+Utilities.getUuid().substring(0,4).toUpperCase();
    const rh=receiptSheet.getRange(1,1,1,receiptSheet.getLastColumn()).getValues()[0],rm=headerMap_(rh),rr=new Array(rh.length).fill("");
    rr[rm["ලැබීම් අංකය"]]=receiptNo;rr[rm["දිනය"]]=receiptDate;rr[rm["ඉල්ලුම් අංකය"]]=requestNo;rr[rm["රෙදිපිළි වර්ගය"]]=clothingType;
    rr[rm["ඉල්ලුම් කළ ප්‍රමාණය"]]=orderedQty;rr[rm["සැබෑවට ලැබුණු ප්‍රමාණය"]]=receivedQty;rr[rm["ලැබුණු ප්‍රමාණයෙන් තොගයට එක්කළ ප්‍රමාණය"]]=receivedQty;
    rr[rm["සටහන්"]]=notes;rr[rm["ඇතුළත් කළේ"]]=Session.getActiveUser().getEmail()||"Computer Operator";
    const mh=movementSheet.getRange(1,1,1,movementSheet.getLastColumn()).getValues()[0],mm=headerMap_(mh),mr=new Array(mh.length).fill("");
    const previous=getAvailableClothingTypes().reduce(function(sum,x){return sum+(x.clothingType===clothingType?x.availableQty:0);},0);
    mr[mm["චලන අංකය"]]=receiptNo;mr[mm["දිනය"]]=receiptDate;mr[mm["රෙදිපිළි වර්ගය"]]=clothingType;mr[mm["චලන වර්ගය"]]="ලැබීම";
    mr[mm["ලැබීම් අංකය"]]=receiptNo;mr[mm["ඉල්ලුම් අංකය"]]=requestNo;mr[mm["ඇතුළත් ප්‍රමාණය"]]=receivedQty;mr[mm["නිකුත් ප්‍රමාණය"]]=0;
    mr[mm["ඉතිරි ප්‍රමාණය"]]=previous+receivedQty;mr[mm["FIFO කාණ්ඩය"]]=receiptNo;mr[mm["සටහන්"]]=notes||"තොග රෙදිපිළි ලැබීම";
    receiptSheet.getRange(receiptSheet.getLastRow()+1,1,1,rr.length).setValues([rr]);
    movementSheet.getRange(movementSheet.getLastRow()+1,1,1,mr.length).setValues([mr]);
    SpreadsheetApp.flush();return {success:true,receiptNo:receiptNo,receivedQty:receivedQty};
  } finally {lock.releaseLock();}
}

function saveBulkClothingRequest_(params) {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const requestNo=String(params.requestNo||"").trim(),location=String(params.location||"").trim(),date=String(params.date||"").trim(),notes=String(params.notes||"").trim();
    if(!requestNo||!location||!date)throw new Error("ඉල්ලුම් අංකය, දිනය සහ ඉල්ලුම් කරන ස්ථානය අවශ්‍යයි.");
    if(requestNo.length>100)throw new Error("ඉල්ලුම් අංකය අක්ෂර 100කට වඩා දිගු විය නොහැක.");
    let items;try{items=JSON.parse(String(params.items||"[]"));}catch(e){throw new Error("රෙදිපිළි ලැයිස්තුව කියවිය නොහැක.");}
    if(!Array.isArray(items)||items.length<1||items.length>10)throw new Error("රෙදිපිළි වර්ග 1 සිට 10 දක්වා ඇතුළත් කරන්න.");
    const clean=items.map(function(x){const type=String(x.clothingType||"").trim(),qty=Number(x.quantity);if(!type||!Number.isInteger(qty)||qty<1)throw new Error("සෑම රෙදිපිළි වර්ගයකටම නිවැරදි ප්‍රමාණයක් ඇතුළත් කරන්න.");return {type:type,qty:qty};});
    const sheet=ensureBulkRequestSheet_(),now=new Date(),existing=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,1).getDisplayValues().flat():[];
    if(existing.some(function(value){return String(value).trim().toLowerCase()===requestNo.toLowerCase();}))throw new Error("මෙම ඉල්ලුම් අංකය දැනටමත් සටහන් කර ඇත. වෙනත් අංකයක් ඇතුළත් කරන්න.");
    sheet.getRange(sheet.getLastRow()+1,1,clean.length,8).setValues(clean.map(function(x){return [requestNo,new Date(date+"T00:00:00"),location,x.type,x.qty,"සටහන් කර ඇත",notes,now];}));
    SpreadsheetApp.flush();return {success:true,requestNo:requestNo,itemCount:clean.length};
  } finally {lock.releaseLock();}
}

function getClothingReceiptHistory() {
  const sheet=getDatabase_().getSheetByName("රෙදිපිළි ලැබීම්");
  if(!sheet) throw new Error("රෙදිපිළි ලැබීම් පත්‍රය හමු නොවීය.");
  const values=sheet.getDataRange().getValues();
  if(values.length<2) return [];
  const col=headerMap_(values[0]);
  const required=["ලැබීම් අංකය","දිනය","රෙදිපිළි වර්ගය","ඉල්ලුම් කළ ප්‍රමාණය","සැබෑවට ලැබුණු ප්‍රමාණය","ලැබුණු ප්‍රමාණයෙන් තොගයට එක්කළ ප්‍රමාණය"];
  const missing=required.filter(function(h){return col[h]===undefined;});
  if(missing.length) throw new Error("ලැබීම් පත්‍රයේ අවශ්‍ය තීරු නොමැත: "+missing.join(", "));
  return values.slice(1).filter(function(row){return String(row[col["ලැබීම් අංකය"]]||"").trim();}).reverse().map(function(row){
    const d=row[col["දිනය"]];
    return {
      receiptNo:String(row[col["ලැබීම් අංකය"]]||""),
      date:d instanceof Date?Utilities.formatDate(d,Session.getScriptTimeZone(),"dd/MM/yyyy"):String(d||""),
      clothingType:String(row[col["රෙදිපිළි වර්ගය"]]||""),
      orderedQty:Number(row[col["ඉල්ලුම් කළ ප්‍රමාණය"]])||0,
      receivedQty:Number(row[col["සැබෑවට ලැබුණු ප්‍රමාණය"]])||0,
      stockQty:Number(row[col["ලැබුණු ප්‍රමාණයෙන් තොගයට එක්කළ ප්‍රමාණය"]])||0
    };
  });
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
  const requestId = String(params.token || params.requestId || "");
  const action = String(params.action || "");
  let result;
  try {
    const role = getQ03RoleFromKey_(params.accessKey);
    assertQ03RolePermission_(role, action, "POST");
    if (action === "addSoldier") {
      result = addSoldier_(params);
    } else if (action === "saveLedger2Return") {
      result = saveLedger2Return_(params);
    } else if (action === "saveLedger3Return") {
      result = saveLedger3Return_(params);
    } else if (action === "saveClothingReceipt") {
      result = saveClothingReceipt_(params);
    } else if (action === "submitBulkClothingRequest") {
      result = saveBulkClothingRequest_(params);
    } else if (action === "submitClothingRequest") {
      result = saveClothingIssueRequest_(params);
    } else if (action === "updateSoldierRegister") {
      result = updateSoldierRegister_(params);
    } else if (action === "recommendClothingIssue") {
      result = saveRqRecommendation_(params);
    } else if (action === "approveClothingIssue") {
      result = saveQmApproval_(params);
    } else if (action === "completeClothingIssue") {
      result = completeApprovedIssue(params.requestNo, params.issuedBy, params.clothingType);
    } else {
      throw new Error("නොදන්නා දත්ත සුරැකීමේ ක්‍රියාවකි.");
    }
  } catch (err) {
    result = { success: false, error: String(err && err.message ? err.message : err) };
  }
  const payload = JSON.stringify({ token: requestId, result: result }).replace(/</g, "\\u003c");
  return HtmlService.createHtmlOutput('<!doctype html><html><body><script>window.top.postMessage(' + payload + ', "*");</script></body></html>')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Register a new soldier in the existing soldier register without resetting any sheet data. */
function addSoldier_(params) {
  const regNo = String(params.regNo || "").trim();
  const rank = String(params.rank || "").trim();
  const name = String(params.name || "").trim();
  const whatsapp = String(params.whatsapp || "").trim();
  const servicePlace = String(params.servicePlace || "").trim();
  const serviceStatus = String(params.serviceStatus || "").trim();
  const formHeld = String(params.formHeld || "").trim();
  const notes = String(params.notes || "").trim();

  if (!regNo || !rank || !name) throw new Error("රෙජි අංකය, නිලය සහ සම්පූර්ණ නම අනිවාර්යයි.");
  if (whatsapp.length > 30) throw new Error("WhatsApp අංකය අක්ෂර 30කට වඩා දිගු විය නොහැක.");
  if (notes.length > 1000) throw new Error("සටහන් අක්ෂර 1000කට වඩා දිගු විය නොහැක.");
  if (["ඒකකය තුළ", "අරෙසේ", "තාවකාලික යාකිරීම්"].indexOf(servicePlace) < 0) throw new Error("සේවය කරන ස්ථානය තෝරන්න.");
  if (["සක්‍රීය සේවය", "විශ්‍රාම", "වැරසසේමු"].indexOf(serviceStatus) < 0) throw new Error("සේවයේ තත්ත්වය තෝරන්න.");
  if (["ඇත", "නැත"].indexOf(formHeld) < 0) throw new Error("යුආඋ 01 පත් තත්ත්වය තෝරන්න.");

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getDatabase_().getSheetByName("යුආඋ 01 පත්");
    if (!sheet) throw new Error("යුආඋ 01 පත් Sheet ටැබ් එක හමු නොවීය.");
    if (sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) {
      throw new Error("යුආඋ 01 පත් Sheet එකේ ශීර්ෂ පේළිය නොමැත.");
    }

    // Ignore harmless spaces around header text and slashes in older sheet versions.
    const normalize = function(value) {
      return String(value || "").replace(/\\s+/g, "").trim();
    };
    const canonical = {
      "රෙජිඅංකය": "රෙජි අංකය",
      "නිලය": "නිලය",
      "නම": "නම",
      "WhatsAppඅංකය": "WhatsApp අංකය",
      "සේවයකරනස්ථානය": "සේවය කරන ස්ථානය",
      "මාරුවීගියඒකකය/ස්ථානය": "මාරුවී ගිය ඒකකය / ස්ථානය",
      "සේවයේතත්ත්වය": "සේවයේ තත්ත්වය",
      "ඒකකයතුළඇති/නැති": "ඒකකය තුළ ඇති/නැති",
      "නිර්මාණයකළදිනය": "නිර්මාණය කළ දිනය",
      "අවසන්යාවත්කාලීනය": "අවසන් යාවත්කාලීනය",
      "සටහන්": "සටහන්"
    };
    const required = [
      "රෙජි අංකය", "නිලය", "නම", "WhatsApp අංකය",
      "සේවය කරන ස්ථානය", "සේවයේ තත්ත්වය", "ඒකකය තුළ ඇති/නැති"
    ];
    let lastCol = sheet.getLastColumn();
    let headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
    let headerIndex = {};
    headers.forEach(function(header, index) {
      const key = canonical[normalize(header)] || String(header || "").trim();
      if (key) headerIndex[key] = index;
    });

    // Add any missing columns at the end; existing rows and data remain untouched.
    const ensureHeaders = required.concat([
      "මාරුවී ගිය ඒකකය / ස්ථානය", "නිර්මාණය කළ දිනය",
      "අවසන් යාවත්කාලීනය", "සටහන්"
    ]);
    ensureHeaders.forEach(function(header) {
      if (headerIndex[header] === undefined) {
        lastCol++;
        sheet.getRange(1, lastCol).setValue(header);
        headers.push(header);
        headerIndex[header] = lastCol - 1;
      }
    });

    const regCol = headerIndex["රෙජි අංකය"] + 1;
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const existing = sheet.getRange(2, regCol, lastRow - 1, 1).getDisplayValues();
      const duplicate = existing.some(function(row) {
        return String(row[0] || "").trim().toLowerCase() === regNo.toLowerCase();
      });
      if (duplicate) throw new Error("මෙම රෙජි අංකය දැනටමත් ලියාපදිංචි කර ඇත.");
    }

    const now = new Date();
    const record = {
      "රෙජි අංකය": regNo,
      "නිලය": rank,
      "නම": name,
      "WhatsApp අංකය": whatsapp,
      "සේවය කරන ස්ථානය": servicePlace,
      "මාරුවී ගිය ඒකකය / ස්ථානය": "",
      "සේවයේ තත්ත්වය": serviceStatus,
      "ඒකකය තුළ ඇති/නැති": formHeld,
      "නිර්මාණය කළ දිනය": now,
      "අවසන් යාවත්කාලීනය": now,
      "සටහන්": notes
    };
    const row = headers.map(function(header) {
      const key = canonical[normalize(header)] || String(header || "").trim();
      return Object.prototype.hasOwnProperty.call(record, key) ? record[key] : "";
    });
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length).setValues([row]);
    SpreadsheetApp.flush();
    return { success: true, regNo: regNo, rowNumber: sheet.getLastRow() };
  } finally {
    lock.releaseLock();
  }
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
      transferLocation: String(row["මාරුවී ගිය ඒකකය / ස්ථානය"] || ""),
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
  const transferLocation = String(params.transferLocation || "").trim();
  const whatsapp = String(params.whatsapp || "").trim();
  if (transferLocation.length > 200) throw new Error("මාරුවී ගිය ස්ථානය අක්ෂර 200කට වඩා දිගු විය නොහැක.");
  if (whatsapp.length > 30) throw new Error("WhatsApp අංකය අක්ෂර 30කට වඩා දිගු විය නොහැක.");
  const serviceStatus = String(params.serviceStatus || "").trim();
  const formHeld = String(params.formHeld || "").trim();
  if (allowedPlace.indexOf(servicePlace) < 0 || allowedStatus.indexOf(serviceStatus) < 0 || allowedHeld.indexOf(formHeld) < 0) {
    throw new Error("තෝරාගත් සේවා තොරතුරු වලංගු නැත.");
  }
  const sheet = getDatabase_().getSheetByName("යුආඋ 01 පත්");
  if (!sheet) throw new Error("යුආඋ 01 පත් පත්‍රය හමු නොවීය.");
  const values = sheet.getDataRange().getValues();
  if (!values.length) throw new Error("සෙබළුන්ගේ ලියාපදිංචි ශීර්ෂ පේළිය හමු නොවීය.");
  let headers = values[0];
  let col = {};
  headers.forEach(function(h, i) { col[String(h).trim()] = i + 1; });
  if (!col["මාරුවී ගිය ඒකකය / ස්ථානය"]) {
    const newCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, newCol).setValue("මාරුවී ගිය ඒකකය / ස්ථානය");
  }
  headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  col = {};
  headers.forEach(function(h, i) { col[String(h).trim()] = i + 1; });
  const regCol = col["රෙජි අංකය"];
  const whatsappCol = col["WhatsApp අංකය"];
  if (!regCol) throw new Error("රෙජි අංකය තීරුව හමු නොවීය.");
  if (!whatsappCol) throw new Error("WhatsApp අංකය තීරුව හමු නොවීය.");
  const rowIndex = values.findIndex(function(row, i) {
    return i > 0 && String(row[regCol - 1] || "").trim().toLowerCase() === regNo.toLowerCase();
  });
  if (rowIndex < 1) throw new Error("මෙම රෙජි අංකය ලියාපදිංචියේ හමු නොවීය.");
  const rowNumber = rowIndex + 1;
  sheet.getRange(rowNumber, whatsappCol).setValue(whatsapp);
  sheet.getRange(rowNumber, col["සේවය කරන ස්ථානය"]).setValue(servicePlace);
  sheet.getRange(rowNumber, col["මාරුවී ගිය ඒකකය / ස්ථානය"]).setValue(transferLocation);
  sheet.getRange(rowNumber, col["සේවයේ තත්ත්වය"]).setValue(serviceStatus);
  sheet.getRange(rowNumber, col["ඒකකය තුළ ඇති/නැති"]).setValue(formHeld);
  if (col["අවසන් යාවත්කාලීනය"]) sheet.getRange(rowNumber, col["අවසන් යාවත්කාලීනය"]).setValue(new Date());
  SpreadsheetApp.flush();
  return { success: true, regNo: regNo, whatsapp: whatsapp };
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
/** Return each clothing line with its parent bulk requisition number and requested quantity for receipt entry. */
function getBulkReceiptRequestOptions() {
  const values = ensureBulkRequestSheet_().getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(function(h) { return String(h).trim(); });
  const col = headerMap_(headers);
  const required = ["ඉල්ලුම් අංකය", "දිනය", "රෙදිපිළි වර්ගය", "ඉල්ලූ ප්‍රමාණය"];
  required.forEach(function(h) { if (col[h] == null) throw new Error("තොග ඉල්ලීම් පත්‍රයේ '"+h+"' තීරුව හමු නොවීය."); });

  // Keep the newest sheet entry first, regardless of the user-entered requisition date/number.
  return values.slice(1).map(function(row, index) {
    const date = row[col["දිනය"]];
    return {
      rowOrder: index + 2,
      requestNo: String(row[col["ඉල්ලුම් අංකය"]] || "").trim(),
      date: date instanceof Date ? Utilities.formatDate(date, Session.getScriptTimeZone(), "dd/MM/yyyy") : String(date || ""),
      clothingType: String(row[col["රෙදිපිළි වර්ගය"]] || "").trim(),
      requestedQty: Number(row[col["ඉල්ලූ ප්‍රමාණය"]]) || 0
    };
  }).filter(function(item) {
    return item.requestNo && item.clothingType;
  }).sort(function(a, b) {
    return b.rowOrder - a.rowOrder;
  }).map(function(item) {
    delete item.rowOrder;
    return item;
  });
}

function getRequestedClothingTypeOptions() {
  ensureBulkRequestSheet_();
  const rows = getSheetRows("තොග රෙදිපිළි ඉල්ලුම්");
  const seen = {};
  const result = [];
  rows.forEach(function(row) {
    const type = String(row["රෙදිපිළි වර්ගය"] || "").trim();
    if (!type || seen[type]) return;
    seen[type] = true;
    result.push({ clothingType: type });
  });
  return result.sort(function(a, b) {
    return a.clothingType.localeCompare(b.clothingType, "si");
  });
}

function getClothingTypeOptions() {
  const rows=getSheetRows("රෙදිපිළි වර්ග");
  const seen={},result=[];
  rows.forEach(function(row){
    const type=String(row["රෙදිපිළි වර්ගය"]||"").trim();
    const active=String(row["සක්‍රීයද"]==null?"ඔව්":row["සක්‍රීයද"]).trim().toLowerCase();
    if(!type||seen[type]||["නැත","no","false","අක්‍රීය","inactive"].indexOf(active)>=0)return;
    seen[type]=true;result.push({clothingType:type});
  });
  return result.sort(function(a,b){return a.clothingType.localeCompare(b.clothingType,"si");});
}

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
