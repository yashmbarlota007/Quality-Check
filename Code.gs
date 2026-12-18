var ATTENDANCE_SS_ID = "1ZpvENHxTp_4_QEfc0IUzU5RJL-ZiwxmfxZNM178U7AA";
var DEALER_API_URL = "https://script.google.com/macros/s/AKfycbw_HtJl9dqW4J4OnjMZkDTM98nKmuvcwfnh7vnoBKWJGdlB2afWqKRi2nn19AgVkm1t8A/exec";

function doGet(e) {
  if (e && e.parameter && e.parameter.health) {
    return ContentService.createTextOutput(JSON.stringify({ ok: true, version: 52, timestamp: new Date().toISOString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Yash Marketing - Master QC')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function GRANT_PERMISSIONS_RUN_ME_FIRST() {
  var root = DriveApp.getRootFolder();
  var resp = UrlFetchApp.fetch("https://www.google.com");
  Logger.log("Permissions OK! Root: " + root.getName() + ", HTTP: " + resp.getResponseCode());
}

// Kisi ek row ki photo ko Server se nikalne ka function
function fetchSingleRowPhoto(sheetName, rowId) {
  try {
    var config = QC_SETTINGS[sheetName];
    if (!config) return { ok: false, err: "Invalid sheet" };

    var ss = config.spreadsheetId ? SpreadsheetApp.openById(config.spreadsheetId) : SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(config.sheetName || sheetName) || 
              ss.getSheetByName((config.sheetName || sheetName).replace(/_/g, " ")) || 
              ss.getSheetByName((config.sheetName || sheetName).replace(/\s+/g, "_"));
    var range = sheet.getRange(rowId, config.colPhoto);
    
    var rawVal = String(range.getValue() || "").trim();
    var rtVal = range.getRichTextValue();
    var formulaVal = range.getFormula();

    var link = "";
    if (rtVal && rtVal.getLinkUrl()) {
      link = rtVal.getLinkUrl();
    } else if (rtVal) {
      var runs = rtVal.getRuns();
      for (var r = 0; r < runs.length; r++) {
        if (runs[r].getLinkUrl()) { link = runs[r].getLinkUrl(); break; }
      }
    }
    if (!link && formulaVal) {
      var m = String(formulaVal).match(/https?:\/\/[^"'\s)]+/i);
      if (m) link = m[0];
    }
    if (!link) link = rawVal;

    var fileId = "";
    var matchD = link.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
    var matchId = link.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
    if (matchD && matchD[1]) fileId = matchD[1];
    else if (matchId && matchId[1]) fileId = matchId[1];

    if (fileId) {
      try {
        var file = DriveApp.getFileById(fileId);
        try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e){}
        var blob = file.getBlob();
        return {
          ok: true,
          source: "DriveApp",
          dataUrl: "data:" + blob.getContentType() + ";base64," + Utilities.base64Encode(blob.getBytes())
        };
      } catch (driveErr) {
        try {
          var resp = UrlFetchApp.fetch("https://lh3.googleusercontent.com/d/" + fileId + "=w500", { muteHttpExceptions: true });
          if (resp.getResponseCode() === 200) {
            return {
              ok: true,
              source: "LH3 Fetch",
              dataUrl: "data:image/jpeg;base64," + Utilities.base64Encode(resp.getContent())
            };
          }
        } catch (fetchErr) {}
        return { ok: false, err: "Drive Permission Error: " + driveErr.message };
      }
    }

    var jpgIdx = link.indexOf("/9j/");
    if (link.indexOf("data:image") === 0 || jpgIdx !== -1) {
      var b64 = jpgIdx !== -1 ? link.substring(jpgIdx) : link.split(",").pop();
      b64 = b64.replace(/[^A-Za-z0-9+/]/g, "");
      while (b64.length % 4 !== 0) b64 += "=";
      return {
        ok: true,
        source: "Base64",
        isTruncated: (link.length >= 49900),
        dataUrl: "data:image/jpeg;base64," + b64
      };
    }

    return { ok: false, err: "Cell Value: " + link.substring(0, 30) };
  } catch (err) {
    return { ok: false, err: err.message };
  }
}

function processPhotoField(rawVal) {
  if (!rawVal) return { type: "none", data: "", len: 0 };
  var str = String(rawVal).trim();

  var jpgIndex = str.indexOf("/9j/");
  if (str.indexOf("data:image") === 0 || jpgIndex !== -1) {
    var b64Part = jpgIndex !== -1 ? str.substring(jpgIndex) : str.split(",").pop();
    var cleanB64 = b64Part.replace(/[^A-Za-z0-9+/]/g, "");
    while (cleanB64.length % 4 !== 0) cleanB64 += "=";

    return {
      type: "base64",
      len: str.length,
      data: "data:image/jpeg;base64," + cleanB64
    };
  }

  var fileId = "";
  var matchD = str.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
  var matchId = str.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  if (matchD && matchD[1]) fileId = matchD[1];
  else if (matchId && matchId[1]) fileId = matchId[1];

  if (fileId) {
    return {
      type: "drive",
      fileId: fileId,
      len: str.length,
      data: "https://lh3.googleusercontent.com/d/" + fileId
    };
  }

  if (str.indexOf("http") === 0) {
    return { type: "url", data: str, len: str.length };
  }

  return { type: "invalid", data: str.substring(0, 30), len: str.length };
}

function formatTime(val) {
  if (!val) return "Time N/A";
  try {
    if (val instanceof Date) {
      return Utilities.formatDate(val, "Asia/Kolkata", "dd-MMM-yyyy hh:mm a");
    }
  } catch (e) {}
  return String(val).trim();
}

// Staff Directory (ID, Name, Phone) nikalna
function getStaffDirectory(ss) {
  var dir = { byId: {}, byName: {}, list: [] };
  
  // 1. Check Attendance Master SS "Staff Master"
  try {
    var attSS = SpreadsheetApp.openById(ATTENDANCE_SS_ID);
    var staffSheet = attSS.getSheetByName("Staff Master");
    if (staffSheet) {
      var sData = staffSheet.getDataRange().getValues();
      for (var i = 1; i < sData.length; i++) {
        var empId = String(sData[i][0] || "").trim().toUpperCase();
        var name = String(sData[i][1] || "").trim();
        var phone = String(sData[i][3] || "").replace(/\D/g, "");
        if (phone.length === 10) phone = "91" + phone;
        if (name) {
          var obj = { id: empId, name: name, phone: phone };
          dir.list.push(obj);
          dir.byName[name.toLowerCase()] = obj;
          if (empId) dir.byId[empId] = obj;
        }
      }
    }
  } catch (e) {}

  // 2. Fallback check local "Attendance" or "Staff" sheet
  try {
    if (dir.list.length === 0 && ss) {
      var localStaff = ss.getSheetByName("Attendance") || ss.getSheetByName("Staff Master");
      if (localStaff) {
        var localData = localStaff.getDataRange().getValues();
        for (var j = 1; j < localData.length; j++) {
          var lId = String(localData[j][0] || "").trim().toUpperCase();
          var lName = String(localData[j][1] || "").trim();
          var lPhone = String(localData[j][3] || "").replace(/\D/g, "");
          if (lPhone.length === 10) lPhone = "91" + lPhone;
          if (lName) {
            var lObj = { id: lId, name: lName, phone: lPhone };
            dir.list.push(lObj);
            dir.byName[lName.toLowerCase()] = lObj;
            if (lId) dir.byId[lId] = lObj;
          }
        }
      }
    }
  } catch (e2) {}

  return dir;
}

// Kisi bhi row se Staff ka Naam pehchanna
function detectStaffFromRow(row, sheetName, config, dir) {
  var checkLimit = Math.min(row.length, 6);
  for (var c = 0; c < checkLimit; c++) {
    var val = String(row[c] || "").trim();
    if (!val || val.indexOf("data:image") === 0 || val.indexOf("http") === 0) continue;

    var upper = val.toUpperCase();
    var lower = val.toLowerCase();
    if (dir.byId[upper]) return dir.byId[upper];
    if (dir.byName[lower]) return dir.byName[lower];

    for (var s = 0; s < dir.list.length; s++) {
      var st = dir.list[s];
      var firstName = st.name.split(" ")[0].toLowerCase();
      if (firstName.length > 2 && lower === firstName) {
        return st;
      }
    }
  }

  if (sheetName === "Attendance_Logs") {
    var rawName = String(row[config.colEmp - 1] || "Staff").trim();
    var rawId = config.colSub ? String(row[config.colSub - 1] || "").trim() : "";
    var foundSt = dir.byName[rawName.toLowerCase()] || (rawId ? dir.byId[rawId.toUpperCase()] : null);
    if (foundSt) return foundSt;
    return { name: rawName, id: rawId, phone: "" };
  }

  if (sheetName === "Task_Submissions") {
    var possibleCols = [1, 2, 0, 3];
    for (var p = 0; p < possibleCols.length; p++) {
      var idx = possibleCols[p];
      var cell = row[idx];
      if (cell && !(cell instanceof Date)) {
        var strCell = String(cell).trim();
        if (strCell && !/^\d+$/.test(strCell) && !/^(daily|weekly|monthly|one time|urgent)$/i.test(strCell) && strCell.indexOf("2026") === -1) {
          return { name: strCell, phone: "" };
        }
      }
    }
    var colB = String(row[1] || "").trim();
    var colC = String(row[2] || "").trim();
    return { name: colB || colC || "Staff", phone: "" };
  }

  return { name: String(row[config.colEmp - 1] || "N/A").trim(), phone: "" };
}

var QC_SETTINGS = {
  "Stock Inward": {
    label: "Stock Inward",
    colTime: 1,     // Column A (Date)
    colTime2: 2,    // Column B (Time)
    colEmp: 3,      // Column C (Staff Name - Vishal Gunjal)
    colTask: 10,    // Column J (Model Name - Boat Rockerz Bold Black)
    colSub: 7,      // Column G (Invoice Number - S57399326558048)
    colPhoto: 20,   // Column T (Product / Stock Photo)
    colStatus: 21,  // Column U (QC Status)
    colRemark: 22,  // Column V (QC Remark)
    colQCTime: 23,  // Column W (QC Time)
    useRichText: false
  },
  "Task_Submissions": { 
    label: "Task Submission",
    colTime: 8,     // Column H (Submit Time)
    colEmp: 2,      // Column B (Staff Name)
    colTask: 5,     // Column E (Task Description - Task Kya Hai)
    colSub: 6,      // Column F (Status / Report Name - Konsa Task Hai)
    colDone: 9,     // Column I (Task Completed Status)
    colPhoto: 10,   // Column J (View Photo Button)
    colStatus: 12,  // Column L (QC Status)
    colRemark: 13,  // Column M (QC Remark)
    colQCTime: 14,  // Column N (QC Time)
    useRichText: true 
  },
  "Attendance_Logs": { 
    label: "Attendance Selfie",
    spreadsheetId: ATTENDANCE_SS_ID,
    sheetName: "Attendance_Logs",
    colTime: 1,     // Column A (Timestamp)
    colEmp: 2,      // Column B (Employee Name)
    colSub: 3,      // Column C (Employee_ID: YM005)
    colTask: 4,     // Column D (Punch_Type: Punch In / Punch Out)
    colLoc: 5,      // Column E (Location_Coordinates)
    colPhoto: 6,    // Column F (Selfie_Data)
    colStatus: 7,   // Column G (QC Status)
    colRemark: 8,   // Column H (QC Remark)
    colQCTime: 9,   // Column I (QC Time)
    useRichText: false
  }
};

function getInitialMeta() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dir = getStaffDirectory(ss);
  return { staffList: dir.list };
}

function getPendingQC(sheetName) {
  sheetName = sheetName || "Attendance_Logs";
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dir = getStaffDirectory(ss);

  if (sheetName === "Rejected_List") {
    var rejectedAll = [];
    for (var sName in QC_SETTINGS) {
      rejectedAll = rejectedAll.concat(getSheetItemsByStatus(ss, sName, "rejected", 15, dir));
    }
    return rejectedAll;
  }

  if (!QC_SETTINGS[sheetName]) throw new Error("Invalid Selection: " + sheetName);
  return getSheetItemsByStatus(ss, sheetName, "pending", 25, dir);
}

function getSheetItemsByStatus(ss, sheetName, targetMode, maxItems, dir) {
  var config = QC_SETTINGS[sheetName];
  var targetSS = (config && config.spreadsheetId) ? SpreadsheetApp.openById(config.spreadsheetId) : ss;
  var sheet = targetSS.getSheetByName(config.sheetName || sheetName) || 
              targetSS.getSheetByName((config.sheetName || sheetName).replace(/_/g, " ")) || 
              targetSS.getSheetByName((config.sheetName || sheetName).replace(/\s+/g, "_")); 
  if (!sheet) return [];
  
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) return [];

  // Ensure Attendance sheet has QC header columns if needed
  if (sheetName === "Attendance_Logs" && lastCol < 9) {
    try {
      sheet.getRange(1, 7, 1, 3).setValues([["QC Status", "QC Remark", "QC Time"]]);
      lastCol = 9;
    } catch(hErr) {}
  }

  var isStockInward = (sheetName === "Stock Inward" || sheetName.indexOf("Stock") !== -1 || sheetName.indexOf("Inward") !== -1);
  var dealerLookup = isStockInward ? getDealerCatalogLookup_(false) : null;
  var maxColNeeded = Math.max(config.colTime, config.colEmp, config.colTask, config.colSub || 1, config.colPhoto, config.colStatus, config.colRemark, isStockInward ? 23 : 9);
  var readCols = Math.min(Math.max(lastCol, 9), Math.max(maxColNeeded, 23));

  var data = sheet.getRange(1, 1, lastRow, readCols).getValues();
  
  var richTextLinks = null;
  var formulaLinks = null;
  if (config.useRichText && lastCol >= config.colPhoto) {
    try {
      richTextLinks = sheet.getRange(1, config.colPhoto, lastRow, 1).getRichTextValues();
      formulaLinks = sheet.getRange(1, config.colPhoto, lastRow, 1).getFormulas();
    } catch (e) {}
  }
  
  var items = [];

  // Header mapping for dynamic column discovery (Row 1)
  var hRow = data[0] || [];
  var colMap = {};
  for (var c = 0; c < hRow.length; c++) {
    var hName = String(hRow[c] || "").trim().toLowerCase();
    if (hName) colMap[hName] = c;
  }
  var getCol = function(nameList, defaultIdx) {
    for (var k = 0; k < nameList.length; k++) {
      var n = nameList[k].toLowerCase();
      if (typeof colMap[n] !== "undefined") return colMap[n];
    }
    return defaultIdx;
  };

  // Scan newest entries first (from bottom to top)
  for (var i = data.length - 1; i >= 0; i--) {
    if (!data[i] || data[i].length < 4 || i === 0) continue;

    var status = "";
    if (data[i].length >= config.colStatus) {
      status = String(data[i][config.colStatus - 1] || "").trim().toLowerCase();
    }
    
    var isMatch = (targetMode === "rejected") ? (status === "rejected") : (status === "pending" || status === "");
    if (!isMatch) continue;

    var photoLink = "";
    if (richTextLinks && richTextLinks[i] && richTextLinks[i][0]) {
      var rt = richTextLinks[i][0];
      photoLink = rt.getLinkUrl() || "";
      if (!photoLink) {
        var runs = rt.getRuns();
        for (var r = 0; r < runs.length; r++) {
          if (runs[r].getLinkUrl()) { photoLink = runs[r].getLinkUrl(); break; }
        }
      }
    }
    if (!photoLink && formulaLinks && formulaLinks[i] && formulaLinks[i][0]) {
      var fStr = String(formulaLinks[i][0]);
      var match = fStr.match(/https?:\/\/[^"'\s)]+/i);
      if (match) photoLink = match[0];
    }
    if (!photoLink && data[i].length >= config.colPhoto) {
      photoLink = String(data[i][config.colPhoto - 1] || "").trim();
    }

    var photoInfo = processPhotoField(photoLink);
    var hasPhoto = (photoInfo.type !== "none" && photoLink !== "" && photoLink.toLowerCase().indexOf("no photo") === -1);

    if (isStockInward) {
      var idxInvPhoto = getCol(["invoice photo"], 16);
      var idxBoxPhoto = getCol(["box photo"], 17);
      var idxPavtiPhoto = getCol(["pavti photo(s)", "pavti photo", "pavti"], 18);
      var idxProdPhoto = getCol(["product photo", "stock photo", "product"], 19);

      if (!hasPhoto) {
        if ((data[i].length > idxInvPhoto && data[i][idxInvPhoto]) ||
            (data[i].length > idxProdPhoto && data[i][idxProdPhoto]) ||
            (data[i].length > idxBoxPhoto && data[i][idxBoxPhoto]) ||
            (data[i].length > idxPavtiPhoto && data[i][idxPavtiPhoto])) {
          hasPhoto = true;
        }
      }
    }

    if (hasPhoto) {
      var entryTime = formatTime(data[i][config.colTime - 1]);
      var staffInfo = detectStaffFromRow(data[i], sheetName, config, dir);

      var staffDisplay = staffInfo.name || "N/A";
      var mainTask = "";
      var subTask = "";
      var modelName = "";
      var categoryName = "";
      var brandName = "";
      var invoiceNo = "";
      var invoiceDate = "";
      var invQty = 0;
      var actQty = 0;
      var shortQty = 0;
      var invPhotoUrl = "";
      var prodPhotoUrl = "";
      var boxPhotoUrl = "";
      var pavtiPhotoUrl = "";

      if (sheetName === "Task_Submissions") {
        mainTask = String(data[i][config.colTask - 1] || "N/A").trim();
        var colF = String(data[i][config.colSub - 1] || "").trim();
        var colI = config.colDone ? String(data[i][config.colDone - 1] || "").trim() : "";
        subTask = colF ? (colF + (colI ? " (" + colI + ")" : "")) : colI;
      } else if (isStockInward) {
        var idxDate = getCol(["date"], 0);
        var idxTime = getCol(["time"], 1);
        var idxStaff = getCol(["staff name", "staff"], 2);
        var idxTrans = getCol(["transporter name", "transporter"], 3);
        var idxInvNo = getCol(["invoice number", "invoice no", "inv no"], 6);
        var idxInvDate = getCol(["invoice date"], 7);
        var idxBrand = getCol(["brand name", "brand"], 8);
        var idxModel = getCol(["model name", "model"], 9);
        var idxCat = getCol(["category", "category "], 10);
        var idxInvQty = getCol(["pieces per carton", "invoice qty", "carton pieces"], 11);
        var idxActQty = getCol(["actual found qty", "actual qty", "received qty"], 12);
        var idxShort = getCol(["shortage qty", "shortage"], 13);

        staffDisplay = String(data[i][idxStaff] || "").trim() || staffInfo.name || "Stock Staff";
        modelName = String(data[i][idxModel] || "").trim();
        categoryName = String(data[i][idxCat] || "").trim();
        brandName = String(data[i][idxBrand] || "").trim();
        invoiceNo = String(data[i][idxInvNo] || "").trim();
        invoiceDate = data[i][idxInvDate] ? formatTime(data[i][idxInvDate]) : "";

        mainTask = modelName || categoryName || "Stock Item";
        subTask = "Inv #" + (invoiceNo || "-") + (brandName ? " (" + brandName + ")" : "");

        invQty = parseFloat(data[i][idxInvQty]) || 0;
        actQty = parseFloat(data[i][idxActQty]) || 0;
        var rawShort = data[i][idxShort];
        shortQty = (rawShort !== "" && rawShort !== null && typeof rawShort !== "undefined") ? (parseFloat(rawShort) || 0) : (invQty - actQty);

        var invRaw = data[i].length > idxInvPhoto ? data[i][idxInvPhoto] : "";
        invPhotoUrl = processPhotoField(invRaw).data || "";

        var boxRaw = data[i].length > idxBoxPhoto ? data[i][idxBoxPhoto] : "";
        boxPhotoUrl = processPhotoField(boxRaw).data || "";

        var pavRaw = data[i].length > idxPavtiPhoto ? data[i][idxPavtiPhoto] : "";
        pavtiPhotoUrl = processPhotoField(pavRaw).data || "";

        var prodRaw = data[i].length > idxProdPhoto ? data[i][idxProdPhoto] : "";
        prodPhotoUrl = processPhotoField(prodRaw).data || "";

        if (!prodPhotoUrl) {
          for (var cIdx = 16; cIdx < data[i].length; cIdx++) {
            var cellVal = String(data[i][cIdx] || "");
            if (cIdx !== idxInvPhoto && (cellVal.indexOf("drive.google.com") !== -1 || cellVal.indexOf("/d/") !== -1 || cellVal.indexOf("http") === 0)) {
              var proc = processPhotoField(cellVal);
              if (proc.data && proc.data !== invPhotoUrl) {
                prodPhotoUrl = proc.data;
                break;
              }
            }
          }
        }
      } else {
        // Attendance_Logs
        var punchType = String(data[i][config.colTask - 1] || "Punch").trim();
        var empIdVal = config.colSub ? String(data[i][config.colSub - 1] || "").trim() : "";
        var locVal = (config.colLoc && data[i].length >= config.colLoc) ? String(data[i][config.colLoc - 1] || "").trim() : "";
        
        mainTask = punchType;
        subTask = empIdVal + (locVal ? " • 📍 " + locVal : "");
      }

      var remark = data[i].length >= config.colRemark ? String(data[i][config.colRemark - 1] || "") : "";

      var dealerStatus = "";
      var dealerStatusLabel = "";
      var dealerStock = 0;
      var dealerItemCode = "";
      if (isStockInward && dealerLookup && dealerLookup.ok) {
        var dMatch = findBestDealerMatch_(modelName || categoryName, brandName, categoryName, dealerLookup.exactMap, dealerLookup.list);
        if (dMatch) {
          dealerItemCode = dMatch.itemCode;
          dealerStock = dMatch.stock;
          if (dMatch.stock > 0 || dMatch.alwaysLive) {
            dealerStatus = "LIVE_IN_APP";
            dealerStatusLabel = dMatch.alwaysLive && dMatch.stock <= 0 ? "✅ Dealer App: Always Live" : "✅ Dealer App: Live (" + dMatch.stock + " pcs)";
          } else {
            dealerStatus = "ZERO_STOCK_IN_APP";
            dealerStatusLabel = "⚠️ Dealer App me Stock 0 hai (" + dMatch.itemCode + ")";
          }
        } else {
          dealerStatus = "MISSING_IN_APP";
          dealerStatusLabel = "❌ Dealer App me nahi hai";
        }
      }

      items.push({
        dealerStatus: dealerStatus,
        dealerStatusLabel: dealerStatusLabel,
        dealerStock: dealerStock,
        dealerItemCode: dealerItemCode,
        uid: sheetName.replace(/\s+/g, "_") + "_" + (i + 1),
        sheetName: sheetName,
        categoryLabel: config.label,
        rowId: i + 1, 
        time: entryTime,
        staffName: staffDisplay,
        staffPhone: staffInfo.phone || "",
        empId: staffInfo.id || (config.colSub ? String(data[i][config.colSub - 1] || "").trim() : ""),
        empName: mainTask,
        modelName: modelName || mainTask,
        category: categoryName,
        brand: brandName,
        invoiceNo: invoiceNo,
        invoiceDate: invoiceDate,
        taskType: subTask,
        photoType: photoInfo.type,
        rawLen: photoInfo.len,
        fileId: photoInfo.fileId || "",
        photoUrl: prodPhotoUrl || invPhotoUrl || photoInfo.data,
        invoicePhotoUrl: invPhotoUrl,
        productPhotoUrl: prodPhotoUrl,
        boxPhotoUrl: boxPhotoUrl,
        pavtiPhotoUrl: pavtiPhotoUrl,
        invoiceQty: invQty,
        actualQty: actQty,
        shortageQty: shortQty,
        remark: remark
      });

      if (maxItems && items.length >= maxItems) break;
    }
  }
  return items;
}

function submitQC(sheetName, rowId, status, remark) {
  var config = QC_SETTINGS[sheetName];
  if (!config) throw new Error("Invalid sheet: " + sheetName);

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (lockErr) {
    throw new Error("Server busy hai, kripya 2 second baad dobara try karein.");
  }

  try {
    var targetSS = (config && config.spreadsheetId) ? SpreadsheetApp.openById(config.spreadsheetId) : SpreadsheetApp.getActiveSpreadsheet();
    var sheet = targetSS.getSheetByName(config.sheetName || sheetName) || 
                targetSS.getSheetByName((config.sheetName || sheetName).replace(/_/g, " ")) || 
                targetSS.getSheetByName((config.sheetName || sheetName).replace(/\s+/g, "_"));
    
    if (!sheet) {
      throw new Error("Sheet nahi mili: " + sheetName);
    }

    // Check if already processed by another staff member
    var existingStatus = String(sheet.getRange(rowId, config.colStatus).getValue() || "").trim();
    var existingLower = existingStatus.toLowerCase();
    var targetLower = String(status || "").trim().toLowerCase();

    if (existingLower === "approved" && targetLower === "approved") {
      return { ok: true, alreadyDone: true, status: existingStatus };
    }
    if (existingLower === "rejected" && targetLower === "rejected") {
      return { ok: true, alreadyDone: true, status: existingStatus };
    }
    if ((existingLower === "approved" || existingLower === "rejected") && existingLower !== targetLower && targetLower === "approved") {
      // Allow Re-Approve from Rejected_List, but if already Approved by someone else, don't overwrite
    }

    var qcTimestamp = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy hh:mm:ss a");
    sheet.getRange(rowId, config.colStatus, 1, 3).setValues([[String(status), String(remark), qcTimestamp]]);
    SpreadsheetApp.flush();
    
    if (targetLower === "rejected") {
      try {
        var masterSS = SpreadsheetApp.getActiveSpreadsheet();
        var rejSheet = masterSS.getSheetByName("QC_Rejections");
        if (!rejSheet) {
          rejSheet = masterSS.insertSheet("QC_Rejections");
          rejSheet.appendRow(["Timestamp", "Date", "Sheet", "Row ID", "Staff / Checker", "Item / Model", "Rejection Reason", "Status"]);
          rejSheet.getRange(1, 1, 1, 8).setFontWeight("bold").setBackground("#fee2e2");
        }
        var rowData = sheet.getRange(rowId, 1, 1, Math.min(sheet.getLastColumn(), 23)).getValues()[0];
        var staffVal = String(rowData[config.colEmp - 1] || "N/A");
        var taskVal = String(rowData[config.colTask - 1] || "N/A");
        var dateVal = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy");
        rejSheet.appendRow([qcTimestamp, dateVal, sheetName, rowId, staffVal, taskVal, String(remark), "REJECTED"]);
        SpreadsheetApp.flush();
      } catch (logErr) {}
    }
    return { ok: true, alreadyDone: false, status: String(status) };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}


function normalizeProductName_(str) {
  var s = String(str || "").toLowerCase();
  // Merge number + unit (e.g. "25 w" -> "25w", "2.4 a" -> "2.4a", "64 gb" -> "64gb")
  s = s.replace(/(\d+(?:\.\d+)?)\s*(w|gb|tb|mah|a)\b/g, "$1$2");
  // Expand common staff abbreviations & typos
  s = s.replace(/\bad\b/g, "airpods")
       .replace(/\bairdopes\b/g, "airpods")
       .replace(/\bhv\b/g, "hikvision")
       .replace(/\bpot\b/g, "portronics")
       .replace(/\bbolut\b/g, "boult")
       .replace(/\bgobol?ut\b/g, "goboult")
       .replace(/\bpb\b/g, "power bank");
  return s.replace(/[^a-z0-9]+/g, " ").trim();
}

function compactProductName_(str) {
  return normalizeProductName_(str).replace(/\s+/g, "");
}

function extractSkuCodes_(str) {
  var matches = String(str || "").match(/\d{4,5}/g);
  return matches ? matches : [];
}

function levenshteinDist_(a, b) {
  if (a === b) return 0;
  var al = a.length, bl = b.length;
  if (al === 0) return bl;
  if (bl === 0) return al;
  if (Math.abs(al - bl) > 2) return 99;
  var prev = [];
  for (var j = 0; j <= bl; j++) prev[j] = j;
  for (var i = 1; i <= al; i++) {
    var curr = [i];
    for (var j2 = 1; j2 <= bl; j2++) {
      var cost = a.charAt(i - 1) === b.charAt(j2 - 1) ? 0 : 1;
      curr[j2] = Math.min(curr[j2 - 1] + 1, prev[j2] + 1, prev[j2 - 1] + cost);
    }
    prev = curr;
  }
  return prev[bl];
}

function diceSimilarity_(s1, s2) {
  if (!s1 || !s2) return 0;
  if (s1 === s2) return 1;
  if (s1.length < 2 || s2.length < 2) return 0;
  var bigrams1 = {};
  for (var i = 0; i < s1.length - 1; i++) {
    var bg = s1.substring(i, i + 2);
    bigrams1[bg] = (bigrams1[bg] || 0) + 1;
  }
  var hits = 0;
  for (var j = 0; j < s2.length - 1; j++) {
    var bg2 = s2.substring(j, j + 2);
    if (bigrams1[bg2] && bigrams1[bg2] > 0) {
      hits++;
      bigrams1[bg2]--;
    }
  }
  return (2 * hits) / ((s1.length - 1) + (s2.length - 1));
}

function tokenFuzzyMatch_(tok, candTokens, candCompact) {
  if (tok.length >= 3 && candCompact.indexOf(tok) !== -1) return true;
  for (var i = 0; i < candTokens.length; i++) {
    var ct = candTokens[i];
    if (ct === tok) return true;
    if (tok.length >= 4 && ct.length >= 4 && (ct.indexOf(tok) === 0 || tok.indexOf(ct) === 0)) return true;
    if (tok.length >= 5 && ct.length >= 5 && levenshteinDist_(tok, ct) <= 2) return true;
  }
  return false;
}

function findBestDealerMatch_(stModel, stBrand, stCategory, dealerExactMap, dealerList) {
  var stNorm = normalizeProductName_(stModel);
  var stCompact = compactProductName_(stModel);
  if (dealerExactMap[stNorm]) return dealerExactMap[stNorm];

  var stBrandNorm = normalizeProductName_(stBrand);
  var stCatNorm = normalizeProductName_(stCategory);
  var stCatCompact = compactProductName_(stCategory);
  var stSkus = extractSkuCodes_(stModel);
  var rawTokens = stNorm.split(" ").filter(function(x) { return x.length > 1; });

  var genericWords = { "por": 1, "with": 1, "and": 1, "for": 1, "tws": 1, "in": 1, "black": 1, "white": 1, "blue": 1, "grey": 1, "red": 1 };
  var coreTokens = [];
  for (var t = 0; t < rawTokens.length; t++) {
    var tk = rawTokens[t];
    if (tk === stBrandNorm || genericWords[tk]) continue;
    coreTokens.push(tk);
  }
  if (coreTokens.length === 0) coreTokens = rawTokens;

  // Guard: tiny numeric/2-char strings without category context
  if (stCompact.length < 3 && stSkus.length === 0) return null;

  var bestCand = null;
  var bestScore = 0;

  for (var i = 0; i < dealerList.length; i++) {
    var cand = dealerList[i];

    // Check brand or category affinity (do NOT hard-exclude, because staff sometimes pick wrong brand!)
    var brandMatch = false;
    if (stBrandNorm && cand.brandNorm) {
      brandMatch = (cand.brandNorm.indexOf(stBrandNorm) !== -1 || stBrandNorm.indexOf(cand.brandNorm) !== -1 ||
                    cand.brandCompact.indexOf(compactProductName_(stBrand)) !== -1 || compactProductName_(stBrand).indexOf(cand.brandCompact) !== -1);
    }
    var catBrandMatch = false;
    if (stCatCompact && cand.brandCompact) {
      catBrandMatch = (stCatCompact.indexOf(cand.brandCompact) !== -1 || cand.brandCompact.indexOf(stCatCompact) !== -1);
    }
    var hasBrandOrCatAffinity = brandMatch || catBrandMatch;

    var score = hasBrandOrCatAffinity ? 0.25 : 0;

    // 1. SKU / 4-5 digit model number match (e.g. 3317, 3419, 1062)
    var skuHit = false;
    for (var s = 0; s < stSkus.length; s++) {
      if (cand.compact.indexOf(stSkus[s]) !== -1) {
        skuHit = true;
        break;
      }
    }
    if (skuHit) score += 0.45;

    // 2. Fuzzy token overlap on core tokens
    var hits = 0;
    for (var k = 0; k < coreTokens.length; k++) {
      if (tokenFuzzyMatch_(coreTokens[k], cand.tokens, cand.compact)) {
        hits++;
      }
    }
    var tokRatio = coreTokens.length > 0 ? (hits / coreTokens.length) : 0;
    score += tokRatio * 0.55;

    // 3. Compact string Dice similarity
    var dice = diceSimilarity_(stCompact, cand.compact);
    score += dice * 0.30;

    // 4. Core compact containment bonus
    var coreCompact = compactProductName_(coreTokens.join(""));
    if (coreCompact.length >= 6 && cand.compact.indexOf(coreCompact) !== -1) {
      score += 0.35;
    }

    // Single distinctive word + brand/category affinity (e.g., Model: "Dire", Cat: "Go bolut" -> "Goboult Watch Dire Black")
    var singleDistinctiveMatch = (coreTokens.length === 1 && hits === 1 && coreTokens[0].length >= 4 && hasBrandOrCatAffinity);

    var isValid =
      singleDistinctiveMatch ||
      (skuHit && hasBrandOrCatAffinity && hits >= 1) ||
      (skuHit && tokRatio >= 0.25) ||
      (tokRatio >= 0.60 && hits >= 2 && (hasBrandOrCatAffinity || tokRatio >= 0.75)) ||
      (score >= 0.72 && hits >= 2);

    if (isValid && score > bestScore) {
      bestScore = score;
      bestCand = cand;
    }
  }

  return bestCand;
}


function getDealerCatalogLookup_(forceFresh) {
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) {}
  if (!forceFresh && cache) {
    try {
      var cachedStr = cache.get("DEALER_SLIM_V1");
      if (cachedStr) {
        var slim = JSON.parse(cachedStr);
        var exactMap = {};
        var list = [];
        for (var i = 0; i < slim.length; i++) {
          var s = slim[i];
          var norm = normalizeProductName_(s.n);
          var entry = {
            itemCode: s.ic,
            name: s.n,
            norm: norm,
            compact: compactProductName_(s.n),
            tokens: norm.split(" ").filter(function(x) { return x.length > 1; }),
            brand: s.b,
            brandNorm: normalizeProductName_(s.b),
            brandCompact: compactProductName_(s.b),
            category: s.c || "",
            stock: s.s,
            mrp: s.m || "",
            dealerPrice: s.dp || "",
            imageUrl: s.img ? (processPhotoField(s.img).data || "") : "",
            alwaysLive: !!s.al
          };
          if (!exactMap[norm]) exactMap[norm] = entry;
          list.push(entry);
        }
        return { ok: true, exactMap: exactMap, list: list };
      }
    } catch (cErr) {}
  }

  var dealerProducts = [];
  try {
    var resp = UrlFetchApp.fetch(DEALER_API_URL, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ action: "getProducts" }),
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() === 200) {
      var parsed = JSON.parse(resp.getContentText());
      if (parsed && parsed.data && parsed.data.length) {
        dealerProducts = parsed.data;
      }
    }
  } catch (e) {
    return { ok: false, error: "Dealer App API error: " + e.toString(), exactMap: {}, list: [] };
  }

  var exactMap = {};
  var list = [];
  var slimToCache = [];
  for (var d = 0; d < dealerProducts.length; d++) {
    var dp = dealerProducts[d];
    var dName = String(dp["Product Name"] || dp["ProductName"] || "").trim();
    if (!dName) continue;
    var norm = normalizeProductName_(dName);
    var compact = compactProductName_(dName);
    var dStock = parseFloat(String(dp["Stock"] || "").replace(/[^0-9.-]/g, "")) || 0;
    var dBrand = String(dp["Brand"] || "").trim();
    var alwaysLive = Boolean(dp["BackendAlwaysLive"]) || dBrand.toUpperCase().indexOf("HIKVISION") !== -1 || dBrand.toUpperCase().indexOf("VELOCITY") !== -1;

    var entry = {
      itemCode: String(dp["ItemCode"] || "").trim(),
      name: dName,
      norm: norm,
      compact: compact,
      tokens: norm.split(" ").filter(function(x) { return x.length > 1; }),
      brand: dBrand,
      brandNorm: normalizeProductName_(dBrand),
      brandCompact: compactProductName_(dBrand),
      category: String(dp["Category"] || "").trim(),
      stock: dStock,
      mrp: String(dp["MRP"] || "").trim(),
      dealerPrice: String(dp["DealerPrice"] || "").trim(),
      imageUrl: processPhotoField(dp["ImageURL"] || "").data || "",
      alwaysLive: alwaysLive
    };
    if (!exactMap[norm]) exactMap[norm] = entry;
    list.push(entry);

    slimToCache.push({
      ic: entry.itemCode,
      n: entry.name,
      b: entry.brand,
      c: entry.category,
      s: entry.stock,
      m: entry.mrp,
      dp: entry.dealerPrice,
      al: entry.alwaysLive ? 1 : 0
    });
  }

  if (cache && slimToCache.length > 0) {
    try {
      var jsonStr = JSON.stringify(slimToCache);
      if (jsonStr.length < 95000) {
        cache.put("DEALER_SLIM_V1", jsonStr, 120);
      }
    } catch (putErr) {}
  }

  return { ok: true, exactMap: exactMap, list: list };
}

function parseRowTimestamp_(val) {
  if (!val) return 0;
  try {
    if (val instanceof Date) return val.getTime();
    var parsed = new Date(val);
    if (!isNaN(parsed.getTime())) return parsed.getTime();
  } catch (e) {}
  return 0;
}

function getDealerCrossCheck() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stockSheet = ss.getSheetByName("Stock Inward");
  if (!stockSheet) {
    return { ok: false, error: "Stock Inward sheet nahi mili.", summary: { totalStockItems: 0, missingCount: 0, zeroStockCount: 0, liveCount: 0, issueCount: 0, recentIssueCount: 0, dealerTotalProducts: 0 }, items: [] };
  }

  var lookup = getDealerCatalogLookup_(true);
  if (!lookup.ok) {
    return { ok: false, error: lookup.error, summary: { totalStockItems: 0, missingCount: 0, zeroStockCount: 0, liveCount: 0, issueCount: 0, recentIssueCount: 0, dealerTotalProducts: 0 }, items: [] };
  }
  var dealerExactMap = lookup.exactMap;
  var dealerList = lookup.list;

  var lastRow = stockSheet.getLastRow();
  var lastCol = stockSheet.getLastColumn();
  if (lastRow < 2) {
    return { ok: true, summary: { totalStockItems: 0, missingCount: 0, zeroStockCount: 0, liveCount: 0, issueCount: 0, recentIssueCount: 0, dealerTotalProducts: dealerList.length }, items: [] };
  }

  var sData = stockSheet.getRange(1, 1, lastRow, Math.min(lastCol, 23)).getValues();
  var hRow = sData[0] || [];
  var colMap = {};
  for (var c = 0; c < hRow.length; c++) {
    var hn = String(hRow[c] || "").trim().toLowerCase();
    if (hn) colMap[hn] = c;
  }
  var getCol = function(names, defIdx) {
    for (var k = 0; k < names.length; k++) {
      var n = names[k].toLowerCase();
      if (typeof colMap[n] !== "undefined") return colMap[n];
    }
    return defIdx;
  };

  var idxDate = getCol(["date"], 0);
  var idxStaff = getCol(["staff name", "staff"], 2);
  var idxInvNo = getCol(["invoice number", "invoice no"], 6);
  var idxBrand = getCol(["brand name", "brand"], 8);
  var idxModel = getCol(["model name", "model"], 9);
  var idxCat = getCol(["category", "category "], 10);
  var idxActQty = getCol(["actual found qty", "actual qty", "received qty"], 12);
  var idxProdPhoto = getCol(["product photo", "stock photo", "product"], 19);
  var idxStatus = getCol(["qc status"], 20);

  var nowMs = new Date().getTime();
  var sevenDaysMs = 7 * 24 * 60 * 60 * 1000;
  var thirtyDaysMs = 30 * 24 * 60 * 60 * 1000;

  var stockAgg = {};
  var stockOrder = [];
  for (var r = sData.length - 1; r >= 1; r--) {
    var row = sData[r];
    if (!row) continue;
    var qcStatus = row.length > idxStatus ? String(row[idxStatus] || "").trim().toLowerCase() : "";
    if (qcStatus === "rejected") continue;

    var actQty = parseFloat(row[idxActQty]) || 0;
    if (actQty <= 0) continue;

    var model = String(row[idxModel] || "").trim();
    var brand = String(row[idxBrand] || "").trim();
    var cat = String(row[idxCat] || "").trim();
    var displayModel = model || cat;
    if (!displayModel) continue;

    var normKey = normalizeProductName_(displayModel);
    if (!normKey) continue;

    var photoUrl = row.length > idxProdPhoto ? (processPhotoField(row[idxProdPhoto]).data || "") : "";
    var dateStr = formatTime(row[idxDate]);
    var tsMs = parseRowTimestamp_(row[idxDate]);
    var invNo = String(row[idxInvNo] || "").trim();
    var staff = String(row[idxStaff] || "").trim();

    if (!stockAgg[normKey]) {
      stockAgg[normKey] = {
        normKey: normKey,
        modelName: displayModel,
        brand: brand,
        category: cat,
        totalQty: actQty,
        entriesCount: 1,
        latestDate: dateStr,
        latestTs: tsMs,
        latestInvoice: invNo,
        latestStaff: staff,
        photoUrl: photoUrl,
        latestRow: r + 1
      };
      stockOrder.push(normKey);
    } else {
      stockAgg[normKey].totalQty += actQty;
      stockAgg[normKey].entriesCount += 1;
      if (tsMs > stockAgg[normKey].latestTs) stockAgg[normKey].latestTs = tsMs;
      if (!stockAgg[normKey].photoUrl && photoUrl) stockAgg[normKey].photoUrl = photoUrl;
    }
  }

  var items = [];
  var missingCount = 0;
  var zeroStockCount = 0;
  var liveCount = 0;
  var recentIssueCount = 0;

  for (var s = 0; s < stockOrder.length; s++) {
    var key = stockOrder[s];
    var st = stockAgg[key];

    var matched = findBestDealerMatch_(st.modelName, st.brand, st.category, dealerExactMap, dealerList);

    var checkStatus = "MISSING_IN_APP";
    var statusLabel = "❌ Dealer App me nahi hai";
    if (matched) {
      if (matched.stock > 0 || matched.alwaysLive) {
        checkStatus = "LIVE_IN_APP";
        statusLabel = matched.alwaysLive && matched.stock <= 0 ? "✅ Always Live (On Order)" : "✅ Dealer App me Live";
        liveCount++;
      } else {
        checkStatus = "ZERO_STOCK_IN_APP";
        statusLabel = "⚠️ Dealer App me Stock 0 hai";
        zeroStockCount++;
      }
    } else {
      missingCount++;
    }

    var isRecent7d = (st.latestTs > 0 && (nowMs - st.latestTs) <= sevenDaysMs);
    var isRecent30d = (st.latestTs > 0 && (nowMs - st.latestTs) <= thirtyDaysMs);
    if (isRecent7d && checkStatus !== "LIVE_IN_APP") recentIssueCount++;

    items.push({
      uid: "DealerCheck_" + st.latestRow,
      sheetName: "Dealer_CrossCheck",
      rowId: st.latestRow,
      modelName: st.modelName,
      brand: st.brand || (matched ? matched.brand : ""),
      category: st.category || (matched ? matched.category : ""),
      stockInwardQty: st.totalQty,
      entriesCount: st.entriesCount,
      latestDate: st.latestDate,
      latestTs: st.latestTs,
      isRecent7d: isRecent7d,
      isRecent30d: isRecent30d,
      latestInvoice: st.latestInvoice,
      latestStaff: st.latestStaff,
      photoUrl: st.photoUrl || (matched ? matched.imageUrl : ""),
      checkStatus: checkStatus,
      statusLabel: statusLabel,
      dealerMatchedName: matched ? matched.name : "",
      dealerItemCode: matched ? matched.itemCode : "",
      dealerStock: matched ? matched.stock : 0,
      dealerMRP: matched ? matched.mrp : "",
      dealerPrice: matched ? matched.dealerPrice : ""
    });
  }

  var rank = { "MISSING_IN_APP": 1, "ZERO_STOCK_IN_APP": 2, "LIVE_IN_APP": 3 };
  items.sort(function(a, b) {
    if (rank[a.checkStatus] !== rank[b.checkStatus]) return rank[a.checkStatus] - rank[b.checkStatus];
    return b.rowId - a.rowId;
  });

  return {
    ok: true,
    summary: {
      totalStockItems: items.length,
      missingCount: missingCount,
      zeroStockCount: zeroStockCount,
      liveCount: liveCount,
      issueCount: missingCount + zeroStockCount,
      recentIssueCount: recentIssueCount,
      dealerTotalProducts: dealerList.length
    },
    items: items
  };
}


function ensureLifecycleSheet_(ss) {
  var lcSheet = ss.getSheetByName("Stock_Lifecycle");
  if (!lcSheet) {
    lcSheet = ss.insertSheet("Stock_Lifecycle");
    lcSheet.appendRow([
      "Row ID", "Invoice No", "Brand", "Model Name", "Inward Qty", "Inward Time",
      "Purchase Time", "Purchase By", "Billing Time", "Billing By",
      "App Live Time", "App Live By", "Putaway Time", "Putaway By", "Rack / Note", "Last Updated"
    ]);
    lcSheet.getRange(1, 1, 1, 16).setFontWeight("bold").setBackground("#dbeafe");
    lcSheet.setFrozenRows(1);
  }
  return lcSheet;
}

function getStockLifecycleTracker() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stockSheet = ss.getSheetByName("Stock Inward");
  if (!stockSheet) {
    return {
      ok: false,
      error: "Stock Inward sheet nahi mili.",
      summary: { totalTracked: 0, pendingCount: 0, pendingPurchase: 0, pendingBilling: 0, pendingAppLive: 0, pendingPutaway: 0, delayedCount: 0, completedCount: 0 },
      items: []
    };
  }

  var lcSheet = ensureLifecycleSheet_(ss);
  var lcData = lcSheet.getLastRow() > 1 ? lcSheet.getRange(1, 1, lcSheet.getLastRow(), 16).getValues() : [];
  var lcMap = {};
  for (var i = 1; i < lcData.length; i++) {
    var rid = parseInt(lcData[i][0], 10);
    if (!isNaN(rid)) {
      lcMap[rid] = { lcRow: i + 1, vals: lcData[i] };
    }
  }

  var dealerLookup = getDealerCatalogLookup_(false);
  var lastRow = stockSheet.getLastRow();
  var lastCol = stockSheet.getLastColumn();
  if (lastRow < 2) {
    return {
      ok: true,
      summary: { totalTracked: 0, pendingCount: 0, pendingPurchase: 0, pendingBilling: 0, pendingAppLive: 0, pendingPutaway: 0, delayedCount: 0, completedCount: 0 },
      items: []
    };
  }

  var sData = stockSheet.getRange(1, 1, lastRow, Math.min(lastCol, 23)).getValues();
  var hRow = sData[0] || [];
  var colMap = {};
  for (var c = 0; c < hRow.length; c++) {
    var hn = String(hRow[c] || "").trim().toLowerCase();
    if (hn) colMap[hn] = c;
  }
  var getCol = function(names, defIdx) {
    for (var k = 0; k < names.length; k++) {
      var n = names[k].toLowerCase();
      if (typeof colMap[n] !== "undefined") return colMap[n];
    }
    return defIdx;
  };

  var idxDate = getCol(["date"], 0);
  var idxStaff = getCol(["staff name", "staff"], 2);
  var idxInvNo = getCol(["invoice number", "invoice no"], 6);
  var idxBrand = getCol(["brand name", "brand"], 8);
  var idxModel = getCol(["model name", "model"], 9);
  var idxCat = getCol(["category", "category "], 10);
  var idxActQty = getCol(["actual found qty", "actual qty", "received qty"], 12);
  var idxProdPhoto = getCol(["product photo", "stock photo", "product"], 19);
  var idxStatus = getCol(["qc status"], 20);

  var nowMs = new Date().getTime();
  var nowStr = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy hh:mm a");
  var dayMs = 24 * 60 * 60 * 1000;

  var items = [];
  var pendingPurchase = 0;
  var pendingBilling = 0;
  var pendingAppLive = 0;
  var pendingPutaway = 0;
  var pendingCount = 0;
  var delayedCount = 0;
  var completedCount = 0;
  var maxTrackItems = 80;

  for (var r = sData.length - 1; r >= 1; r--) {
    var row = sData[r];
    if (!row) continue;
    var qcStatus = row.length > idxStatus ? String(row[idxStatus] || "").trim().toLowerCase() : "";
    if (qcStatus === "rejected") continue;

    var actQty = parseFloat(row[idxActQty]) || 0;
    if (actQty <= 0) continue;

    var rowId = r + 1;
    var model = String(row[idxModel] || "").trim();
    var brand = String(row[idxBrand] || "").trim();
    var cat = String(row[idxCat] || "").trim();
    var displayModel = model || cat;
    if (!displayModel) continue;

    var invNo = String(row[idxInvNo] || "").trim();
    var inwardStaff = String(row[idxStaff] || "").trim();
    var inwardTime = formatTime(row[idxDate]);
    var inwardTs = parseRowTimestamp_(row[idxDate]);
    var photoUrl = row.length > idxProdPhoto ? (processPhotoField(row[idxProdPhoto]).data || "") : "";

    // Check Dealer App live status
    var dealerStatus = "MISSING_IN_APP";
    var dealerStatusLabel = "❌ App me nahi hai";
    var dealerStock = 0;
    var dealerItemCode = "";
    if (dealerLookup && dealerLookup.ok) {
      var dMatch = findBestDealerMatch_(displayModel, brand, cat, dealerLookup.exactMap, dealerLookup.list);
      if (dMatch) {
        dealerItemCode = dMatch.itemCode;
        dealerStock = dMatch.stock;
        if (!photoUrl && dMatch.imageUrl) photoUrl = dMatch.imageUrl;
        if (dMatch.stock > 0 || dMatch.alwaysLive) {
          dealerStatus = "LIVE_IN_APP";
          dealerStatusLabel = dMatch.alwaysLive && dMatch.stock <= 0 ? "✅ Always Live" : "✅ App me Live (" + dMatch.stock + " pcs)";
        } else {
          dealerStatus = "ZERO_STOCK_IN_APP";
          dealerStatusLabel = "⚠️ App me Stock 0 (" + dMatch.itemCode + ")";
        }
      }
    }

    var lcRec = lcMap[rowId];
    var vals = lcRec ? lcRec.vals : [];
    var purchaseTime = vals[6] ? formatTime(vals[6]) : "";
    var purchaseBy = String(vals[7] || "").trim();
    var billingTime = vals[8] ? formatTime(vals[8]) : "";
    var billingBy = String(vals[9] || "").trim();
    var appLiveTime = vals[10] ? formatTime(vals[10]) : "";
    var appLiveBy = String(vals[11] || "").trim();
    var putawayTime = vals[12] ? formatTime(vals[12]) : "";
    var putawayBy = String(vals[13] || "").trim();
    var rackNote = String(vals[14] || "").trim();

    // Auto-record App Live timestamp the first time it's detected as Live in Dealer App
    if (dealerStatus === "LIVE_IN_APP" && !appLiveTime) {
      appLiveTime = nowStr;
      appLiveBy = "Auto (Dealer App)";
      try {
        if (lcRec) {
          lcSheet.getRange(lcRec.lcRow, 11, 1, 2).setValues([[nowStr, appLiveBy]]);
          lcSheet.getRange(lcRec.lcRow, 16).setValue(nowStr);
        } else {
          lcSheet.appendRow([
            rowId, invNo, brand, displayModel, actQty, inwardTime,
            "", "", "", "", nowStr, appLiveBy, "", "", "", nowStr
          ]);
          lcMap[rowId] = { lcRow: lcSheet.getLastRow(), vals: [rowId, invNo, brand, displayModel, actQty, inwardTime, "", "", "", "", nowStr, appLiveBy, "", "", "", nowStr] };
        }
      } catch (autoErr) {}
    }

    var isPurchaseDone = !!purchaseTime;
    var isBillingDone = !!billingTime;
    var isAppDone = !!appLiveTime || (dealerStatus === "LIVE_IN_APP");
    var isPutawayDone = !!putawayTime;
    var allDone = isPurchaseDone && isBillingDone && isAppDone && isPutawayDone;
    var hoursSinceInward = inwardTs > 0 ? Math.floor((nowMs - inwardTs) / (60 * 60 * 1000)) : 0;
    var isDelayed = (!allDone && inwardTs > 0 && (nowMs - inwardTs) > dayMs);

    if (!isPurchaseDone) pendingPurchase++;
    if (!isBillingDone) pendingBilling++;
    if (!isAppDone) pendingAppLive++;
    if (!isPutawayDone) pendingPutaway++;
    if (allDone) completedCount++;
    else pendingCount++;
    if (isDelayed) delayedCount++;

    items.push({
      uid: "Lifecycle_" + rowId,
      sheetName: "Stock_Tracker",
      rowId: rowId,
      invoiceNo: invNo,
      brand: brand,
      category: cat,
      modelName: displayModel,
      inwardQty: actQty,
      inwardStaff: inwardStaff,
      inwardTime: inwardTime,
      hoursSinceInward: hoursSinceInward,
      isDelayed: isDelayed,
      photoUrl: photoUrl,
      dealerStatus: dealerStatus,
      dealerStatusLabel: dealerStatusLabel,
      dealerStock: dealerStock,
      dealerItemCode: dealerItemCode,
      purchaseTime: purchaseTime,
      purchaseBy: purchaseBy,
      billingTime: billingTime,
      billingBy: billingBy,
      appLiveTime: appLiveTime,
      appLiveBy: appLiveBy,
      putawayTime: putawayTime,
      putawayBy: putawayBy,
      rackNote: rackNote,
      isPurchaseDone: isPurchaseDone,
      isBillingDone: isBillingDone,
      isAppDone: isAppDone,
      isPutawayDone: isPutawayDone,
      allDone: allDone
    });

    if (items.length >= maxTrackItems) break;
  }

  return {
    ok: true,
    summary: {
      totalTracked: items.length,
      pendingCount: pendingCount,
      pendingPurchase: pendingPurchase,
      pendingBilling: pendingBilling,
      pendingAppLive: pendingAppLive,
      pendingPutaway: pendingPutaway,
      delayedCount: delayedCount,
      completedCount: completedCount
    },
    items: items
  };
}

function updateStockLifecycleStage(rowId, stage, staffName, extraNote) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { throw new Error("Server busy, 2 second baad try karein."); }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var lcSheet = ensureLifecycleSheet_(ss);
    var stockSheet = ss.getSheetByName("Stock Inward");
    var nowStr = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy hh:mm a");
    var actor = String(staffName || "Staff").trim() || "Staff";
    var note = String(extraNote || "").trim();

    var ridNum = parseInt(rowId, 10);
    var lcData = lcSheet.getLastRow() > 1 ? lcSheet.getRange(1, 1, lcSheet.getLastRow(), 1).getValues() : [];
    var targetRow = -1;
    for (var i = 1; i < lcData.length; i++) {
      if (parseInt(lcData[i][0], 10) === ridNum) {
        targetRow = i + 1;
        break;
      }
    }

    if (targetRow === -1) {
      var invNo = "", brand = "", model = "", qty = 0, inTime = "";
      if (stockSheet && ridNum >= 2 && ridNum <= stockSheet.getLastRow()) {
        var sRow = stockSheet.getRange(ridNum, 1, 1, Math.min(stockSheet.getLastColumn(), 15)).getValues()[0];
        inTime = formatTime(sRow[0]);
        invNo = String(sRow[6] || "").trim();
        brand = String(sRow[8] || "").trim();
        model = String(sRow[9] || sRow[10] || "").trim();
        qty = parseFloat(sRow[12]) || 0;
      }
      lcSheet.appendRow([ridNum, invNo, brand, model, qty, inTime, "", "", "", "", "", "", "", "", "", nowStr]);
      targetRow = lcSheet.getLastRow();
    }

    if (stage === "purchase") {
      lcSheet.getRange(targetRow, 7, 1, 2).setValues([[nowStr, actor]]);
    } else if (stage === "billing") {
      lcSheet.getRange(targetRow, 9, 1, 2).setValues([[nowStr, actor]]);
    } else if (stage === "app") {
      lcSheet.getRange(targetRow, 11, 1, 2).setValues([[nowStr, actor]]);
    } else if (stage === "putaway") {
      lcSheet.getRange(targetRow, 13, 1, 3).setValues([[nowStr, actor, note]]);
    } else {
      throw new Error("Invalid stage: " + stage);
    }

    lcSheet.getRange(targetRow, 16).setValue(nowStr);
    SpreadsheetApp.flush();
    return { ok: true, rowId: ridNum, stage: stage, timestamp: nowStr, by: actor, note: note };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
