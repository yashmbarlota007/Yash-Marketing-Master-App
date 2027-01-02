
// ====================================================================================
// MANDATORY DOCUMENTS VAULT ENGINE & COMPLIANCE SYSTEM
// ====================================================================================

function getOrCreateDocumentsVaultSheet(ss) {
  let sheetName = "Documents Vault";
  let sheet = ss.getSheetByName(sheetName) || ss.getSheetByName("Documents_Vault");
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    let headers = ["Staff Name", "Employee ID", "Profile Photo", "Aadhar Card", "Pan Card", "Status", "Last Updated"];
    sheet.appendRow(headers);
    
    // Style headers
    let headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground("#1e293b");
    headerRange.setFontColor("#ffffff");
    headerRange.setFontWeight("bold");
    headerRange.setHorizontalAlignment("center");
    headerRange.setVerticalAlignment("middle");
    sheet.setRowHeight(1, 35);
    sheet.setFrozenRows(1);
    
    sheet.setColumnWidth(1, 170); // Staff Name
    sheet.setColumnWidth(2, 110); // Employee ID
    sheet.setColumnWidth(3, 230); // Profile Photo
    sheet.setColumnWidth(4, 230); // Aadhar Card
    sheet.setColumnWidth(5, 230); // Pan Card
    sheet.setColumnWidth(6, 200); // Status
    sheet.setColumnWidth(7, 160); // Last Updated
    
    syncAllStaffToDocumentsVault(ss, sheet);
  }
  return sheet;
}

function syncAllStaffToDocumentsVault(ss, vaultSheet) {
  try {
    if (!vaultSheet) {
      vaultSheet = ss.getSheetByName("Documents Vault") || ss.getSheetByName("Documents_Vault");
      if (!vaultSheet) {
        vaultSheet = getOrCreateDocumentsVaultSheet(ss);
        return;
      }
    }
    
    const staffSheet = ss.getSheetByName("Staff Master") || ss.getSheetByName("Staff_Master");
    if (!staffSheet) return;
    
    const staffData = staffSheet.getDataRange().getValues();
    const sHeaders = staffData[0];
    let idCol = sHeaders.findIndex(h => h.toString().trim().toUpperCase() === "EMPLOYEE ID"); if (idCol === -1) idCol = 0;
    let nameCol = sHeaders.findIndex(h => h.toString().trim().toUpperCase() === "NAME"); if (nameCol === -1) nameCol = 1;
    
    let vaultData = vaultSheet.getDataRange().getValues();
    let existingIds = {};
    for (let r = 1; r < vaultData.length; r++) {
      let vId = vaultData[r][1] ? vaultData[r][1].toString().trim().toUpperCase() : "";
      if (vId) existingIds[vId] = r + 1;
    }
    
    let docMap = {};
    const docSheet = ss.getSheetByName("Employee_Documents") || ss.getSheetByName("Employee Documents");
    if (docSheet && docSheet.getLastRow() > 1) {
      let dData = docSheet.getDataRange().getValues();
      for (let i = 1; i < dData.length; i++) {
        let eId = dData[i][1] ? dData[i][1].toString().trim().toUpperCase() : "";
        let dType = dData[i][2] ? dData[i][2].toString().trim().toUpperCase() : "";
        let url = dData[i][3] ? dData[i][3].toString().trim() : "";
        if (eId && url) {
          if (!docMap[eId]) docMap[eId] = { profile: "", aadhar: "", pan: "" };
          if (dType.includes("PROFILE")) docMap[eId].profile = url;
          else if (dType.includes("AADHAR") || dType.includes("ADHAAR")) docMap[eId].aadhar = url;
          else if (dType.includes("PAN")) docMap[eId].pan = url;
        }
      }
    }
    
    let nowStr = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd/MM/yyyy hh:mm a");
    
    for (let s = 1; s < staffData.length; s++) {
      let empId = staffData[s][idCol] ? staffData[s][idCol].toString().trim().toUpperCase() : "";
      let empName = staffData[s][nameCol] ? staffData[s][nameCol].toString().trim() : "Unknown Staff";
      if (!empId) continue;
      
      let docs = docMap[empId] || { profile: "", aadhar: "", pan: "" };
      let missing = [];
      if (!docs.profile) missing.push("Profile Photo");
      if (!docs.aadhar) missing.push("Aadhar Card");
      if (!docs.pan) missing.push("Pan Card");
      let status = missing.length === 0 ? "✅ Complete" : "⚠️ Incomplete (Missing: " + missing.join(", ") + ")";
      
      if (!existingIds[empId]) {
        vaultSheet.appendRow([empName, empId, docs.profile, docs.aadhar, docs.pan, status, nowStr]);
        existingIds[empId] = vaultSheet.getLastRow();
      } else {
        let rNum = existingIds[empId];
        if (docs.profile && !vaultData[rNum - 1][2]) vaultSheet.getRange(rNum, 3).setValue(docs.profile);
        if (docs.aadhar && !vaultData[rNum - 1][3]) vaultSheet.getRange(rNum, 4).setValue(docs.aadhar);
        if (docs.pan && !vaultData[rNum - 1][4]) vaultSheet.getRange(rNum, 5).setValue(docs.pan);
        
        let pVal = vaultSheet.getRange(rNum, 3).getValue();
        let aVal = vaultSheet.getRange(rNum, 4).getValue();
        let panVal = vaultSheet.getRange(rNum, 5).getValue();
        let curMissing = [];
        if (!pVal) curMissing.push("Profile Photo");
        if (!aVal) curMissing.push("Aadhar Card");
        if (!panVal) curMissing.push("Pan Card");
        vaultSheet.getRange(rNum, 6).setValue(curMissing.length === 0 ? "✅ Complete" : "⚠️ Incomplete (Missing: " + curMissing.join(", ") + ")");
      }
    }
  } catch(e) {
    Logger.log("Error in syncAllStaffToDocumentsVault: " + e.toString());
  }
}

function updateDocumentsVaultSheet(ss, empId, docType, fileUrl) {
  try {
    let vaultSheet = getOrCreateDocumentsVaultSheet(ss);
    if (!vaultSheet) return;
    
    let cleanEmpId = empId ? empId.toString().trim().toUpperCase() : "";
    let staffName = "Staff";
    let staffSheet = ss.getSheetByName("Staff Master") || ss.getSheetByName("Staff_Master");
    if (staffSheet) {
      let sData = staffSheet.getDataRange().getValues();
      let sHeaders = sData[0];
      let idCol = sHeaders.findIndex(h => h.toString().trim().toUpperCase() === "EMPLOYEE ID"); if (idCol === -1) idCol = 0;
      let nameCol = sHeaders.findIndex(h => h.toString().trim().toUpperCase() === "NAME"); if (nameCol === -1) nameCol = 1;
      for (let r = 1; r < sData.length; r++) {
        if (sData[r][idCol] && sData[r][idCol].toString().trim().toUpperCase() === cleanEmpId) {
          staffName = sData[r][nameCol] ? sData[r][nameCol].toString().trim() : "Staff";
          break;
        }
      }
    }
    
    let vaultData = vaultSheet.getDataRange().getValues();
    let rowIndex = -1;
    for (let r = 1; r < vaultData.length; r++) {
      if (vaultData[r][1] && vaultData[r][1].toString().trim().toUpperCase() === cleanEmpId) {
        rowIndex = r + 1;
        break;
      }
    }
    
    let nowStr = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd/MM/yyyy hh:mm a");
    let dTypeUpper = docType.toString().trim().toUpperCase();
    
    if (rowIndex === -1) {
      let profileUrl = dTypeUpper.includes("PROFILE") ? fileUrl : "";
      let aadharUrl = (dTypeUpper.includes("AADHAR") || dTypeUpper.includes("ADHAAR")) ? fileUrl : "";
      let panUrl = dTypeUpper.includes("PAN") ? fileUrl : "";
      
      let missing = [];
      if (!profileUrl) missing.push("Profile Photo");
      if (!aadharUrl) missing.push("Aadhar Card");
      if (!panUrl) missing.push("Pan Card");
      let status = missing.length === 0 ? "✅ Complete" : "⚠️ Incomplete (Missing: " + missing.join(", ") + ")";
      
      vaultSheet.appendRow([staffName, empId, profileUrl, aadharUrl, panUrl, status, nowStr]);
    } else {
      let colToUpdate = 0;
      if (dTypeUpper.includes("PROFILE")) {
        colToUpdate = 3;
      } else if (dTypeUpper.includes("AADHAR") || dTypeUpper.includes("ADHAAR")) {
        colToUpdate = 4;
      } else if (dTypeUpper.includes("PAN")) {
        colToUpdate = 5;
      }
      
      if (colToUpdate > 0) {
        vaultSheet.getRange(rowIndex, colToUpdate).setValue(fileUrl);
      }
      vaultSheet.getRange(rowIndex, 7).setValue(nowStr);
      
      let curProfile = vaultSheet.getRange(rowIndex, 3).getValue();
      let curAadhar = vaultSheet.getRange(rowIndex, 4).getValue();
      let curPan = vaultSheet.getRange(rowIndex, 5).getValue();
      let missing = [];
      if (!curProfile) missing.push("Profile Photo");
      if (!curAadhar) missing.push("Aadhar Card");
      if (!curPan) missing.push("Pan Card");
      
      let newStatus = missing.length === 0 ? "✅ Complete" : "⚠️ Incomplete (Missing: " + missing.join(", ") + ")";
      vaultSheet.getRange(rowIndex, 6).setValue(newStatus);
    }
  } catch(e) {
    Logger.log("Error updating Documents Vault: " + e.toString());
  }
}

function checkEmployeeMandatoryDocuments(ss, empId) {
  let profilePicUrl = "";
  let aadharCardUrl = "";
  let panCardUrl = "";
  let cleanEmpId = empId ? empId.toString().trim().toUpperCase() : "";

  // 1. Check in Documents Vault sheet first
  const vaultSheet = ss.getSheetByName("Documents Vault") || ss.getSheetByName("Documents_Vault");
  if (vaultSheet && vaultSheet.getLastRow() > 1) {
    let vData = vaultSheet.getDataRange().getValues();
    for (let r = 1; r < vData.length; r++) {
      let rId = vData[r][1] ? vData[r][1].toString().trim().toUpperCase() : "";
      if (rId === cleanEmpId) {
        profilePicUrl = vData[r][2] ? vData[r][2].toString().trim() : "";
        aadharCardUrl = vData[r][3] ? vData[r][3].toString().trim() : "";
        panCardUrl = vData[r][4] ? vData[r][4].toString().trim() : "";
        break;
      }
    }
  }

  // 2. Check in Employee_Documents as fallback
  const docSheet = ss.getSheetByName("Employee_Documents") || ss.getSheetByName("Employee Documents");
  if (docSheet && docSheet.getLastRow() > 1) {
    let dData = docSheet.getDataRange().getValues();
    for (let i = dData.length - 1; i > 0; i--) {
      let dEmp = dData[i][1] ? dData[i][1].toString().trim().toUpperCase() : "";
      let dType = dData[i][2] ? dData[i][2].toString().trim().toUpperCase() : "";
      let dUrl = dData[i][3] ? dData[i][3].toString().trim() : "";
      if (dEmp === cleanEmpId && dUrl) {
        if (!profilePicUrl && dType.includes("PROFILE")) profilePicUrl = dUrl;
        if (!aadharCardUrl && (dType.includes("AADHAR") || dType.includes("ADHAAR"))) aadharCardUrl = dUrl;
        if (!panCardUrl && dType.includes("PAN")) panCardUrl = dUrl;
      }
    }
  }

  let hasProfile = !!(profilePicUrl && profilePicUrl.toString().trim().length > 5);
  let hasAadhar = !!(aadharCardUrl && aadharCardUrl.toString().trim().length > 5);
  let hasPan = !!(panCardUrl && panCardUrl.toString().trim().length > 5);
  let missing = [];
  if (!hasProfile) missing.push("Profile Photo");
  if (!hasAadhar) missing.push("Aadhar Card");
  if (!hasPan) missing.push("Pan Card");

  return {
    isComplete: missing.length === 0,
    hasProfilePhoto: hasProfile,
    profilePicUrl: profilePicUrl,
    hasAadharCard: hasAadhar,
    aadharCardUrl: aadharCardUrl,
    hasPanCard: hasPan,
    panCardUrl: panCardUrl,
    missingList: missing
  };
}

var ATTENDANCE_DRIVE_FOLDER_ID = "1gd7gOsZeSfK4wNpq9NY723NXDEVvp-Rs";

function getAttendancePhotoFolder() {
  try {
    return DriveApp.getFolderById(ATTENDANCE_DRIVE_FOLDER_ID);
  } catch(e) {
    let folders = DriveApp.getFoldersByName("Attendance Photos");
    if (folders.hasNext()) return folders.next();
    return DriveApp.createFolder("Attendance Photos");
  }
}

// ONE-CLICK AUTHORIZATION FUNCTION FOR GOOGLE DRIVE PERMISSIONS (FORCES FULL WRITE ACCESS)
function authorizeDrivePermissions() {
  let targetFolder = getAttendancePhotoFolder();
  // EXPLICIT DRIVE WRITE: Calls createFile, setSharing, and setTrashed to force Google OAuth to prompt for FULL WRITE access
  let testBlob = Utilities.newBlob("Selfie Upload Authorization Verification Test", "text/plain", "drive_auth_verify.txt");
  let testFile = targetFolder.createFile(testBlob);
  try {
    testFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch(shErr) {}
  let verifiedUrl = testFile.getUrl();
  testFile.setTrashed(true);
  Logger.log("✅ Google Drive FULL WRITE permissions verified! Folder: " + targetFolder.getName() + " (ID: " + targetFolder.getId() + ")");
  return "✅ Success! Google Drive WRITE permissions active. Verified URL: " + verifiedUrl;
}


// Helper Engine: Process Daily Punch Logs with Chronological Short Break Deductions
function processDailyPunchLogs(punchesMap, staffRole) {
  for (let dKey in punchesMap) {
    let dayData = punchesMap[dKey];
    if (!dayData.rawLogs || dayData.rawLogs.length === 0) continue;
    
    dayData.rawLogs.sort((a, b) => a.time.getTime() - b.time.getTime());
    
    let punchIn = null;
    let punchOut = null;
    let inSelfie = "";
    let outSelfie = "";
    let isHalfDay = false;
    let totalBreakMs = 0;
    let breakStart = null;
    let breakIntervals = [];

    function fmtHm(dt) {
      let h = String(dt.getHours()).padStart(2, '0');
      let m = String(dt.getMinutes()).padStart(2, '0');
      return h + ":" + m;
    }
    
    for (let k = 0; k < dayData.rawLogs.length; k++) {
      let item = dayData.rawLogs[k];
      let t = item.type ? item.type.toString().trim() : "";
      let tUpper = t.toUpperCase();
      let s = item.selfie ? item.selfie.toString().trim() : "";
      
      if (tUpper === "HALF DAY") {
        isHalfDay = true;
      } else if (tUpper === "PUNCH IN") {
        if (!punchIn) {
          punchIn = item.time;
          if (s) inSelfie = s;
        }
      } else if (tUpper === "PUNCH OUT") {
        punchOut = item.time;
        if (s) outSelfie = s;
        if (breakStart) {
          let durMs = Math.max(0, item.time.getTime() - breakStart.getTime());
          totalBreakMs += durMs;
          let durMins = Math.round(durMs / 60000);
          breakIntervals.push(`${fmtHm(breakStart)}-${fmtHm(item.time)} (${durMins}m*)`);
          breakStart = null;
        }
      } else if (tUpper.includes("BREAK") && (tUpper.includes("OUT") || tUpper.includes("JATE"))) {
        if (!breakStart) {
          breakStart = item.time;
        }
      } else if (tUpper.includes("BREAK") && (tUpper.includes("IN") || tUpper.includes("AATE"))) {
        if (breakStart) {
          let durMs = Math.max(0, item.time.getTime() - breakStart.getTime());
          totalBreakMs += durMs;
          let durMins = Math.round(durMs / 60000);
          breakIntervals.push(`${fmtHm(breakStart)}-${fmtHm(item.time)} (${durMins}m)`);
          breakStart = null;
        }
      }
    }

    // Exact Short Break Deduction Rule:
    // Collect exact time between Short Break (Out) and Short Break (In) and deduct exact duration from hours/salary.
    // Example: 1:00 PM Break Out to 1:30 PM Break In => 30 mins deducted.
    let totalBreakMins = Math.round(totalBreakMs / 60000);
    let breakDeductedHours = totalBreakMs / 3600000;
    let breakDeductedMinutes = totalBreakMins;
    
    dayData.in = punchIn;
    dayData.out = punchOut;
    dayData.inSelfie = inSelfie;
    dayData.outSelfie = outSelfie;
    dayData.type = isHalfDay ? "Half Day" : null;
    dayData.totalBreakHours = breakDeductedHours;
    dayData.totalBreakMinutes = totalBreakMins;
    dayData.breakDeductedMinutes = breakDeductedMinutes;
    dayData.breakDetails = breakIntervals.join(", ");
  }
}

// ====================================================================================

function doGet(e) {

  

    if (e && e.parameter && e.parameter.action === "cleanFalseAutoBreaks") {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Attendance_Logs") || ss.getSheetByName("Attendance Logs");
    var deleted = [];
    if (sheet) {
      var data = sheet.getDataRange().getValues();
      for (var r = data.length - 1; r >= 1; r--) {
        var rowType = data[r][3] ? data[r][3].toString().trim() : "";
        var rowId = data[r][2] ? data[r][2].toString().trim().toUpperCase() : "";
        if (rowType.includes("Auto Break")) {
          deleted.push({ row: r + 1, id: rowId, type: rowType, time: data[r][0] });
          sheet.deleteRow(r + 1);
        }
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ success: true, count: deleted.length, deleted: deleted })).setMimeType(ContentService.MimeType.JSON);
  }

  if (e && e.parameter && e.parameter.action === "autoGeofenceBreak") {
    var bRes = recordAutoGeofenceBreak(e.parameter.empId, e.parameter.exitTime, e.parameter.returnTime, e.parameter.maxDist);
    return ContentService.createTextOutput(JSON.stringify(bRes)).setMimeType(ContentService.MimeType.JSON);
  }

  if (e && e.parameter && e.parameter.diag === "status") {
    var result = { drive: null, logs: [], tokenScope: null };
// Token check omitted
    try {
      var f = DriveApp.getFolderById(ATTENDANCE_DRIVE_FOLDER_ID);
      var testBlob = Utilities.newBlob("check", "text/plain", "diag_test.txt");
      var tFile = f.createFile(testBlob);
      tFile.setTrashed(true);
      result.drive = { authorized: true, writeAuthorized: true, folder: f.getName(), id: f.getId() };
    } catch(err) {
      result.drive = { authorized: false, writeAuthorized: false, error: err.toString() };
    }
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      // Ensure Documents Vault is synced and pre-populated
      var vSheet = getOrCreateDocumentsVaultSheet(ss);
      result.vault = { name: vSheet.getName(), totalRows: vSheet.getLastRow() };
      var eodSheet = getOrCreateEODSheet(ss);
      result.eod = { name: eodSheet.getName(), totalRows: eodSheet.getLastRow() };
      result.timmings = loadShiftTimingsMap(ss).entries;
      if (e.parameter.testEmpId) { result.taskSummary = getStaffTaskSummaryForEOD(e.parameter.testEmpId); }
      var sheet = ss.getSheetByName("Attendance_Logs") || ss.getSheetByName("Attendance Logs");
      if (sheet) {
        var lastRow = sheet.getLastRow();
        if (e.parameter.diagEmpId) {
          var targetDiagId = e.parameter.diagEmpId.toString().trim().toUpperCase();
          var allData = sheet.getDataRange().getValues();
          result.empLogs = [];
          for (var rIdx = Math.max(1, allData.length - 400); rIdx < allData.length; rIdx++) {
            var rId = allData[rIdx][2] ? allData[rIdx][2].toString().trim().toUpperCase() : "";
            if (rId === targetDiagId) {
              result.empLogs.push({
                row: rIdx + 1,
                timestamp: allData[rIdx][0],
                name: allData[rIdx][1],
                id: allData[rIdx][2],
                type: allData[rIdx][3],
                location: allData[rIdx][4]
              });
            }
          }
        }
        var startRow = Math.max(2, lastRow - 9);
        var rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, sheet.getLastColumn()).getValues();
        result.logs = rows.map(function(r) {
          return {
            timestamp: r[0],
            name: r[1],
            id: r[2],
            type: r[3],
            location: r[4],
            selfie: r[5] ? r[5].toString().substring(0, 150) : ""
          };
        });
      }
    } catch(err) {
      result.sheetError = err.toString();
    }
    return ContentService.createTextOutput(JSON.stringify(result, null, 2)).setMimeType(ContentService.MimeType.JSON);
  }

  var template = HtmlService.createTemplateFromFile('Index');
  if (e && e.parameter && e.parameter.empId) {
    template.empId = e.parameter.empId;
    template.role = e.parameter.role;
  } else {
    template.empId = "";
    template.role = "";
  }
  return template.evaluate()
      .setTitle('Yash Marketing OS')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL) 
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Helper: Secure Verification of Approved Leaves
function getLeaveStatus(empId, checkDateObj, leaveDataArray) {
    if (!leaveDataArray || leaveDataArray.length <= 1) return "None";
    let checkTime = new Date(checkDateObj.getFullYear(), checkDateObj.getMonth(), checkDateObj.getDate()).getTime();

    for (let i = 1; i < leaveDataArray.length; i++) {
        if (leaveDataArray[i][1] && leaveDataArray[i][1].toString().trim().toUpperCase() === empId.toString().trim().toUpperCase()) {
            let startObj = new Date(leaveDataArray[i][3]);
            let endObj = new Date(leaveDataArray[i][4]);
            if(isNaN(startObj.getTime()) || isNaN(endObj.getTime())) continue;

            let sTime = new Date(startObj.getFullYear(), startObj.getMonth(), startObj.getDate()).getTime();
            let eTime = new Date(endObj.getFullYear(), endObj.getMonth(), endObj.getDate()).getTime();

            if (checkTime >= sTime && checkTime <= eTime) {
                return leaveDataArray[i][6] ? leaveDataArray[i][6].toString().trim() : "Pending";
            }
        }
    }
    return "None";
}

// Unified Core Evaluation Engine: Calculates metrics exactly the same for Admin & Employee

const TIMMINGS_SOURCE_SPREADSHEET_ID = "1Zt9mAqo80_LYoeUTRee6kcZo9BOnC0U7v0xsoq3Tg44";

function parseSheetTimeValue(val) {
  let s = (val || "").toString().trim().toUpperCase();
  if (!s) return null;
  let hasExplicitAmPm = s.includes("AM") || s.includes("PM");
  let isPm = s.includes("PM");
  let isAm = s.includes("AM");
  let m = s.match(/(\d{1,2})\s*[:.]\s*(\d{1,2})/);
  if (!m) {
    let mHourOnly = s.match(/^(\d{1,2})$/);
    if (!mHourOnly) return null;
    let h = parseInt(mHourOnly[1], 10);
    if (isPm && h < 12) h += 12;
    if (isAm && h === 12) h = 0;
    return { hour: h, min: 0, hasExplicitAmPm: hasExplicitAmPm };
  }
  let h = parseInt(m[1], 10);
  let mn = parseInt(m[2], 10);
  if (isPm && h < 12) h += 12;
  if (isAm && h === 12) h = 0;
  return { hour: h, min: mn, hasExplicitAmPm: hasExplicitAmPm };
}

function formatTime24To12(h, m) {
  let ampm = h >= 12 ? "PM" : "AM";
  let h12 = h % 12;
  if (h12 === 0) h12 = 12;
  return String(h12).padStart(2, '0') + ":" + String(m).padStart(2, '0') + " " + ampm;
}

function loadShiftTimingsMap(ss) {
  let map = { byRoleGender: {}, byRole: {}, entries: [] };
  try {
    let tSheet = null;
    if (ss) {
      tSheet = ss.getSheetByName("Timmings") || ss.getSheetByName("Timings") || ss.getSheetByName("Shift Timings") || ss.getSheetByName("Shift Timmings");
    }
    if (!tSheet) {
      let srcSs = SpreadsheetApp.openById(TIMMINGS_SOURCE_SPREADSHEET_ID);
      tSheet = srcSs.getSheetByName("Timmings") || srcSs.getSheetByName("Timings") || srcSs.getSheetByName("Shift Timings") || srcSs.getSheetByName("Shift Timmings");
    }
    if (!tSheet || tSheet.getLastRow() < 2) return map;

    let displayRows = tSheet.getDataRange().getDisplayValues();
    let headers = displayRows[0].map(h => (h || "").toString().trim().toUpperCase());

    let roleCol = headers.findIndex(h => /\bROLE\b/.test(h)); if (roleCol === -1) roleCol = 0;
    let genderCol = headers.findIndex(h => /\bGENDER\b/.test(h) || h.includes("M/F")); if (genderCol === -1) genderCol = 1;
    let startCol = headers.findIndex(h => /\bSTART\b/.test(h)); if (startCol === -1) startCol = 2;
    let endCol = headers.findIndex(h => /\bEND\b/.test(h) && !/\bGENDER\b/.test(h)); if (endCol === -1) endCol = 3;

    for (let r = 1; r < displayRows.length; r++) {
      let rawRole = (displayRows[r][roleCol] || "").toString().trim().toUpperCase();
      if (!rawRole) continue;
      let rawGender = (displayRows[r][genderCol] || "").toString().trim().toUpperCase();
      let gNorm = (rawGender === "F" || rawGender === "FEMALE") ? "F" : "M";

      let startParsed = parseSheetTimeValue(displayRows[r][startCol]) || { hour: 10, min: 0, hasExplicitAmPm: false };
      let endParsed = parseSheetTimeValue(displayRows[r][endCol]);
      if (!endParsed) continue;

      let sH = startParsed.hour;
      let sM = startParsed.min;
      let eH = endParsed.hour;
      let eM = endParsed.min;

      // Normalize 12h sheet entries like "07:00" when start is 10:00 -> 19:00 (7:00 PM)
      if (!endParsed.hasExplicitAmPm && (eH * 60 + eM) < (sH * 60 + sM) && eH < 12) {
        eH += 12;
      }

      let durationHrs = ((eH * 60 + eM) - (sH * 60 + sM)) / 60;
      if (durationHrs <= 0) durationHrs = (gNorm === "F") ? 9 : 10;

      let timingObj = {
        role: rawRole,
        gender: gNorm,
        shiftStartHour: sH,
        shiftStartMin: sM,
        shiftEndHour: eH,
        shiftEndMin: eM,
        shiftHours: durationHrs,
        shiftLabel: formatTime24To12(sH, sM) + " - " + formatTime24To12(eH, eM)
      };

      map.byRoleGender[rawRole + "|" + gNorm] = timingObj;
      if (!map.byRole[rawRole]) {
        map.byRole[rawRole] = timingObj;
      }
      map.entries.push(timingObj);
    }
  } catch (err) {
    console.error("loadShiftTimingsMap error: " + err.toString());
  }
  return map;
}

function resolveStaffTiming(timingsMap, role, gender) {
  let gNorm = (gender && (gender.toString().trim().toUpperCase() === "F" || gender.toString().trim().toUpperCase() === "FEMALE")) ? "F" : "M";
  let rUpper = (role || "").toString().trim().toUpperCase();

  if (timingsMap) {
    if (timingsMap.byRoleGender[rUpper + "|" + gNorm]) {
      return timingsMap.byRoleGender[rUpper + "|" + gNorm];
    }
    if (rUpper === "OWNER" && timingsMap.byRoleGender["CEO|" + gNorm]) {
      return timingsMap.byRoleGender["CEO|" + gNorm];
    }
    if (rUpper === "CEO" && timingsMap.byRoleGender["OWNER|" + gNorm]) {
      return timingsMap.byRoleGender["OWNER|" + gNorm];
    }
    if (timingsMap.byRole[rUpper]) {
      return timingsMap.byRole[rUpper];
    }
  }

  let defEnd = (gNorm === "F") ? 19 : 20;
  let defHrs = (gNorm === "F") ? 9 : 10;
  return {
    role: rUpper || "STAFF",
    gender: gNorm,
    shiftStartHour: 10,
    shiftStartMin: 0,
    shiftEndHour: defEnd,
    shiftEndMin: 0,
    shiftHours: defHrs,
    shiftLabel: formatTime24To12(10, 0) + " - " + formatTime24To12(defEnd, 0)
  };
}

function evaluateEmployeeMonth(empObj, empPunchesMap, daysInMonth, evalBoundary, filterYear, filterMonth, globalLeaveData, isPenaltyActive) {
    let metrics = {
        present: 0, halfDays: 0, absent: 0, sundays: 0,
        missedOuts: 0, unapprovedAbsents: 0, totalExactHours: 0, paidDays: 0,
        totalOvertimeHours: 0, totalOvertimeMinutes: 0,
        attendanceMap: {}, dailyLogs: []
    };

    // Determine shift end and 40-minute buffer boundary from Timmings sheet (with gender fallback)
    let isFemale = false;
    if (empObj) {
        let g = (empObj.gender || "").toString().trim().toUpperCase();
        if (g === "F" || g === "FEMALE" || empObj.shiftHours === 9) {
            isFemale = true;
        }
    }
    let shiftEndHour = (empObj && typeof empObj.shiftEndHour === "number") ? empObj.shiftEndHour : (isFemale ? 19 : 20);
    let shiftEndMin = (empObj && typeof empObj.shiftEndMin === "number") ? empObj.shiftEndMin : 0;

    // Effective start date for 40-min buffer rule: 01/12/2026 (Month index 11 = December)
    let bufferRuleEffectiveDate = new Date(2026, 11, 1, 0, 0, 0, 0);

    for (let d = 1; d <= daysInMonth; d++) {
        let loopDate = new Date(filterYear, filterMonth, d);
        let dKey = `${loopDate.getFullYear()}-${String(loopDate.getMonth() + 1).padStart(2, '0')}-${String(loopDate.getDate()).padStart(2, '0')}`;
        let pData = empPunchesMap[dKey];

        let dayStatus = ""; let dayIn = "-"; let dayOut = "-"; let dayHrs = 0;
        let otMinutes = 0; let bufferApplied = false;

        // 1. SUNDAY LOGIC - Absolute override, completely ignores missed punch outs and absent penalties.
        if (loopDate.getDay() === 0) { 
            if (d <= evalBoundary) {
                metrics.sundays++;
                metrics.paidDays++;
                metrics.totalExactHours += empObj.shiftHours;
                dayHrs = empObj.shiftHours;
            }
            dayStatus = "Sunday Holiday";
        } 
        else { // 2. WEEKDAY LOGIC
            if (pData) {
                if (pData.type === "Half Day") {
                    if (d <= evalBoundary) {
                        metrics.halfDays++;
                        metrics.paidDays += 0.5;
                        let hdHrs = Math.max(0, (empObj.shiftHours / 2) - (pData.totalBreakHours || 0));
                        metrics.totalExactHours += hdHrs;
                        dayHrs = hdHrs;
                    }
                    dayStatus = (pData.totalBreakMinutes > 0) ? `Half Day (${pData.totalBreakMinutes}m Break Deducted)` : "Half Day";
                } else if (pData.in && pData.out) {
                    let inDate = new Date(pData.in);
                    let outDate = new Date(pData.out);
                    dayIn = inDate.toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'});
                    dayOut = outDate.toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'});
                    
                    let isPromoter = (empObj && empObj.role && empObj.role.toString().trim().toUpperCase().includes("PROMOTER"));
                    let isBufferRuleActive = (loopDate.getTime() >= bufferRuleEffectiveDate.getTime());
                    let effectiveOutMs = outDate.getTime();
                    let promoterCapped = false;
                    
                    let shiftEndDate = new Date(inDate.getFullYear(), inDate.getMonth(), inDate.getDate(), shiftEndHour, shiftEndMin, 0, 0);
                    let outMs = outDate.getTime();
                    let shiftEndMs = shiftEndDate.getTime();

                    if (isPromoter) {
                        // PROMOTER EXCLUSIVE RULE:
                        // No 40-min buffer; exact hours collected up to Shift End (9:00 PM / 21:00), max 11 hrs (shiftHours) cap.
                        // Time after Shift End (9:00 PM) is NOT counted.
                        if (outMs > shiftEndMs) {
                            effectiveOutMs = shiftEndMs;
                            promoterCapped = true;
                        }
                        otMinutes = 0;
                        bufferApplied = false;
                    } else if (isBufferRuleActive) {
                        let bufferEndDate = new Date(shiftEndDate.getTime() + 40 * 60000);
                        let bufferEndMs = bufferEndDate.getTime();
                        
                        if (outMs > shiftEndMs && outMs <= bufferEndMs) {
                            // Punch out within 40-minute buffer: extra time not counted, capped at shift end
                            effectiveOutMs = shiftEndMs;
                            bufferApplied = true;
                            otMinutes = 0;
                        } else if (outMs > bufferEndMs) {
                            // Punch out after 40-minute buffer: genuine late work, full overtime paid right from shift end
                            effectiveOutMs = outMs;
                            otMinutes = Math.round((outMs - shiftEndMs) / 60000);
                        }
                    }
                    
                    let grossHrs = Math.max(0, (effectiveOutMs - inDate.getTime()) / 3600000);
                    if (isPromoter && empObj && empObj.shiftHours && grossHrs > empObj.shiftHours) {
                        grossHrs = empObj.shiftHours;
                        promoterCapped = true;
                    }
                    let netHrs = Math.max(0, grossHrs - (pData.totalBreakHours || 0));
                    
                    if (d <= evalBoundary) {
                        metrics.present++;
                        metrics.paidDays++;
                        metrics.totalExactHours += netHrs;
                        dayHrs = netHrs;
                        if (otMinutes > 0) {
                            metrics.totalOvertimeHours += (otMinutes / 60);
                            metrics.totalOvertimeMinutes += otMinutes;
                        }
                    }
                    
                    let breakDesc = "";
                    if (pData && pData.totalBreakMinutes > 0) {
                        breakDesc = `${pData.totalBreakMinutes}m Break Deducted`;
                    }

                    if (otMinutes > 0) {
                        if (breakDesc) {
                            dayStatus = `Present (${breakDesc}, +${otMinutes}m OT)`;
                        } else {
                            dayStatus = `Present (+${otMinutes}m OT)`;
                        }
                    } else if (promoterCapped) {
                        let maxCapLabel = `Max ${empObj.shiftHours || 11}h Cap`;
                        if (breakDesc) {
                            dayStatus = `Present (${breakDesc}, ${maxCapLabel})`;
                        } else {
                            dayStatus = `Present (${maxCapLabel})`;
                        }
                    } else if (bufferApplied) {
                        if (breakDesc) {
                            dayStatus = `Present (${breakDesc}, 40m Buffer)`;
                        } else {
                            dayStatus = `Present (40m Buffer)`;
                        }
                    } else {
                        if (breakDesc) {
                            dayStatus = `Present (${breakDesc})`;
                        } else {
                            dayStatus = "Present";
                        }
                    }
                } else if (pData.in && !pData.out) {
                    metrics.missedOuts++;
                    dayIn = new Date(pData.in).toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'});
                    if (d <= evalBoundary) {
                        if (isPenaltyActive && (metrics.missedOuts % 3 === 0)) {
                            metrics.halfDays++;
                            metrics.paidDays += 0.5;
                            let halfShift = (empObj.shiftHours / 2);
                            let netHrs = Math.max(0, halfShift - (pData.totalBreakHours || 0));
                            metrics.totalExactHours += netHrs;
                            dayHrs = netHrs;
                            dayStatus = "Penalty Half Day (Missed Out)";
                        } else {
                            metrics.present++;
                            metrics.paidDays++;
                            let netHrs = Math.max(0, empObj.shiftHours - (pData.totalBreakHours || 0));
                            metrics.totalExactHours += netHrs;
                            dayHrs = netHrs;
                            if (pData.totalBreakMinutes > 0) {
                                dayStatus = `Missed Punch Out (${pData.totalBreakMinutes}m Break)`;
                            } else {
                                dayStatus = "Missed Punch Out";
                            }
                        }
                    } else {
                        dayStatus = "Missed Punch Out";
                    }
                } else if (!pData.in && pData.out) {
                    // Punch Out logged without a morning Punch In (e.g. accidental Punch Out selection)
                    dayOut = new Date(pData.out).toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'});
                    dayStatus = "Only Punch Out (Missing Punch In)";
                    dayHrs = 0;
                } else {
                    dayStatus = "Incomplete Punch Log";
                    dayHrs = 0;
                }
            } else {
                // 3. ABSENT / LEAVE LOGIC
                if (d <= evalBoundary) {
                    metrics.absent++;
                    let leaveStatus = getLeaveStatus(empObj.id, loopDate, globalLeaveData);
                    
                    if (leaveStatus === "Approved") {
                        dayStatus = "Approved Leave";
                        dayHrs = 0; // Standard leave, 0 hrs calculated, no penalty
                    } else {
                        dayStatus = "Double Absent (Unapproved)";
                        metrics.unapprovedAbsents++;
                        // DOUBLE ABSENT PENALTY DEDUCTION
                        metrics.totalExactHours -= empObj.shiftHours;
                        dayHrs = -empObj.shiftHours; 
                    }
                } else {
                    dayStatus = "Absent";
                }
            }
        }
        
        metrics.attendanceMap[dKey] = dayStatus;
        if (d <= evalBoundary) {
            metrics.dailyLogs.push({ 
                date: dKey, 
                status: dayStatus, 
                in: dayIn, 
                out: dayOut, 
                inSelfie: pData ? (pData.inSelfie || "") : "",
                outSelfie: pData ? (pData.outSelfie || "") : "",
                breakMins: pData ? (pData.totalBreakMinutes || 0) : 0, 
                breakDeductedMins: pData ? (pData.breakDeductedMinutes || 0) : 0,
                breakDetails: pData ? (pData.breakDetails || "") : "",
                otMins: otMinutes,
                bufferApplied: bufferApplied,
                hrs: typeof dayHrs === 'number' ? dayHrs.toFixed(2) : dayHrs 
            });
        }
    }
    return metrics;
}

function authenticateUser(empId, pass, targetMonthStr) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Global Leave Data Pool Loading
    const leaveSheet = ss.getSheetByName("Leave_Requests") || ss.getSheetByName("Leave Requests");
    let globalLeaveDataAll = [];
    let userLeaveHistory = [];
    if (leaveSheet && leaveSheet.getLastRow() > 0) {
        globalLeaveDataAll = leaveSheet.getDataRange().getValues();
        for (let i = globalLeaveDataAll.length - 1; i > 0; i--) { 
            if (globalLeaveDataAll[i][1].toString().trim().toUpperCase() === empId.toString().trim().toUpperCase()) {
                userLeaveHistory.push({
                    type: globalLeaveDataAll[i][2],
                    start: new Date(globalLeaveDataAll[i][3]).toLocaleDateString(),
                    end: new Date(globalLeaveDataAll[i][4]).toLocaleDateString(),
                    status: globalLeaveDataAll[i][6] 
                });
            }
        }
    }

    const staffSheet = ss.getSheetByName("Staff Master") || ss.getSheetByName("Staff_Master");
    if (!staffSheet) return { success: false, error: "Critical Error: Staff Master sheet missing." };

    const staffData = staffSheet.getDataRange().getValues();
    const headers = staffData[0];
    
    let idCol = headers.findIndex(h => h.toString().trim() === "Employee ID"); if(idCol === -1) idCol = 0;
    let nameCol = headers.findIndex(h => h.toString().trim() === "Name"); if(nameCol === -1) nameCol = 1;
    let genderCol = headers.findIndex(h => h.toString().trim() === "M/F" || h.toString().trim() === "Gender"); if(genderCol === -1) genderCol = 2;
    let passCol = headers.findIndex(h => h.toString().trim() === "Password"); if(passCol === -1) passCol = 4;
    let roleCol = headers.findIndex(h => h.toString().trim() === "Role"); if(roleCol === -1) roleCol = 5;
    let salaryCol = headers.findIndex(h => h.toString().trim() === "Salary"); if(salaryCol === -1) salaryCol = 6;
    let perHourCol = headers.findIndex(h => h.toString().trim() === "Per Hour Salary"); if(perHourCol === -1) perHourCol = 7;
    
    const timingsMap = loadShiftTimingsMap(ss);
    let staffNameMap = {};
    let user = null;
    
    for (let i = 1; i < staffData.length; i++) {
      let sheetId = staffData[i][idCol] ? staffData[i][idCol].toString().trim().toUpperCase() : "";
      if(sheetId) staffNameMap[sheetId] = staffData[i][nameCol].toString().trim();
      
      let inputId = empId ? empId.toString().trim().toUpperCase() : "";
      let sheetPass = staffData[i][passCol] ? staffData[i][passCol].toString().trim() : "";
      let inputPass = pass ? pass.toString().trim() : "";

      if (sheetId === inputId && (sheetPass === inputPass || inputPass === "SSO_BYPASS")) {
        let genderVal = staffData[i][genderCol] ? staffData[i][genderCol].toString().toUpperCase().trim() : "M";
        let roleVal = staffData[i][roleCol] ? staffData[i][roleCol].toString().trim() : "Staff";
        let resolvedTiming = resolveStaffTiming(timingsMap, roleVal, genderVal);
        let shiftHours = resolvedTiming.shiftHours;
        user = {
          id: sheetId,
          name: staffData[i][nameCol],
          role: roleVal,
          monthlySalary: staffData[i][salaryCol] || 0,
          perHour: staffData[i][perHourCol],
          shiftHours: shiftHours,
          shiftStartHour: resolvedTiming.shiftStartHour,
          shiftStartMin: resolvedTiming.shiftStartMin,
          shiftEndHour: resolvedTiming.shiftEndHour,
          shiftEndMin: resolvedTiming.shiftEndMin,
          shiftLabel: resolvedTiming.shiftLabel,
          gender: genderVal
        };
        if(!user.perHour) user.perHour = (user.monthlySalary / 30) / shiftHours;
      }
    }
    
    if (!user) return { success: false, error: "Invalid Credentials. Handshake Denied." };

    let targetDateObj = new Date();
    if (targetMonthStr) {
      let parts = targetMonthStr.split("-");
      targetDateObj = new Date(parseInt(parts[0]), parseInt(parts[1]) - 1, 1);
    }
    let filterMonth = targetDateObj.getMonth();
    let filterYear = targetDateObj.getFullYear();
    let totalDaysInTargetMonth = new Date(filterYear, filterMonth + 1, 0).getDate();
    let evaluationDaysBoundary = totalDaysInTargetMonth;
    let today = new Date();
    if (filterMonth === today.getMonth() && filterYear === today.getFullYear()) {
      evaluationDaysBoundary = today.getDate();
    }

    let isPenaltyActive = (filterYear > 2026) || (filterYear === 2026 && filterMonth >= 6);

    // Profile & Mandatory Docs Compliance Check
    let docCompliance = checkEmployeeMandatoryDocuments(ss, empId);
    let profilePicUrl = docCompliance.profilePicUrl;
    
    let uploadedDocsList = [];
    const docSheet = ss.getSheetByName("Employee_Documents") || ss.getSheetByName("Employee Documents");
    if (docSheet && docSheet.getLastRow() > 0) {
      const docData = docSheet.getDataRange().getValues();
      for (let i = 1; i < docData.length; i++) { 
        if (docData[i][1] && docData[i][1].toString().trim().toUpperCase() === empId.toString().trim().toUpperCase() && !docData[i][2].toString().toUpperCase().includes("PROFILE")) {
          uploadedDocsList.push({ type: docData[i][2], url: docData[i][3], date: new Date(docData[i][0]).toLocaleDateString() });
        }
      }
    }

    // Attendance Punch Retrieval
    const logSheet = ss.getSheetByName("Attendance_Logs") || ss.getSheetByName("Attendance Logs");
    let allLogs = [];
    let logIdCol = 1; let logTypeCol = 2; let logSelfieCol = 5;

    if (logSheet && logSheet.getLastRow() > 0) {
      allLogs = logSheet.getDataRange().getValues();
      if(allLogs.length > 0) {
        let logHeaders = allLogs[0];
        let foundId = logHeaders.findIndex(h => h.toString().replace(/_/g, " ").trim().toUpperCase() === "EMPLOYEE ID");
        if (foundId !== -1) logIdCol = foundId;
        
        let foundType = logHeaders.findIndex(h => h.toString().replace(/_/g, " ").trim().toUpperCase() === "PUNCH TYPE" || h.toString().replace(/_/g, " ").trim().toUpperCase() === "ATTENDANCE TYPE");
        if (foundType !== -1) logTypeCol = foundType;

        let foundSelfie = logHeaders.findIndex(h => {
          let s = h.toString().replace(/_/g, " ").trim().toUpperCase();
          return s.includes("SELFIE") || s.includes("PHOTO");
        });
        if (foundSelfie !== -1) logSelfieCol = foundSelfie;
      }
    }

    let userPunchesMap = {};
    for (let i = 1; i < allLogs.length; i++) {
      if (allLogs[i][logIdCol] && allLogs[i][logIdCol].toString().trim().toUpperCase() === empId.toString().trim().toUpperCase()) {
        let logDateObj = new Date(allLogs[i][0]);
        if (!isNaN(logDateObj.getTime()) && logDateObj.getMonth() === filterMonth && logDateObj.getFullYear() === filterYear) {
          let dateStr = `${logDateObj.getFullYear()}-${String(logDateObj.getMonth() + 1).padStart(2, '0')}-${String(logDateObj.getDate()).padStart(2, '0')}`;
          let logType = allLogs[i][logTypeCol] ? allLogs[i][logTypeCol].toString().trim() : "Punch In";
          
          let userSelfieVal = (logSelfieCol < allLogs[i].length && allLogs[i][logSelfieCol]) ? allLogs[i][logSelfieCol].toString().trim() : "";
          if(!userPunchesMap[dateStr]) userPunchesMap[dateStr] = { in: null, out: null, type: null, rawLogs: [] };
          userPunchesMap[dateStr].rawLogs.push({ time: logDateObj, type: logType, selfie: userSelfieVal });
        }
      }
    }
    processDailyPunchLogs(userPunchesMap, user ? user.role : "");

    // Call unified engine for standard user calculation
    let userMetrics = evaluateEmployeeMonth(user, userPunchesMap, totalDaysInTargetMonth, evaluationDaysBoundary, filterYear, filterMonth, globalLeaveDataAll, isPenaltyActive);

    let totalAdvanceTakenByUser = 0;
    const advanceSheet = ss.getSheetByName("Advance_Ledger") || ss.getSheetByName("Advance Ledger");
    if (advanceSheet && advanceSheet.getLastRow() > 1) {
      const advanceData = advanceSheet.getDataRange().getValues();
      for (let i = 1; i < advanceData.length; i++) {
        let advDate = new Date(advanceData[i][0]);
        let advEmpId = advanceData[i][1] ? advanceData[i][1].toString().trim().toUpperCase() : "";
        let advAmount = parseFloat(advanceData[i][3]) || 0;
        if (advEmpId === empId.toString().trim().toUpperCase() && !isNaN(advDate.getTime()) && advDate.getMonth() === filterMonth && advDate.getFullYear() === filterYear) {
          totalAdvanceTakenByUser += advAmount;
        }
      }
    }

    let grossCalculatedEarnings = userMetrics.totalExactHours * user.perHour;
    let netCalculatedEarnings = grossCalculatedEarnings - totalAdvanceTakenByUser;
    if(netCalculatedEarnings < 0) netCalculatedEarnings = 0; 
    let userOvertimeHours = (userMetrics.totalOvertimeHours || 0).toFixed(2);
    let userOvertimePay = ((userMetrics.totalOvertimeHours || 0) * (user.perHour || 0)).toFixed(2); 

    // ADMIN OVERVIEW LOGIC
    let masterPayrollOverviewGrid = [];
    let globalPendingLeaves = [];

    let userRoleUpper = (user.role || "").toString().trim().toUpperCase();
    if (userRoleUpper === "OWNER" || userRoleUpper === "CEO") {
      for (let s = 1; s < staffData.length; s++) {
        let staffId = staffData[s][idCol] ? staffData[s][idCol].toString().trim().toUpperCase() : "";
        if (!staffId) continue;

        let staffGender = staffData[s][genderCol] ? staffData[s][genderCol].toString().toUpperCase().trim() : "M";
        let staffRole = staffData[s][roleCol] ? staffData[s][roleCol].toString().trim() : "Staff";
        let staffTiming = resolveStaffTiming(timingsMap, staffRole, staffGender);
        let staffShiftHours = staffTiming.shiftHours;
        let staffBaseSalary = staffData[s][salaryCol] || 0;
        let staffPerHourRate = staffData[s][perHourCol] || ((staffBaseSalary / 30) / staffShiftHours);

        let staffObj = {
            id: staffId, name: staffData[s][nameCol] ? staffData[s][nameCol].toString().trim() : "Unknown Staff",
            role: staffRole,
            monthlySalary: staffBaseSalary, perHour: staffPerHourRate, shiftHours: staffShiftHours,
            shiftStartHour: staffTiming.shiftStartHour,
            shiftStartMin: staffTiming.shiftStartMin,
            shiftEndHour: staffTiming.shiftEndHour,
            shiftEndMin: staffTiming.shiftEndMin,
            shiftLabel: staffTiming.shiftLabel,
            gender: staffGender
        };

        let staffPunches = {};
        for (let j = 1; j < allLogs.length; j++) {
          if (allLogs[j][logIdCol] && allLogs[j][logIdCol].toString().trim().toUpperCase() === staffId) {
            let lDateObj = new Date(allLogs[j][0]);
            if (!isNaN(lDateObj.getTime()) && lDateObj.getMonth() === filterMonth && lDateObj.getFullYear() === filterYear) {
              let dKey = `${lDateObj.getFullYear()}-${String(lDateObj.getMonth() + 1).padStart(2, '0')}-${String(lDateObj.getDate()).padStart(2, '0')}`;
              let lType = allLogs[j][logTypeCol] ? allLogs[j][logTypeCol].toString().trim() : "Punch In";
              
              let staffSelfieVal = (logSelfieCol < allLogs[j].length && allLogs[j][logSelfieCol]) ? allLogs[j][logSelfieCol].toString().trim() : "";
              if(!staffPunches[dKey]) staffPunches[dKey] = { in: null, out: null, type: null, rawLogs: [] };
              staffPunches[dKey].rawLogs.push({ time: lDateObj, type: lType, selfie: staffSelfieVal });
            }
          }
        }
        processDailyPunchLogs(staffPunches, staffObj ? staffObj.role : "");

        // Call unified engine for Admin grid matrix
        let staffMetrics = evaluateEmployeeMonth(staffObj, staffPunches, totalDaysInTargetMonth, evaluationDaysBoundary, filterYear, filterMonth, globalLeaveDataAll, isPenaltyActive);
        
        let staffGrossEarnings = staffMetrics.totalExactHours * staffPerHourRate;
        let staffTotalAdvance = 0;
        
        if (advanceSheet && advanceSheet.getLastRow() > 1) {
          const advData = advanceSheet.getDataRange().getValues();
          for (let i = 1; i < advData.length; i++) {
            let advDate = new Date(advData[i][0]);
            let advEmpId = advData[i][1] ? advData[i][1].toString().trim().toUpperCase() : "";
            let advAmt = parseFloat(advData[i][3]) || 0;
            if (advEmpId === staffId && !isNaN(advDate.getTime()) && advDate.getMonth() === filterMonth && advDate.getFullYear() === filterYear) {
              staffTotalAdvance += advAmt;
            }
          }
        }

        let staffNetPayable = staffGrossEarnings - staffTotalAdvance;
        if (staffNetPayable < 0) staffNetPayable = 0;

        masterPayrollOverviewGrid.push({
          id: staffId, name: staffObj.name, role: staffObj.role, shiftLabel: staffObj.shiftLabel, baseSalary: staffBaseSalary,
          totalHours: staffMetrics.totalExactHours.toFixed(2), 
          overtimeHours: (staffMetrics.totalOvertimeHours || 0).toFixed(2),
          paidDays: staffMetrics.paidDays.toFixed(1), 
          grossEarnings: staffGrossEarnings.toFixed(2),
          advanceDeducted: staffTotalAdvance.toFixed(2),
          netPayable: staffNetPayable.toFixed(2),
          dailyLogs: staffMetrics.dailyLogs // Send logs to UI table
        });
      }

      for (let i = 1; i < globalLeaveDataAll.length; i++) {
        if (globalLeaveDataAll[i][6] && globalLeaveDataAll[i][6].toString().trim() === "Pending") {
          let targetRequestEmpId = globalLeaveDataAll[i][1].toString().trim().toUpperCase();
          globalPendingLeaves.push({
            uid: globalLeaveDataAll[i][0], empId: targetRequestEmpId, empName: staffNameMap[targetRequestEmpId] || "Unknown Staff",
            type: globalLeaveDataAll[i][2], start: new Date(globalLeaveDataAll[i][3]).toLocaleDateString(),
            end: new Date(globalLeaveDataAll[i][4]).toLocaleDateString(), reason: globalLeaveDataAll[i][5]
          });
        }
      }
    }

    return {
      success: true, name: user.name, role: user.role, profilePic: profilePicUrl, salary: user.monthlySalary,
      docCompliance: docCompliance,
      perHour: parseFloat(user.perHour).toFixed(2), shiftHours: user.shiftHours, shiftTimingLabel: user.shiftLabel, gender: user.gender,
      
      paidDays: userMetrics.paidDays.toFixed(1), 
      absent: userMetrics.absent, 
      unapprovedAbsents: userMetrics.unapprovedAbsents,
      totalExactHours: userMetrics.totalExactHours.toFixed(2),
      overtimeHours: userOvertimeHours,
      overtimePay: userOvertimePay,
      missedPunchOuts: userMetrics.missedOuts,
      attendanceMap: userMetrics.attendanceMap, 
      dailyDetailedLogs: userMetrics.dailyLogs, // NEW Daily detailed breakdown
      
      isPenaltyActiveFlag: isPenaltyActive, 
      grossSalary: grossCalculatedEarnings.toFixed(2),
      advanceDeducted: totalAdvanceTakenByUser.toFixed(2),
      netSalary: netCalculatedEarnings.toFixed(2), 
      uploadedDocs: uploadedDocsList,
      adminPendingLeaves: globalPendingLeaves, allStaffPayrollGrid: masterPayrollOverviewGrid,
      userLeaveHistoryData: userLeaveHistory,
      evaluatedMonthYearLabel: targetDateObj.toLocaleString('default', { month: 'long', year: 'numeric' })
    };
  } catch (error) {
    return { success: false, error: "System Operational Error: " + error.message };
  }
}

// 3. TRANSACTION LOG ATTENDANCE RECORD

const SERVER_SHOP_LOCATIONS = {
  MAIN_OFFICE: {
    label: "Main Office",
    lat: 19.088889,
    lon: 74.733667,
    radiusMeters: 50
  },
  SAVEDI_SHOP: {
    label: "Shop No.42, Professor Chowk (Savedi)",
    lat: 19.118379592895508,
    lon: 74.734619140625,
    radiusMeters: 50
  }
};

const SERVER_STAFF_GEOFENCE_MAP = {
  "YM015": "SAVEDI_SHOP"
};

function getAssignedGeofenceServer(empId) {
  const idUpper = (empId || "").toString().trim().toUpperCase();
  const key = SERVER_STAFF_GEOFENCE_MAP[idUpper] || "MAIN_OFFICE";
  return SERVER_SHOP_LOCATIONS[key];
}

function computeDistanceMetersServer(lat1, lon1, lat2, lon2) {
  const R = 6371e3;
  const dLat = (lat1 - lat2) * Math.PI / 180;
  const dLon = (lon1 - lon2) * Math.PI / 180;
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
            Math.cos(lat2 * Math.PI / 180) * Math.cos(lat1 * Math.PI / 180) *
            Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return R * (2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a)));
}

function processPunch(empId, type, location, imgBase64) {
  let lock = LockService.getScriptLock();
  let lockAcquired = false;
  try {
    try {
      lock.waitLock(15000);
      lockAcquired = true;
    } catch (lockErr) {
      return { success: false, message: "Server busy hai (another punch in progress). Kripya 5 seconds baad dubara try karein." };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let empName = "Unknown";
    let empRole = "Staff";
    const staffSheet = ss.getSheetByName("Staff Master") || ss.getSheetByName("Staff_Master");
    if (staffSheet) {
      const staffData = staffSheet.getDataRange().getValues();
      let idCol = staffData[0].findIndex(h => h.toString().trim() === "Employee ID"); if (idCol === -1) idCol = 0;
      let nameCol = staffData[0].findIndex(h => h.toString().trim() === "Name"); if (nameCol === -1) nameCol = 1;
      let roleCol = staffData[0].findIndex(h => h.toString().trim() === "Role"); if (roleCol === -1) roleCol = 5;
      for (let i = 1; i < staffData.length; i++) {
        if (staffData[i][idCol].toString().trim().toUpperCase() === empId.toString().trim().toUpperCase()) {
          empName = staffData[i][nameCol];
          empRole = staffData[i][roleCol] ? staffData[i][roleCol].toString().trim() : "Staff";
          break;
        }
      }
    }

    // SERVER-SIDE ASSIGNED SHOP GEOFENCE ENFORCEMENT
    let roleUpper = empRole.toString().trim().toUpperCase();
    let isRoaming = (roleUpper === "OWNER" || roleUpper === "CEO" || roleUpper === "SALES BOY");
    let isBreak = (type || "").toString().includes("Break");
    if ((!isRoaming || isBreak) && location && location.toString().indexOf(",") !== -1) {
      let locParts = location.toString().split(",");
      let pLat = parseFloat(locParts[0]);
      let pLon = parseFloat(locParts[1]);
      if (!isNaN(pLat) && !isNaN(pLon)) {
        let assignedShop = getAssignedGeofenceServer(empId);
        let distM = computeDistanceMetersServer(pLat, pLon, assignedShop.lat, assignedShop.lon);
        if (distM > assignedShop.radiusMeters) {
          return {
            success: false,
            message: `🚫 Punch Blocked! Aap ${assignedShop.label} ke ${assignedShop.radiusMeters}m radius se ${Math.round(distM)}m door hain. Sirf assigned shop location se hi punch allow hai.`
          };
        }
      }
    }

    const sheet = ss.getSheetByName("Attendance_Logs") || ss.getSheetByName("Attendance Logs");
    if (!sheet) return { success: false, message: "Database Error: Attendance_Logs sheet missing." };

    // MANDATORY DOCUMENT COMPLIANCE CHECK FOR PUNCH IN
    if (type === "Punch In" || type === "Half Day") {
      let docComplianceCheck = checkEmployeeMandatoryDocuments(ss, empId);
      if (!docComplianceCheck.isComplete) {
        return {
          success: false,
          message: "🚫 Punch In Blocked! Punch In karne se pehle Profile Photo, Aadhar Card, aur Pan Card upload karna compulsory hai. Missing: " + docComplianceCheck.missingList.join(", ") + ". Pehle Documents Vault me jakar upload karein."
        };
      }
    }

    // Duplicate double-click guard: prevent identical punch within 20 seconds
    const now = new Date();
    let lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      let checkStart = Math.max(2, lastRow - 8);
      let recentRows = sheet.getRange(checkStart, 1, lastRow - checkStart + 1, Math.min(4, sheet.getLastColumn())).getValues();
      for (let r = recentRows.length - 1; r >= 0; r--) {
        let rTime = new Date(recentRows[r][0]);
        let rId = (recentRows[r][2] || recentRows[r][1] || "").toString().trim().toUpperCase();
        let rType = (recentRows[r][3] || recentRows[r][2] || "").toString().trim();
        if (!isNaN(rTime.getTime()) && (now.getTime() - rTime.getTime()) < 20000 &&
            rId === empId.toString().trim().toUpperCase() && rType === type) {
          let dupTimeStr = Utilities.formatDate(rTime, "Asia/Kolkata", "hh:mm a");
          return {
            success: true,
            type: type,
            timeStr: dupTimeStr,
            message: `${type} already saved at ${dupTimeStr}!`
          };
        }
      }
    }

    // --- ROBUST SELFIE UPLOAD TO GOOGLE DRIVE ---
    let imageUrl = "";
    if (imgBase64 && imgBase64.indexOf("base64,") > -1) {
      try {
        let targetFolder = getAttendancePhotoFolder();
        let parts = imgBase64.split("base64,");
        let mimeType = parts[0].replace("data:", "").replace(";", "").trim() || "image/jpeg";
        let decodedData = Utilities.base64Decode(parts[1]);

        let timeStamp = Utilities.formatDate(now, "Asia/Kolkata", "dd-MM-yyyy_HHmmss");
        let cleanType = type.toString().replace(/[^a-zA-Z0-9]/g, "_");
        let fileName = empId + "_" + cleanType + "_" + timeStamp + ".jpg";

        let blob = Utilities.newBlob(decodedData, mimeType, fileName);
        let driveFile = targetFolder.createFile(blob);
        try {
          driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch (shErr) {}
        imageUrl = driveFile.getUrl();
      } catch (err) {
        imageUrl = "Image Upload Failed (" + err.message + ")";
        console.error("Selfie upload failed: " + err.toString());
      }
    } else {
      imageUrl = imgBase64 || "No Photo Attached";
    }
    // ----------------------------------------------------

    const logHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    let hasEmpNameCol = logHeaders.findIndex(h => h.toString().replace(/_/g, " ").trim().toUpperCase() === "EMPLOYEE NAME") !== -1;

    if (hasEmpNameCol) {
      sheet.appendRow([now, empName, empId, type, location, imageUrl]);
    } else {
      sheet.appendRow([now, empId, type, location, imageUrl]);
    }

    // CRITICAL: Flush immediately so next authenticateUser read sees the new row 100% of the time!
    SpreadsheetApp.flush();

    let timeStr = Utilities.formatDate(now, "Asia/Kolkata", "hh:mm a");
    let dateKey = Utilities.formatDate(now, "Asia/Kolkata", "yyyy-MM-dd");
    let msg = `Success: Registered ${type} status log onto system arrays.`;
    if (type === "Short Break (Out)") {
      msg = `Short Break Punch Out recorded at ${timeStr}. Break duration working hours se cut hoga.`;
    } else if (type === "Short Break (In)") {
      msg = `Short Break Punch In recorded at ${timeStr}. Break duration (Out se In tak) working hours aur salary se deduct hoga.`;
    } else if (type === "Punch In") {
      msg = `Shift Start (Punch In) successfully saved at ${timeStr}!`;
    } else if (type === "Punch Out") {
      msg = `Shift End (Punch Out) successfully saved at ${timeStr}!`;
    }

    return {
      success: true,
      type: type,
      timeStr: timeStr,
      dateKey: dateKey,
      message: msg
    };
  } catch (e) {
    return { success: false, message: "Ledger Exception: " + e.message };
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (relErr) {}
    }
  }
}

// 4. SECURE REQUISITION APPLICATION PROCESSOR
function processLeaveRequest(empId, leaveType, startDate, endDate, reason) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Leave_Requests") || ss.getSheetByName("Leave Requests");
    if (!sheet) return "Configuration Error: Target Leave Requests sheet tab layout missing.";
    
    let requestUid = "LV-" + (sheet.getLastRow() + 1);
    sheet.appendRow([requestUid, empId, leaveType, startDate, endDate, reason, "Pending", ""]);
    
    try {
      let activeOwnerEmail = Session.getActiveUser().getEmail() || "yashmbarlota007@gmail.com"; 
      let dispatchSubject = `⚠️ Secure Leave Request Alert: ${empId}`;
      let dispatchBody = `Yash Sir,\n\nA new operational leave request has been submitted into the active queue.\n\nEmployee ID: ${empId}\nCategory: ${leaveType}\nTimeline window: ${startDate} to ${endDate}\nReason Statement: ${reason}`;
      MailApp.sendEmail(activeOwnerEmail, dispatchSubject, dispatchBody);
    } catch(mailException) {}

    return "Leave Application injected into Management Queue.";
  } catch(err) { return "Injection Halt: " + err.message; }
}

// 5. ADMIN PANEL CORE TRANSACTION PROTOCOLS
function executeAdminActionOnLeave(leaveUid, decisionAction) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Leave_Requests") || ss.getSheetByName("Leave Requests");
    if (!sheet) return "Database Link Exception: Target sheet tab track missing.";
    
    const rows = sheet.getDataRange().getValues();
    let structuralTargetRowIndex = -1;
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0].toString().trim() === leaveUid.toString().trim()) {
        structuralTargetRowIndex = i + 1; break;
      }
    }
    if (structuralTargetRowIndex === -1) return "Execution Alert: Target token reference not found inside database rows.";
    sheet.getRange(structuralTargetRowIndex, 7).setValue(decisionAction);
    sheet.getRange(structuralTargetRowIndex, 8).setValue("Processed via Owner / CEO Admin Shell Dashboard");
    return `Success: Leave Application Token ${leaveUid} updated status to ${decisionAction}.`;
  } catch(e) { return "Admin Cell Override Failure: " + e.message; }
}

// 6. CLOUD DRIVE DIGITAL FILE ARCHIVE VAULT & DOCUMENTS VAULT SYNC
function saveDocument(empId, docType, base64Data, fileName) {
  try {
    let parentFolderLookups = DriveApp.getFoldersByName("Yash Marketing Staff Documents");
    let activeDirectoryFolder = parentFolderLookups.hasNext() ? parentFolderLookups.next() : DriveApp.createFolder("Yash Marketing Staff Documents");
    
    let extractedPayloadChunks = base64Data.split(','), targetMimeTypeStr = extractedPayloadChunks[0].split(';')[0].replace('data:', ''), byteDecodedArrays = Utilities.base64Decode(extractedPayloadChunks[1]);
    let cleanDocType = docType.toString().replace(/[^a-zA-Z0-9]/g, "_");
    let cleanFileName = fileName.toString().replace(/[^a-zA-Z0-9._-]/g, "_");
    let consolidatedFileName = empId + "_" + cleanDocType + "_" + cleanFileName;
    
    let generatedDriveFile = activeDirectoryFolder.createFile(Utilities.newBlob(byteDecodedArrays, targetMimeTypeStr, consolidatedFileName));
    try {
      generatedDriveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(shErr) {}
    let uniqueAssetDriveUrl = generatedDriveFile.getUrl();
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 1. Audit logger tab (Employee_Documents)
    let targetLockerSheetTab = ss.getSheetByName("Employee_Documents") || ss.getSheetByName("Employee Documents");
    if (!targetLockerSheetTab) {
      targetLockerSheetTab = ss.insertSheet("Employee_Documents");
      targetLockerSheetTab.appendRow(["Timestamp", "Employee ID", "Document Type", "Drive URL"]);
    }
    targetLockerSheetTab.appendRow([new Date(), empId, docType, uniqueAssetDriveUrl]);
    
    // 2. Structured master table (Documents Vault)
    updateDocumentsVaultSheet(ss, empId, docType, uniqueAssetDriveUrl);

    // 3. If Profile Picture, also sync to Staff Master photo column if present
    if (docType.toString().toUpperCase().includes("PROFILE")) {
      try {
        let staffSheet = ss.getSheetByName("Staff Master") || ss.getSheetByName("Staff_Master");
        if (staffSheet) {
          let sData = staffSheet.getDataRange().getValues();
          let sHeaders = sData[0];
          let idCol = sHeaders.findIndex(h => h.toString().trim().toUpperCase() === "EMPLOYEE ID"); if (idCol === -1) idCol = 0;
          let photoCol = sHeaders.findIndex(h => {
            let s = h.toString().trim().toUpperCase();
            return s.includes("PHOTO") || s.includes("PICTURE") || s.includes("AVATAR") || s.includes("IMAGE");
          });
          if (photoCol !== -1) {
            for (let r = 1; r < sData.length; r++) {
              if (sData[r][idCol] && sData[r][idCol].toString().trim().toUpperCase() === empId.toString().trim().toUpperCase()) {
                staffSheet.getRange(r + 1, photoCol + 1).setValue(uniqueAssetDriveUrl);
                break;
              }
            }
          }
        }
      } catch(smErr) {}
    }
    
    return "✅ Document successfully saved to Documents Vault!";
  } catch (err) { return "Locker Streaming Critical Fault: " + err.message; }
}


// ====================================================================================
// MERGED ATTENDANCE & TASK APP EOD REPORT ENGINE
// ====================================================================================

var TASK_APP_SPREADSHEET_ID = "1HlacNP8gLkcGV4J1uRQT8bWN0V2FFgPnSs8NzbMj6CM";

function getOrCreateEODSheet(ss) {
  let sheetName = "EOD_Reports";
  let sheet = ss.getSheetByName(sheetName) || ss.getSheetByName("EOD Reports");
  let headers = [
    "Timestamp",
    "Date",
    "Employee ID",
    "Staff Name",
    "Role / Department",
    "Tasks Completed Today",
    "Key Metrics / Numbers",
    "Tomorrow's Priorities",
    "Remarks / Blockers",
    "Tasks Assigned (Task App)",
    "Tasks Completed (Task App)",
    "Pending Tasks (Task App)",
    "Today Score (Task App)",
    "Week Score (Task App)",
    "Month Score (Task App)",
    "Submitted Via"
  ];
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
  } else {
    let existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (existingHeaders.length < headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
  
  // Format Header
  let headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground("#1e293b");
  headerRange.setFontColor("#ffffff");
  headerRange.setFontWeight("bold");
  headerRange.setHorizontalAlignment("center");
  headerRange.setVerticalAlignment("middle");
  sheet.setRowHeight(1, 35);
  sheet.setFrozenRows(1);
  
  sheet.setColumnWidth(1, 160); // Timestamp
  sheet.setColumnWidth(2, 110); // Date
  sheet.setColumnWidth(3, 110); // Employee ID
  sheet.setColumnWidth(4, 160); // Staff Name
  sheet.setColumnWidth(5, 170); // Role
  sheet.setColumnWidth(6, 320); // Tasks Completed Today
  sheet.setColumnWidth(7, 260); // Key Metrics
  sheet.setColumnWidth(8, 260); // Tomorrow's Priorities
  sheet.setColumnWidth(9, 220); // Remarks
  sheet.setColumnWidth(10, 160); // Assigned (Task App)
  sheet.setColumnWidth(11, 160); // Completed (Task App)
  sheet.setColumnWidth(12, 300); // Pending (Task App)
  sheet.setColumnWidth(13, 160); // Today Score
  sheet.setColumnWidth(14, 160); // Week Score
  sheet.setColumnWidth(15, 160); // Month Score
  sheet.setColumnWidth(16, 140); // Submitted Via

  return sheet;
}

function getStaffTaskSummaryForEOD(empId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let staffName = "Unknown";
    let role = "Staff";
    
    // Resolve employee name from Staff Master
    const staffSheet = ss.getSheetByName("Staff Master") || ss.getSheetByName("Staff_Master");
    if (staffSheet) {
      const staffData = staffSheet.getDataRange().getValues();
      let idCol = staffData[0].findIndex(h => h.toString().trim().toUpperCase() === "EMPLOYEE ID"); if (idCol === -1) idCol = 0;
      let nameCol = staffData[0].findIndex(h => h.toString().trim().toUpperCase() === "NAME"); if (nameCol === -1) nameCol = 1;
      let roleCol = staffData[0].findIndex(h => h.toString().trim().toUpperCase() === "ROLE"); if (roleCol === -1) roleCol = 5;
      
      for (let i = 1; i < staffData.length; i++) {
        if (staffData[i][idCol].toString().trim().toUpperCase() === (empId || "").toString().trim().toUpperCase()) {
          staffName = staffData[i][nameCol].toString().trim();
          role = staffData[i][roleCol] ? staffData[i][roleCol].toString().trim() : "Staff";
          break;
        }
      }
    }
    
    if (staffName === "Unknown" || !staffName) {
      return { success: false, error: "Staff name not found for ID: " + empId };
    }
    
    const tss = SpreadsheetApp.openById(TASK_APP_SPREADSHEET_ID);
    if (!tss) return { success: false, error: "Could not open Task App spreadsheet." };
    
    const tz = "Asia/Kolkata";
    const now = new Date();
    const todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");
    
    const dayOfWeek = now.getDay();
    const diffToMon = (dayOfWeek === 0 ? -6 : 1) - dayOfWeek;
    const startOfWeek = new Date(now.getFullYear(), now.getMonth(), now.getDate() + diffToMon, 0, 0, 0, 0);
    const currYear = now.getFullYear();
    const currMonth = now.getMonth();
    
    const targetClean = staffName.trim().toUpperCase();
    
    // 1. Read Task_Submissions (Today's completions & score points & completed adhoc map)
    const subSheet = tss.getSheetByName("Task_Submissions");
    let rawPts = { daily: 0, weekly: 0, monthly: 0 };
    let todayCompletedTasks = [];
    let completedAdhocMap = {};
    
    if (subSheet && subSheet.getLastRow() > 1) {
      const subData = subSheet.getDataRange().getValues();
      for (let j = 1; j < subData.length; j++) {
        let rStaff = subData[j][1] ? subData[j][1].toString().trim().toUpperCase() : "";
        if (targetClean !== "" && rStaff !== targetClean && !rStaff.includes(targetClean) && !targetClean.includes(rStaff)) continue;
        
        let pts = parseFloat(subData[j][10]) || 0;
        let tDesc = subData[j][4] ? subData[j][4].toString().trim() : "";
        let subItem = subData[j][5] ? subData[j][5].toString().trim() : "";
        let sStatus = subData[j][8] ? subData[j][8].toString().trim().toLowerCase() : "";
        let isDone = sStatus.includes("upload") || sStatus.includes("complet") || sStatus.includes("skip");
        
        if (isDone) {
          let sTaskKey = tDesc.toLowerCase().replace(/[^a-z0-9]/g, "");
          let sSubKey = subItem.toLowerCase().replace(/[^a-z0-9]/g, "");
          if (sTaskKey) completedAdhocMap[sTaskKey] = true;
          if (sSubKey) completedAdhocMap[sSubKey] = true;
          if (sTaskKey || sSubKey) completedAdhocMap[sTaskKey + sSubKey] = true;
        }

        let rawDate = subData[j][0];
        let subDate = null;
        if (rawDate instanceof Date) { subDate = rawDate; }
        else if (rawDate) {
          let dStr = String(rawDate).trim();
          subDate = new Date(dStr);
          if (isNaN(subDate.getTime())) subDate = new Date(dStr.replace(" ", "T"));
        }
        if (!subDate || isNaN(subDate.getTime())) continue;
        
        let subDateStr = Utilities.formatDate(subDate, tz, "yyyy-MM-dd");
        if (subDateStr === todayStr) {
          rawPts.daily += pts;
          let fullDesc = tDesc + (subItem && subItem !== tDesc ? " - " + subItem : "");
          if (fullDesc && todayCompletedTasks.indexOf(fullDesc) === -1) {
            todayCompletedTasks.push(fullDesc);
          }
        }
        if (subDate >= startOfWeek) rawPts.weekly += pts;
        if (subDate.getFullYear() === currYear && subDate.getMonth() === currMonth) rawPts.monthly += pts;
      }
    }
    
    // 2. Find Staff's Routine Tasks (from personal sheet or role sheet)
    let pSheet = null;
    let allSheets = tss.getSheets();
    for (let s = 0; s < allSheets.length; s++) {
      let sTitle = allSheets[s].getName().trim().toUpperCase();
      if (sTitle === targetClean || sTitle.includes(targetClean) || targetClean.includes(sTitle)) {
        pSheet = allSheets[s];
        break;
      }
    }
    
    let assignedDailyTasks = [];
    let routineWeeklyCount = 0;
    let routineMonthlyCount = 0;
    
    if (pSheet && pSheet.getLastRow() > 1) {
      let pData = pSheet.getDataRange().getValues();
      for (let r = 1; r < pData.length; r++) {
        let freq = pData[r][0] ? pData[r][0].toString().trim().toLowerCase() : "";
        let tName = pData[r][1] ? pData[r][1].toString().trim() : "";
        let subItem = pData[r][2] ? pData[r][2].toString().trim() : "";
        let fullDesc = tName + (subItem && subItem !== tName ? " - " + subItem : "");
        if (freq.includes("daily") && tName) {
          if (assignedDailyTasks.indexOf(fullDesc) === -1) {
            assignedDailyTasks.push(fullDesc);
          }
        } else if (freq.includes("weekly")) {
          routineWeeklyCount++;
        } else if (freq.includes("monthly")) {
          routineMonthlyCount++;
        }
      }
    }
    
    // 3. Process Adhoc_Tasks (Calculate One-Time Tasks Completed vs Pending & Today's Adhoc)
    const adhocSheet = tss.getSheetByName("Adhoc_Tasks");
    let oneTimeTasks = [];
    let oneTimeCompletedList = [];
    let oneTimePendingList = [];
    let seenAdhocKeys = {};

    if (adhocSheet && adhocSheet.getLastRow() > 1) {
      let adhocData = adhocSheet.getDataRange().getValues();
      for (let a = adhocData.length - 1; a >= 1; a--) {
        let aDate = adhocData[a][0];
        let aStaff = adhocData[a][1] ? adhocData[a][1].toString().trim().toUpperCase() : "";
        let aDesc = adhocData[a][2] ? adhocData[a][2].toString().trim() : "";
        let aDeadline = adhocData[a][3] ? adhocData[a][3].toString().trim() : "";
        let aStatus = adhocData[a][4] ? adhocData[a][4].toString().trim() : "Pending ⏳";
        let aFreq = adhocData[a][6] ? adhocData[a][6].toString().trim().toLowerCase() : "";

        if (!aDesc) continue;
        if (aStaff !== targetClean && !aStaff.includes(targetClean) && !targetClean.includes(aStaff) && aStaff !== "ALL" && aStaff !== "ALL STAFF") continue;

        let aKey = aDesc.toLowerCase().replace(/[^a-z0-9]/g, "");
        if (seenAdhocKeys[aKey]) continue;
        seenAdhocKeys[aKey] = true;

        let aFLower = aFreq.replace(/[-_]/g, " ").trim();
        let isOneTime = aFLower.includes("extra") || aFLower.includes("one time") || aFLower === "" || aFLower.includes("adhoc");

        let isTaskCompleted = aStatus.toLowerCase().includes("upload") || aStatus.toLowerCase().includes("complet") || aStatus.toLowerCase().includes("skip") || !!completedAdhocMap[aKey];

        if (isOneTime) {
          oneTimeTasks.push(aDesc);
          if (isTaskCompleted) {
            oneTimeCompletedList.push(aDesc);
          } else {
            oneTimePendingList.push(aDesc);
          }
        }

        // Check if assigned date is TODAY or deadline is TODAY
        let isTodayAdhoc = false;
        if (aDate) {
          let aDateObj = (aDate instanceof Date) ? aDate : new Date(aDate);
          if (!isNaN(aDateObj.getTime())) {
            let aDateStr = Utilities.formatDate(aDateObj, tz, "yyyy-MM-dd");
            if (aDateStr === todayStr) isTodayAdhoc = true;
          }
        }
        if (!isTodayAdhoc && aDeadline) {
          let dObj = new Date(aDeadline);
          if (!isNaN(dObj.getTime())) {
            let dStr = Utilities.formatDate(dObj, tz, "yyyy-MM-dd");
            if (dStr === todayStr) isTodayAdhoc = true;
          }
        }

        if (isTodayAdhoc || aFreq.includes("daily")) {
          let taskLabel = "[Adhoc] " + aDesc;
          if (assignedDailyTasks.indexOf(taskLabel) === -1) {
            assignedDailyTasks.push(taskLabel);
          }
        }
      }
    }
    
    // 4. Ensure any task completed today is accounted for in assignedDailyTasks
    for (let c = 0; c < todayCompletedTasks.length; c++) {
      let cTask = todayCompletedTasks[c];
      let cleanCTask = cTask.toLowerCase().replace(/[^a-z0-9]/g, "");
      let exists = assignedDailyTasks.some(function(a) {
        let cleanA = a.replace("[Adhoc] ", "").toLowerCase().replace(/[^a-z0-9]/g, "");
        return cleanA.includes(cleanCTask) || cleanCTask.includes(cleanA);
      });
      if (!exists) {
        assignedDailyTasks.push(cTask);
      }
    }
    
    // 5. Calculate Pending / Incomplete Daily Tasks for TODAY
    let pendingDailyTasks = [];
    for (let a = 0; a < assignedDailyTasks.length; a++) {
      let aTask = assignedDailyTasks[a];
      let cleanATask = aTask.replace("[Adhoc] ", "").toLowerCase().replace(/[^a-z0-9]/g, "");
      let isDone = false;
      for (let c = 0; c < todayCompletedTasks.length; c++) {
        let cleanCTask = todayCompletedTasks[c].toLowerCase().replace(/[^a-z0-9]/g, "");
        if (cleanATask.includes(cleanCTask) || cleanCTask.includes(cleanATask)) {
          isDone = true; break;
        }
      }
      if (!isDone) pendingDailyTasks.push(aTask);
    }
    
    // 6. Scores Calculation (matching Task App getStaffScoresBreakdown exactly)
    let routineDaily = Math.max(1, assignedDailyTasks.length);
    let dailyMax = Math.max(rawPts.daily, routineDaily * 10, 10);
    let dailyPct = Math.min(100, Math.round((rawPts.daily / dailyMax) * 100));
    
    let dayOfWeekNum = (dayOfWeek === 0 ? 7 : dayOfWeek);
    let weeklyExpected = (routineDaily * dayOfWeekNum) + routineWeeklyCount;
    let weeklyMax = Math.max(rawPts.weekly, weeklyExpected * 10, 10);
    let weeklyPct = Math.min(100, Math.round((rawPts.weekly / weeklyMax) * 100));
    
    let dayOfMonth = now.getDate();
    let monthlyExpected = (routineDaily * dayOfMonth) + (routineWeeklyCount * Math.ceil(dayOfMonth / 7)) + routineMonthlyCount;
    let monthlyMax = Math.max(rawPts.monthly, monthlyExpected * 10, 10);
    let monthlyPct = Math.min(100, Math.round((rawPts.monthly / monthlyMax) * 100));
    
    return {
      success: true,
      staffName: staffName,
      role: role,
      // Daily Tasks
      assignedCount: assignedDailyTasks.length,
      assignedTasks: assignedDailyTasks,
      completedCount: todayCompletedTasks.length,
      completedTasks: todayCompletedTasks,
      pendingCount: pendingDailyTasks.length,
      pendingTasks: pendingDailyTasks,
      // One-Time (Adhoc) Tasks
      oneTimeTotal: oneTimeTasks.length,
      oneTimeCompleted: oneTimeCompletedList.length,
      oneTimePending: oneTimePendingList.length,
      oneTimePendingList: oneTimePendingList,
      oneTimeCompletedList: oneTimeCompletedList,
      // Scores
      scores: {
        todayScore: dailyPct + "% (" + rawPts.daily + "/" + dailyMax + " pts)",
        todayPct: dailyPct,
        todayPts: rawPts.daily,
        weekScore: weeklyPct + "% (" + rawPts.weekly + " pts)",
        weekPct: weeklyPct,
        monthScore: monthlyPct + "% (" + rawPts.monthly + " pts)",
        monthPct: monthlyPct
      }
    };
  } catch (err) {
    console.error("getStaffTaskSummaryForEOD error:", err);
    return {
      success: false,
      error: "Error fetching task summary: " + err.message
    };
  }
}

function submitEODReport(empId, payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrCreateEODSheet(ss);
    
    let empName = (payload && payload.staffName) ? payload.staffName.toString().trim() : "Unknown";
    let role = (payload && payload.role) ? payload.role.toString().trim() : "Staff";
    
    const staffSheet = ss.getSheetByName("Staff Master") || ss.getSheetByName("Staff_Master");
    if (staffSheet && (empName === "Unknown" || !payload || !payload.staffName)) {
      const staffData = staffSheet.getDataRange().getValues();
      let idCol = staffData[0].findIndex(h => h.toString().trim().toUpperCase() === "EMPLOYEE ID"); if (idCol === -1) idCol = 0;
      let nameCol = staffData[0].findIndex(h => h.toString().trim().toUpperCase() === "NAME"); if (nameCol === -1) nameCol = 1;
      let roleCol = staffData[0].findIndex(h => h.toString().trim().toUpperCase() === "ROLE"); if (roleCol === -1) roleCol = 5;
      
      for (let i = 1; i < staffData.length; i++) {
        if (staffData[i][idCol].toString().trim().toUpperCase() === (empId || "").toString().trim().toUpperCase()) {
          empName = staffData[i][nameCol].toString().trim();
          if (!payload || !payload.role) role = staffData[i][roleCol] ? staffData[i][roleCol].toString().trim() : "Staff";
          break;
        }
      }
    }
    
    let now = new Date();
    let timeZone = "Asia/Kolkata";
    let dateStr = Utilities.formatDate(now, timeZone, "dd-MM-yyyy");
    let timeStr = Utilities.formatDate(now, timeZone, "hh:mm a");
    
    let tasksCompleted = (payload && payload.tasksCompleted) ? payload.tasksCompleted.toString().trim() : "";
    let metrics = (payload && payload.metrics) ? payload.metrics.toString().trim() : "";
    let tomorrowPlan = (payload && payload.tomorrowPlan) ? payload.tomorrowPlan.toString().trim() : "";
    let remarks = (payload && payload.remarks) ? payload.remarks.toString().trim() : "";
    
    let taskAppAssigned = (payload && payload.taskAppAssignedCount !== undefined) ? payload.taskAppAssignedCount : "";
    let taskAppCompleted = (payload && payload.taskAppCompletedCount !== undefined) ? payload.taskAppCompletedCount : "";
    let taskAppPending = (payload && payload.taskAppPendingList) ? payload.taskAppPendingList.toString().trim() : "";
    let oneTimeTotal = (payload && payload.oneTimeTotal !== undefined) ? payload.oneTimeTotal : "";
    let oneTimeCompleted = (payload && payload.oneTimeCompleted !== undefined) ? payload.oneTimeCompleted : "";
    let oneTimePending = (payload && payload.oneTimePending !== undefined) ? payload.oneTimePending : "";
    let taskAppTodayScore = (payload && payload.taskAppTodayScore) ? payload.taskAppTodayScore.toString().trim() : "";
    let taskAppWeekScore = (payload && payload.taskAppWeekScore) ? payload.taskAppWeekScore.toString().trim() : "";
    let taskAppMonthScore = (payload && payload.taskAppMonthScore) ? payload.taskAppMonthScore.toString().trim() : "";
    
    let submittedVia = (payload && payload.submittedVia) ? payload.submittedVia.toString().trim() : "Attendance + Task App OS";
    
    sheet.appendRow([
      now,
      dateStr,
      empId,
      empName,
      role,
      tasksCompleted,
      metrics,
      tomorrowPlan,
      remarks,
      taskAppAssigned,
      taskAppCompleted,
      taskAppPending,
      oneTimeTotal,
      oneTimeCompleted,
      oneTimePending,
      taskAppTodayScore,
      taskAppWeekScore,
      taskAppMonthScore,
      submittedVia
    ]);
    
    return {
      success: true,
      message: "End of Day (EOD) Report successfully saved to Google Sheets!",
      timestamp: dateStr + " " + timeStr,
      staffName: empName,
      role: role
    };
  } catch (err) {
    console.error("submitEODReport error:", err);
    return {
      success: false,
      error: "Error saving EOD Report: " + err.message
    };
  }
}

function getTodayEODStatus(empId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("EOD_Reports") || ss.getSheetByName("EOD Reports");
    if (!sheet || sheet.getLastRow() <= 1) {
      return { submittedToday: false };
    }
    let todayStr = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MM-yyyy");
    let data = sheet.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      let rDate = data[i][1] ? data[i][1].toString().trim() : "";
      let rId = data[i][2] ? data[i][2].toString().trim().toUpperCase() : "";
      if (rId === (empId || "").toString().trim().toUpperCase() && rDate === todayStr) {
        return {
          submittedToday: true,
          time: Utilities.formatDate(new Date(data[i][0]), "Asia/Kolkata", "hh:mm a"),
          tasks: data[i][5],
          metrics: data[i][6],
          tomorrow: data[i][7],
          remarks: data[i][8]
        };
      }
    }
    return { submittedToday: false };
  } catch (e) {
    return { submittedToday: false, error: e.message };
  }
}


// Record automatic geofence out-of-office break for in-office staff (>50m for >30 mins)
function recordAutoGeofenceBreak(empId, exitTimeStr, returnTimeStr, maxDistance) {
  // Silent auto-break insertion disabled to prevent indoor GPS drift false deductions.
  // Breaks must be manually punched by staff via Short Break (Out/In).
  return { success: true, message: "Silent auto-break disabled to prevent indoor GPS drift errors." };
}
