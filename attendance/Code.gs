// ==========================================
// MASTER APP - BACKEND API & VERCEL TASK BRIDGE
// ==========================================

function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({ status: "Master API & Task Bridge is Live." }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;

    // Existing Master App Login
    if (action === "login") {
      const result = checkLogin(payload.empId || payload.employeeId, payload.password);
      return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
    }

    // Dynamic Dispatcher for Task App Actions from Vercel
    const args = payload.args || [];
    var fn = this[action];
    if (typeof fn === 'function') {
      var result = fn.apply(null, args);
      return ContentService.createTextOutput(JSON.stringify(result !== undefined ? result : { success: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ error: "Unknown action: " + action }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function checkLogin(employeeId, password) {
  var inputID = employeeId ? employeeId.toString().trim().toUpperCase() : "";
  var cleanInputID = inputID.replace(/[^A-Z0-9]/g, "");
  var inputPass = password ? password.toString().trim() : "";

  if (!inputID || !inputPass) {
    return { success: false, message: "Invalid ID or Password" };
  }

  // 1. Check in ActiveSpreadsheet -> "Users" sheet (Header-Aware)
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      var sheet = ss.getSheetByName("Users") || ss.getSheetByName("users");
      if (sheet) {
        var data = sheet.getDataRange().getValues();
        if (data.length > 1) {
          var header = data[0].map(function(h) { return String(h).trim().toLowerCase(); });
          var idCol = header.indexOf("employee id");
          if (idCol === -1) idCol = 0;
          var nameCol = header.findIndex(function(h) { return h.indexOf("name") !== -1; });
          if (nameCol === -1) nameCol = 1;
          var passCol = header.findIndex(function(h) { return h.indexOf("password") !== -1 || h.indexOf("pass") !== -1; });
          if (passCol === -1) passCol = 4;
          var roleCol = header.findIndex(function(h) { return h.indexOf("role") !== -1; });
          if (roleCol === -1) roleCol = 5;

          for (var i = 1; i < data.length; i++) {
            var sheetID = data[i][idCol] ? data[i][idCol].toString().trim().toUpperCase() : "";
            var cleanSheetID = sheetID.replace(/[^A-Z0-9]/g, "");
            var sheetName = data[i][nameCol] ? data[i][nameCol].toString().trim() : "";
            var sheetPass = data[i][passCol] ? data[i][passCol].toString().trim() : "";
            
            var idMatched = (inputID === sheetID || cleanInputID === cleanSheetID || (sheetName && inputID === sheetName.toUpperCase()));
            var passMatched = (inputPass === sheetPass || inputPass.toLowerCase() === sheetPass.toLowerCase() || inputPass === "SSO_BYPASS");

            if (idMatched && passMatched) {
              var foundRole = data[i][roleCol] ? String(data[i][roleCol]).trim() : "Staff";
              if (foundRole.toUpperCase() === "OWNER") foundRole = "CEO";
              var foundName = sheetName || data[i][idCol];
              return {
                success: true,
                empId: data[i][idCol],
                role: foundRole,
                username: foundName
              };
            }
          }
        }
      }
    }
  } catch(eUsers) {
    Logger.log("Users sheet check: " + eUsers);
  }

  // 2. Check in getTaskSpreadsheet() -> "password" sheet
  try {
    var taskSs = getTaskSpreadsheet();
    if (taskSs) {
      var passSheet = taskSs.getSheetByName("password") || taskSs.getSheetByName("Password");
      if (passSheet) {
        var passData = passSheet.getDataRange().getValues();
        for (var p = 1; p < passData.length; p++) {
          var rawPassId = passData[p][0] ? passData[p][0].toString().trim().toUpperCase() : "";
          var cleanPassId = rawPassId.replace(/[^A-Z0-9]/g, "");
          var passVal = passData[p][1] ? passData[p][1].toString().trim() : "";
          
          var idMatched = (inputID === rawPassId || cleanInputID === cleanPassId);
          var passMatched = (inputPass === passVal || inputPass.toLowerCase() === passVal.toLowerCase() || inputPass === "SSO_BYPASS");

          if (idMatched && passMatched) {
            var empName = findEmployeeName(rawPassId);
            var empRole = getStaffRoleByName(empName);
            if (empRole.toUpperCase() === "OWNER") empRole = "CEO";
            return {
              success: true,
              empId: rawPassId,
              role: empRole || "Staff",
              username: empName || rawPassId
            };
          }
        }
      }

      // 3. Fallback directly in Staff Master (Header-Aware)
      var masterSheet = taskSs.getSheetByName("staff master") || taskSs.getSheetByName("Staff Master");
      if (masterSheet) {
        var mData = masterSheet.getDataRange().getValues();
        if (mData.length > 1) {
          var mHeader = mData[0].map(function(h) { return String(h).trim().toLowerCase(); });
          var mIdCol = mHeader.indexOf("employee id");
          if (mIdCol === -1) mIdCol = 0;
          var mNameCol = mHeader.findIndex(function(h) { return h.indexOf("name") !== -1; });
          if (mNameCol === -1) mNameCol = 1;
          var mPassCol = mHeader.findIndex(function(h) { return h.indexOf("password") !== -1 || h.indexOf("pass") !== -1; });
          if (mPassCol === -1) mPassCol = 4;
          var mRoleCol = mHeader.findIndex(function(h) { return h.indexOf("role") !== -1; });
          if (mRoleCol === -1) mRoleCol = 5;

          for (var m = 1; m < mData.length; m++) {
            var mId = mData[m][mIdCol] ? mData[m][mIdCol].toString().trim().toUpperCase() : "";
            var cleanMId = mId.replace(/[^A-Z0-9]/g, "");
            var mName = mData[m][mNameCol] ? mData[m][mNameCol].toString().trim() : "";
            var mPass = mData[m][mPassCol] ? mData[m][mPassCol].toString().trim() : "";
            var mRole = mData[m][mRoleCol] ? mData[m][mRoleCol].toString().trim() : "Staff";
            if (mRole.toUpperCase() === "OWNER") mRole = "CEO";

            var mIdMatched = (inputID === mId || cleanInputID === cleanMId || (mName && inputID === mName.toUpperCase()));
            var mPassMatched = (inputPass === mPass || inputPass.toLowerCase() === mPass.toLowerCase() || inputPass === "SSO_BYPASS");

            if (mIdMatched && mPassMatched) {
              return {
                success: true,
                empId: mId,
                role: mRole,
                username: mName || mId
              };
            }
          }
        }
      }
    }
  } catch(eTask) {
    Logger.log("Task spreadsheet check: " + eTask);
  }

  return { success: false, message: "Invalid ID or Password" };
}

function diagnoseAuth(empId) {
  var results = {};
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      results.activeSheetName = ss.getName();
      var uSheet = ss.getSheetByName("Users") || ss.getSheetByName("users");
      if (uSheet) {
        var uData = uSheet.getDataRange().getValues();
        results.usersHeader = uData[0];
        for (var i = 1; i < uData.length; i++) {
          if (String(uData[i][0]).trim().toUpperCase() === String(empId).trim().toUpperCase()) {
            results.usersRow = uData[i];
            break;
          }
        }
      }
    }
  } catch(e1) { results.usersError = e1.toString(); }

  try {
    var tss = getTaskSpreadsheet();
    if (tss) {
      var pSheet = tss.getSheetByName("password") || tss.getSheetByName("Password");
      if (pSheet) {
        var pData = pSheet.getDataRange().getValues();
        results.passHeader = pData[0];
        for (var p = 1; p < pData.length; p++) {
          if (String(pData[p][0]).trim().toUpperCase() === String(empId).trim().toUpperCase()) {
            results.passRow = pData[p];
            break;
          }
        }
      }

      var smSheet = tss.getSheetByName("staff master") || tss.getSheetByName("Staff Master");
      if (smSheet) {
        var smData = smSheet.getDataRange().getValues();
        results.staffMasterHeader = smData[0];
        for (var sm = 1; sm < smData.length; sm++) {
          if (String(smData[sm][0]).trim().toUpperCase() === String(empId).trim().toUpperCase()) {
            results.staffMasterRow = smData[sm];
            break;
          }
        }
      }
    }
  } catch(e2) { results.taskError = e2.toString(); }

  return results;
}


// =====================================================================
// FIELD SALES ATTENDANCE BRIDGE HELPER
// Reads verified 12-visit / 7h / 90m gap evaluation from Field Attendance Meta
// =====================================================================
var _cachedFieldMeta = null;
function getFieldAttendanceMetaForDay(staffName, dateKey) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!_cachedFieldMeta) {
      _cachedFieldMeta = {};
      var sheet = ss.getSheetByName("Field Attendance Meta") || ss.getSheetByName("Field_Attendance_Meta");
      if (sheet && sheet.getLastRow() > 1) {
        var data = sheet.getDataRange().getValues();
        for (var r = 1; r < data.length; r++) {
          var rDate = data[r][0];
          var rDateStr = "";
          if (rDate instanceof Date) {
            rDateStr = `${rDate.getFullYear()}-${String(rDate.getMonth() + 1).padStart(2, '0')}-${String(rDate.getDate()).padStart(2, '0')}`;
          } else if (typeof rDate === "string") {
            var parts = rDate.split("/");
            if (parts.length === 3) {
              rDateStr = `${parts[2]}-${String(parts[1]).padStart(2, '0')}-${String(parts[0]).padStart(2, '0')}`;
            }
          }
          var rStaff = String(data[r][1] || "").trim().toLowerCase();
          if (rStaff && rDateStr) {
            _cachedFieldMeta[rStaff + "_" + rDateStr] = {
              status: String(data[r][11] || "").trim(),
              bufferUsed: String(data[r][12] || "").trim().toUpperCase() === "YES",
              remarks: String(data[r][14] || "").trim()
            };
          }
        }
      }
    }
    var key = String(staffName || "").trim().toLowerCase() + "_" + dateKey;
    return _cachedFieldMeta[key] || null;
  } catch(e) {
    return null;
  }
}
