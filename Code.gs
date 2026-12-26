// Shree Siddhivinayak Group — Server Database Backend (Code.gs)
const DRIVE_FOLDER_ID = "1jtp5zMSiR3vSq8X3c_F08X9dLjUFtvxa";

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const action = (e.parameter && e.parameter.action) || "getAll";
  if (action === "getAll") {
    return jsonOut({
      employees: ss.getSheetByName("Employees").getDataRange().getValues(),
      attendance: ss.getSheetByName("Attendance").getDataRange().getValues(),
      timeRequests: ss.getSheetByName("TimeRequests").getDataRange().getValues(),
      evidence: ss.getSheetByName("Evidence").getDataRange().getValues()
    });
  }
  return jsonOut({ ok: true });
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (data.action === "login") {
    const tab = data.role === "admin" ? "Admins" : "Employees";
    const rows = ss.getSheetByName(tab).getDataRange().getValues();
    const match = rows.slice(1).find(r => String(r[2]).trim() === String(data.mobile).trim());
    return jsonOut(match ? { ok: true, user: { id: match[0], name: match[1], mobile: match[2], role: match[3] } } : { ok: false, error: "Mobile not found" });
  }

  if (data.action === "addEmployee") {
    ss.getSheetByName("Employees").appendRow([data.id, data.name, data.mobile, data.role, data.defaultShift, "ACTIVE"]);
    return jsonOut({ ok: true });
  }

  if (data.action === "updateEmployee") {
    const sh = ss.getSheetByName("Employees");
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(data.id)) {
        sh.getRange(i + 1, 2, 1, 4).setValues([[data.name, data.mobile, data.role, data.defaultShift]]);
        return jsonOut({ ok: true });
      }
    }
    return jsonOut({ ok: false });
  }

  if (data.action === "deleteEmployee") {
    const sh = ss.getSheetByName("Employees");
    const rows = sh.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]) === String(data.id)) {
        sh.deleteRow(i + 1);
        return jsonOut({ ok: true });
      }
    }
    return jsonOut({ ok: false });
  }

  if (data.action === "attendance") {
    ss.getSheetByName("Attendance").appendRow([new Date(), data.staffId, data.staffName, data.shift, data.type, data.timestamp]);
    return jsonOut({ ok: true });
  }

  if (data.action === "submitTimeRequest") {
    ss.getSheetByName("TimeRequests").appendRow([data.id, data.staffId, data.staffName, data.type, data.requestedTime, data.reason, "PENDING", "", new Date()]);
    return jsonOut({ ok: true });
  }

  if (data.action === "reviewTimeRequest") {
    const sh = ss.getSheetByName("TimeRequests");
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(data.id)) {
        sh.getRange(i + 1, 7, 1, 2).setValues([[data.status, data.adminRemark || ""]]);
        return jsonOut({ ok: true });
      }
    }
    return jsonOut({ ok: false });
  }

  if (data.action === "submitEvidence") {
    const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
    const bytes = Utilities.base64Decode(data.photoBase64.split(",")[1]);
    const blob = Utilities.newBlob(bytes, "image/jpeg", data.area + "_" + Date.now() + ".jpg");
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    ss.getSheetByName("Evidence").appendRow([data.id, data.staffName, data.area, data.notes, file.getUrl(), "PENDING", "", new Date()]);
    return jsonOut({ ok: true, photoUrl: file.getUrl() });
  }

  return jsonOut({ ok: false, error: "Unknown action" });
}
