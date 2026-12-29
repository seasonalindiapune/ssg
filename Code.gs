// Shree Siddhivinayak Group — Full 2-Way Google Drive & Sheets Backend (Code.gs)
const SPREADSHEET_ID = "1-lVE751unv9RE5Httm58vencLOGj-AKmtTizuC9JNi4";
const DRIVE_FOLDER_ID = "10kdc1ibgnka7Lrofkjv5d2WlT40MEUhF";

function getDb() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getPhotosDateFolder() {
  const rootFolder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const todayStr = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
  const existing = rootFolder.getFoldersByName(todayStr);
  return existing.hasNext() ? existing.next() : rootFolder.createFolder(todayStr);
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheetToObjects(sheet) {
  if (!sheet) return [];
  const data = sheet.getDataRange().getDisplayValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h).trim());
  return data.slice(1).filter(r => r.some(c => String(c).trim() !== "")).map(r => {
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = r[idx]; });
    return obj;
  });
}

function doGet(e) {
  const ss = getDb();
  const action = (e && e.parameter && e.parameter.action) || "getAll";
  if (action === "getAll") {
    return jsonOut({
      ok: true,
      spreadsheetId: SPREADSHEET_ID,
      photosFolderId: DRIVE_FOLDER_ID,
      employees: sheetToObjects(ss.getSheetByName("Employees")),
      admins: sheetToObjects(ss.getSheetByName("Admins")),
      attendance: sheetToObjects(ss.getSheetByName("Attendance")),
      timeRequests: sheetToObjects(ss.getSheetByName("TimeRequests")),
      evidence: sheetToObjects(ss.getSheetByName("Evidence"))
    });
  }
  return jsonOut({ ok: true });
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const ss = getDb();

  if (data.action === "login") {
    const tab = data.role === "admin" ? "Admins" : "Employees";
    const rows = sheetToObjects(ss.getSheetByName(tab));
    const match = rows.find(r => String(r.mobile).trim() === String(data.mobile).trim());
    return jsonOut(match ? { ok: true, user: match } : { ok: false, error: "Mobile not found" });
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
    ss.getSheetByName("Attendance").appendRow([data.createdAt || new Date().toLocaleString("en-IN"), data.staffId, data.staffName, data.shift, data.type, data.timestamp]);
    return jsonOut({ ok: true });
  }

  if (data.action === "submitTimeRequest") {
    ss.getSheetByName("TimeRequests").appendRow([data.id, data.staffId, data.staffName, data.type, data.requestedTime, data.reason, "PENDING", "", data.createdAt || new Date().toLocaleString("en-IN")]);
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
    const dateFolder = getPhotosDateFolder();
    const bytes = Utilities.base64Decode(data.photoBase64.split(",")[1]);
    const fileName = String(data.area || "Area").replace(/[^a-zA-Z0-9_-]/g, "_") + "_" + Date.now() + ".jpg";
    const blob = Utilities.newBlob(bytes, "image/jpeg", fileName);
    const file = dateFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const imgUrl = "https://drive.google.com/uc?export=view&id=" + file.getId();
    ss.getSheetByName("Evidence").appendRow([data.id, data.staffName, data.area, data.notes, imgUrl, "PENDING", "", data.timestamp || new Date().toLocaleString("en-IN")]);
    return jsonOut({ ok: true, photoUrl: imgUrl, folderName: dateFolder.getName() });
  }

  if (data.action === "resubmitEvidence") {
    const dateFolder = getPhotosDateFolder();
    const bytes = Utilities.base64Decode(data.photoBase64.split(",")[1]);
    const fileName = "REDO_" + String(data.id || "SUB") + "_" + Date.now() + ".jpg";
    const blob = Utilities.newBlob(bytes, "image/jpeg", fileName);
    const file = dateFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const imgUrl = "https://drive.google.com/uc?export=view&id=" + file.getId();
    const sh = ss.getSheetByName("Evidence");
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(data.id)) {
        sh.getRange(i + 1, 4, 1, 5).setValues([[data.notes || rows[i][3], imgUrl, "PENDING", "", data.timestamp || new Date().toLocaleString("en-IN")]]);
        return jsonOut({ ok: true, photoUrl: imgUrl });
      }
    }
    return jsonOut({ ok: false, error: "Evidence ID not found" });
  }

  if (data.action === "reviewEvidence") {
    const sh = ss.getSheetByName("Evidence");
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(data.id)) {
        sh.getRange(i + 1, 6, 1, 2).setValues([[data.status, data.adminRemark || ""]]);
        return jsonOut({ ok: true });
      }
    }
    return jsonOut({ ok: false });
  }

  return jsonOut({ ok: false, error: "Unknown action" });
}
