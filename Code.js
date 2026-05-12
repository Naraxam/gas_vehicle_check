// ============================================================
//  FLEET CHECK SYSTEM — Code.gs
//  Server-side logic for vehicle check-in/out logging
// ============================================================

var DRIVE_FOLDER_NAME = 'FleetCheckPhotos';

// ── Entry Point ───────────────────────────────────────────────
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Fleet Check')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ── Spreadsheet Setup ─────────────────────────────────────────
function getOrCreateSpreadsheet() {
  var props = PropertiesService.getScriptProperties();
  var ssId  = props.getProperty('SPREADSHEET_ID');

  if (ssId) {
    try { return SpreadsheetApp.openById(ssId); } catch (e) {}
  }

  var ss = SpreadsheetApp.create('Fleet Check Logs');
  props.setProperty('SPREADSHEET_ID', ss.getId());

  var vSheet = ss.getActiveSheet();
  vSheet.setName('Vehicles');
  vSheet.appendRow(['ID', 'License Plate', 'Color', 'Added Date']);
  vSheet.setFrozenRows(1);

  var lSheet = ss.insertSheet('Logs');
  lSheet.appendRow([
    'Timestamp','Email','Vehicle ID','License Plate','Color','Action',
    'Front Driver','Rear Driver','Front Passenger','Rear Passenger',
    'Additional 1','Additional 2','Additional 3','Additional 4'
  ]);
  lSheet.setFrozenRows(1);

  return ss;
}

// ── Drive Folder ──────────────────────────────────────────────
function getDriveFolder() {
  var props    = PropertiesService.getScriptProperties();
  var folderId = props.getProperty('DRIVE_FOLDER_ID');

  if (folderId) {
    try { return DriveApp.getFolderById(folderId); } catch (e) {}
  }

  var folder = DriveApp.createFolder(DRIVE_FOLDER_NAME);
  props.setProperty('DRIVE_FOLDER_ID', folder.getId());
  return folder;
}

// ── Admin PIN ─────────────────────────────────────────────────
function setAdminPin(pin) {
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', pin);
  return { success: true };
}

function verifyAdminPin(pin) {
  var stored = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!stored) {
    // First-time: set pin and grant access
    PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', pin);
    return { success: true, firstTime: true };
  }
  return { success: stored === pin };
}

// ── Vehicles ──────────────────────────────────────────────────
function addVehicle(plate, color) {
  try {
    var ss    = getOrCreateSpreadsheet();
    var sheet = ss.getSheetByName('Vehicles');
    var id    = Utilities.getUuid();
    sheet.appendRow([id, plate.toUpperCase().trim(), color.trim(), new Date()]);
    return { success: true, id: id };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function getVehicles() {
  try {
    var ss    = getOrCreateSpreadsheet();
    var sheet = ss.getSheetByName('Vehicles');
    var data  = sheet.getDataRange().getValues();
    var out   = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]) {
        out.push({
          id    : data[i][0],
          plate : data[i][1],
          color : data[i][2],
          added : data[i][3] ? Utilities.formatDate(new Date(data[i][3]), Session.getScriptTimeZone(), 'MM/dd/yyyy') : ''
        });
      }
    }
    return { success: true, vehicles: out };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function deleteVehicle(vehicleId) {
  try {
    var ss    = getOrCreateSpreadsheet();
    var sheet = ss.getSheetByName('Vehicles');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === vehicleId) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, error: 'Vehicle not found' };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ── Image Upload ──────────────────────────────────────────────
function saveImage(base64Data, filename) {
  try {
    var folder = getDriveFolder();
    var bytes  = Utilities.base64Decode(base64Data);
    var blob   = Utilities.newBlob(bytes, 'image/jpeg', filename);
    var file   = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return {
      success : true,
      url     : 'https://drive.google.com/uc?export=view&id=' + file.getId(),
      thumb   : 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w400'
    };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ── Log Submission ────────────────────────────────────────────
function submitLog(data) {
  try {
    var ss    = getOrCreateSpreadsheet();
    var sheet = ss.getSheetByName('Logs');
    sheet.appendRow([
      new Date(),
      data.email,
      data.vehicleId,
      data.plate,
      data.color,
      data.action,
      data.frontDriver      || '',
      data.rearDriver       || '',
      data.frontPassenger   || '',
      data.rearPassenger    || '',
      data.additional1      || '',
      data.additional2      || '',
      data.additional3      || '',
      data.additional4      || ''
    ]);
    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ── History Retrieval ─────────────────────────────────────────
function getVehicleLogs(vehicleId) {
  try {
    var ss    = getOrCreateSpreadsheet();
    var sheet = ss.getSheetByName('Logs');
    var data  = sheet.getDataRange().getValues();
    var tz    = Session.getScriptTimeZone();
    var logs  = [];

    for (var i = 1; i < data.length; i++) {
      if (data[i][2] !== vehicleId) continue;
      var photos = [];
      var labels = ['Front Driver','Rear Driver','Front Passenger','Rear Passenger',
                    'Additional 1','Additional 2','Additional 3','Additional 4'];
      for (var j = 6; j <= 13; j++) {
        if (data[i][j]) photos.push({ label: labels[j - 6], url: data[i][j] });
      }
      logs.push({
        timestamp : Utilities.formatDate(new Date(data[i][0]), tz, 'MM/dd/yyyy HH:mm'),
        email     : data[i][1],
        plate     : data[i][3],
        color     : data[i][4],
        action    : data[i][5],
        photos    : photos
      });
    }

    logs.sort(function (a, b) { return b.timestamp.localeCompare(a.timestamp); });
    return { success: true, logs: logs };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ── Spreadsheet URL helper (for admin) ───────────────────────
function getSpreadsheetUrl() {
  try {
    var ss = getOrCreateSpreadsheet();
    return { success: true, url: ss.getUrl() };
  } catch (e) {
    return { success: false, error: e.message };
  }
}
