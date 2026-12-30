/**
 * ============================================================
 *  OPERASIONAL HARIAN — Backend Google Apps Script
 *  Project & spreadsheet TERPISAH dari Kalender (index.html).
 * ============================================================
 *
 * CARA PASANG:
 * 1. Buat Google Spreadsheet BARU (kosong) — misalnya beri nama "DB Operasional".
 * 2. Di spreadsheet itu, buka menu  Ekstensi (Extensions) > Apps Script.
 * 3. Hapus semua isi default Code.gs, lalu tempel SELURUH kode di file ini.
 * 4. Klik  Deploy > New deployment.
 *      - Select type: Web app
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 5. Klik Deploy, lalu salin URL yang berakhiran  /exec
 * 6. Tempel URL tersebut ke variabel GAS_URL di operasional.html
 *    (ganti teks "PASTE_URL_WEB_APP_OPERASIONAL_DI_SINI").
 *
 * Sheet bernama "Operasional" akan otomatis dibuat (beserta header)
 * saat pertama kali ada data yang disimpan / dibaca.
 */

var SHEET_NAME = "Operasional";
var HEADERS = [
  "id", "date", "pendingYesterday", "pendingYesterdayNote", "newOrders",
  "totalLoad", "pickedUp", "pendingToday",
  "returnsJSON", "returnsTotal", "shippingErrorsJSON", "shippingErrorsTotal"
];

// ── ROUTER ──

// Data tidak bisa dibaca lewat GET. Semua permintaan lewat POST + password.
function doGet() {
  return ContentService.createTextOutput("Operasional API is running.");
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var action = body.action;
    var payload = body.payload;
    var result;

    var denied = checkAccess_(body.key);
    if (denied) return jsonOutput_({ success: false, error: denied });

    if (action === "getDailyReports") {
      result = getDailyReports();
    } else if (action === "addDailyReport") {
      result = addDailyReport(payload);
    } else if (action === "updateDailyReport") {
      result = updateDailyReport(payload);
    } else if (action === "deleteDailyReport") {
      result = deleteDailyReport(payload);
    } else {
      result = { success: false, error: "Unknown action: " + action };
    }
    return jsonOutput_(result);
  } catch (err) {
    return jsonOutput_({ success: false, error: String(err) });
  }
}

// Password disimpan di Project Settings > Script Properties (key ACCESS_KEY), bukan di kode
function checkAccess_(key) {
  var accessKey = PropertiesService.getScriptProperties().getProperty("ACCESS_KEY");
  if (!accessKey) return "ACCESS_KEY belum diset di Script Properties";
  return key === accessKey ? "" : "UNAUTHORIZED";
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── SHEET HELPERS ──

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
  }
  return sheet;
}

function safeParseJSON_(str) {
  try { return str ? JSON.parse(str) : []; } catch (e) { return []; }
}

function formatDate_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return val;
}

// ── CRUD: LAPORAN HARIAN OPERASIONAL ──

function getDailyReports() {
  var sheet = getSheet_();
  var data = sheet.getDataRange().getValues();
  data.shift(); // buang baris header

  return data
    .filter(function (row) { return row[0]; })
    .map(function (row) {
      return {
        id: row[0],
        date: formatDate_(row[1]),
        pendingYesterday: Number(row[2]) || 0,
        pendingYesterdayNote: row[3] || "",
        newOrders: Number(row[4]) || 0,
        totalLoad: Number(row[5]) || 0,
        pickedUp: Number(row[6]) || 0,
        pendingToday: Number(row[7]) || 0,
        returns: safeParseJSON_(row[8]),
        returnsTotal: Number(row[9]) || 0,
        shippingErrors: safeParseJSON_(row[10]),
        shippingErrorsTotal: Number(row[11]) || 0
      };
    });
}

function addDailyReport(payload) {
  var sheet = getSheet_();
  var id = Utilities.getUuid();
  sheet.appendRow([
    id,
    payload.date,
    payload.pendingYesterday || 0,
    payload.pendingYesterdayNote || "",
    payload.newOrders || 0,
    payload.totalLoad || 0,
    payload.pickedUp || 0,
    payload.pendingToday || 0,
    JSON.stringify(payload.returns || []),
    payload.returnsTotal || 0,
    JSON.stringify(payload.shippingErrors || []),
    payload.shippingErrorsTotal || 0
  ]);
  return { id: id };
}

function updateDailyReport(payload) {
  var sheet = getSheet_();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(payload.id)) {
      sheet.getRange(i + 1, 1, 1, HEADERS.length).setValues([[
        payload.id,
        payload.date,
        payload.pendingYesterday || 0,
        payload.pendingYesterdayNote || "",
        payload.newOrders || 0,
        payload.totalLoad || 0,
        payload.pickedUp || 0,
        payload.pendingToday || 0,
        JSON.stringify(payload.returns || []),
        payload.returnsTotal || 0,
        JSON.stringify(payload.shippingErrors || []),
        payload.shippingErrorsTotal || 0
      ]]);
      return { success: true };
    }
  }
  return { success: false, error: "Laporan tidak ditemukan" };
}

function deleteDailyReport(id) {
  var sheet = getSheet_();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: "Laporan tidak ditemukan" };
}