// ============================================================
//  HOSTLIVE & CONTENT COMMERCE — Code.gs
//  Apps Script Backend — TERPISAH dari project Kalender & Advertiser.
//  Pasang script ini di project Apps Script yang terikat pada
//  SPREADSHEET BARU khusus aktivitas hostlive & konten.
// ============================================================

const SHEET_AKTIVITAS = "Aktivitas";
const COLS_AKTIVITAS = [
  "id","tanggal","pic","marketplace","akun","sosialMedia","akunSosmed","aktifitas",
  "fokusProduk","durasi","viewReach","klikKeranjang","penjualanKomisi",
  "jenisFile","jumlahFile","jenisKonten","etalaseFoto","etalaseVideo","insightCatatan"
];

// ── Entry Point: GET ─────────────────────────────────────────
// Data tidak bisa dibaca lewat GET. Semua permintaan lewat POST + password.
function doGet() {
  return ContentService.createTextOutput("Hostlive & Content Commerce API is running.");
}

// ── Entry Point: POST ────────────────────────────────────────
function doPost(e) {
  let result;
  try {
    const body    = JSON.parse(e.postData.contents);
    const action  = body.action;
    const payload = body.payload;

    const denied = checkAccess_(body.key);
    if (denied) return jsonResponse_({ success: false, error: denied });

    switch (action) {
      case "getActivities":  result = getRows_(SHEET_AKTIVITAS, COLS_AKTIVITAS); break;
      case "addActivity":    result = addRow_(SHEET_AKTIVITAS, COLS_AKTIVITAS, payload); break;
      case "updateActivity": result = updateRow_(SHEET_AKTIVITAS, COLS_AKTIVITAS, payload); break;
      case "deleteActivity": result = deleteRow_(SHEET_AKTIVITAS, payload); break;
      default:
        result = { success: false, error: "Unknown action: " + action };
    }
  } catch (err) {
    result = { success: false, error: err.message };
  }
  return jsonResponse_(result);
}

// Password disimpan di Project Settings > Script Properties (key ACCESS_KEY), bukan di kode
function checkAccess_(key) {
  const accessKey = PropertiesService.getScriptProperties().getProperty("ACCESS_KEY");
  if (!accessKey) return "ACCESS_KEY belum diset di Script Properties";
  return key === accessKey ? "" : "UNAUTHORIZED";
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Generic Sheet Helpers ────────────────────────────────────
function getOrCreateSheet_(name, columns) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(columns);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, columns.length)
         .setBackground("#1A1D2E")
         .setFontColor("#FFFFFF")
         .setFontWeight("bold");
  }
  return sheet;
}

function getRows_(sheetName, columns) {
  const sheet = getOrCreateSheet_(sheetName, columns);
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    // Google Sheets kadang otomatis mengubah teks tanggal jadi tipe Date asli.
    // Normalisasi supaya frontend selalu menerima string polos "yyyy-MM-dd".
    if (obj.tanggal !== undefined) obj.tanggal = normDate_(obj.tanggal);
    return obj;
  });
}

function normDate_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return val || "";
}

function addRow_(sheetName, columns, item) {
  const sheet = getOrCreateSheet_(sheetName, columns);
  const id    = Utilities.getUuid();
  const row   = columns.map(c => c === "id" ? id : (item[c] !== undefined ? item[c] : ""));
  sheet.appendRow(row);
  return { success: true, id };
}

function updateRow_(sheetName, columns, item) {
  const sheet  = getOrCreateSheet_(sheetName, columns);
  const data   = sheet.getDataRange().getValues();
  const idCol  = columns.indexOf("id");

  for (let r = 1; r < data.length; r++) {
    if (data[r][idCol] === item.id) {
      const rowNum = r + 1;
      columns.forEach((c, i) => {
        if (c === "id") return;
        sheet.getRange(rowNum, i + 1).setValue(item[c] !== undefined ? item[c] : "");
      });
      return { success: true };
    }
  }
  return { success: false, error: "Data tidak ditemukan" };
}

function deleteRow_(sheetName, id) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return { success: false, error: "Sheet tidak ditemukan" };
  const data  = sheet.getDataRange().getValues();
  const idCol = data[0].indexOf("id");

  for (let r = 1; r < data.length; r++) {
    if (data[r][idCol] === id) {
      sheet.deleteRow(r + 1);
      return { success: true };
    }
  }
  return { success: false, error: "Data tidak ditemukan" };
}