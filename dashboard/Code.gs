// ============================================================
//  DASHBOARD PENJUALAN — Code.gs
//  Apps Script Backend — TERPISAH dari project Kalender/Advertiser/Hostlive.
//  Pasang script ini di project Apps Script yang terikat pada
//  SPREADSHEET BARU khusus data penjualan (hasil ekspor Accurate).
// ============================================================

const SHEET_SALES  = "Sales";
const SHEET_RETUR  = "Retur";
const SHEET_TARGET = "Target";

const COLS_SALES = [
  "id","tanggalFaktur","nomorFaktur","namaBarang",
  "kategoriPelanggan","kategoriBarang","kuantitas","penjualan","hpp"
];
const COLS_RETUR  = ["id","tanggalFaktur","namaBarang","kategoriPelanggan", "kuantitas","penjualan"];
const COLS_TARGET = ["month","value"];  // month format "yyyy-MM"

// ── Entry Point: GET ─────────────────────────────────────────
// Data tidak lagi bisa dibaca lewat GET. Semua permintaan lewat POST + password.
function doGet() {
  return ContentService.createTextOutput("Sales Dashboard API is running.");
}

// ── Entry Point: POST ────────────────────────────────────────
function doPost(e) {
  let result;
  try {
    const body    = JSON.parse(e.postData.contents);
    const action  = body.action;
    const payload = body.payload;

    // Password disimpan di Project Settings > Script Properties, bukan di kode
    const accessKey = PropertiesService.getScriptProperties().getProperty("ACCESS_KEY");
    if (!accessKey) return jsonResponse_({ success: false, error: "ACCESS_KEY belum diset di Script Properties" });
    if (body.key !== accessKey) return jsonResponse_({ success: false, error: "UNAUTHORIZED" });

    if (action === "getDashboardData") return textResponse_(getDashboardJson_());

    try {
      switch (action) {
        case "bulkAddSales":   result = bulkAddRows_(SHEET_SALES, COLS_SALES, payload); break;
        case "deleteSales":    result = deleteRow_(SHEET_SALES, payload); break;
        case "clearAllSales":  result = clearAllRows_(SHEET_SALES, COLS_SALES); break;

        case "bulkAddRetur":   result = bulkAddRows_(SHEET_RETUR, COLS_RETUR, payload); break;
        case "deleteRetur":    result = deleteRow_(SHEET_RETUR, payload); break;
        case "clearAllRetur":  result = clearAllRows_(SHEET_RETUR, COLS_RETUR); break;

        case "setTarget":      result = setTarget(payload); break;

        default:
          result = { success: false, error: "Unknown action: " + action };
      }
    } finally {
      SpreadsheetApp.flush();
      invalidateCache_();
    }
  } catch (err) {
    result = { success: false, error: err.message };
  }
  return jsonResponse_(result);
}

// ── Cache server (10 menit) ──────────────────────────────────
const CACHE_SECONDS = 600;
const CHUNK_SIZE    = 30000;  // batas CacheService 100KB per kunci

function invalidateCache_() {
  CacheService.getScriptCache().put("gen", Utilities.getUuid(), 21600);
}

// Jalan otomatis saat spreadsheet diedit manual, supaya cache tidak basi
function onEdit() {
  invalidateCache_();
}

function getDashboardJson_() {
  const cache = CacheService.getScriptCache();
  let gen = cache.get("gen");
  if (!gen) { gen = Utilities.getUuid(); cache.put("gen", gen, 21600); }

  const count = Number(cache.get(gen + ":n"));
  if (count) {
    const keys = [];
    for (let i = 0; i < count; i++) keys.push(gen + ":" + i);
    const parts = cache.getAll(keys);
    if (keys.every(k => parts[k] !== undefined)) return keys.map(k => parts[k]).join("");
  }

  const json = JSON.stringify({
    sales:   getRows_(SHEET_SALES, COLS_SALES),
    returs:  getRows_(SHEET_RETUR, COLS_RETUR),
    targets: getTargets()
  });

  try {
    const chunks = {};
    let n = 0;
    for (let i = 0; i < json.length; i += CHUNK_SIZE) chunks[gen + ":" + n++] = json.slice(i, i + CHUNK_SIZE);
    cache.putAll(chunks, CACHE_SECONDS);
    cache.put(gen + ":n", String(n), CACHE_SECONDS);
  } catch (err) {
    console.warn("Gagal menyimpan cache: " + err.message);  // data tetap dikirim
  }
  return json;
}

function jsonResponse_(obj) {
  return textResponse_(JSON.stringify(obj));
}

function textResponse_(json) {
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Sheet Helpers ────────────────────────────────────────────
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
    if (obj.tanggalFaktur !== undefined) obj.tanggalFaktur = normDate_(obj.tanggalFaktur);
    return obj;
  });
}

// Zona waktu dan hasil format disimpan, supaya tidak memanggil layanan Google di tiap baris
let tz_ = null;
const dateMemo_ = {};

function formatDate_(val, pattern) {
  const memoKey = pattern + val.getTime();
  if (!dateMemo_[memoKey]) {
    // Penting: pakai timezone SPREADSHEET (bukan Session.getScriptTimeZone()),
    // karena itu yang dipakai Google Sheets saat otomatis mengubah teks tanggal
    // jadi tipe Date. Kalau timezone project Apps Script beda dengan timezone
    // spreadsheet, tanggal bisa bergeser mundur/maju 1 hari saat diformat ulang.
    if (!tz_) tz_ = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    dateMemo_[memoKey] = Utilities.formatDate(val, tz_, pattern);
  }
  return dateMemo_[memoKey];
}

function normDate_(val) {
  if (val instanceof Date) return formatDate_(val, "yyyy-MM-dd");
  return val || "";
}

// ── Bulk Import (efficient single-batch write) ──────────────
function bulkAddRows_(sheetName, columns, rows) {
  const sheet = getOrCreateSheet_(sheetName, columns);
  if (!rows || !rows.length) return { success: true, count: 0 };

  const lastRow = sheet.getLastRow();
  const values = rows.map(function(item) {
    const id = Utilities.getUuid();
    return columns.map(function(c) {
      if (c === "id") return id;
      return item[c] !== undefined ? item[c] : "";
    });
  });
  sheet.getRange(lastRow + 1, 1, values.length, columns.length).setValues(values);
  return { success: true, count: values.length };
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

function clearAllRows_(sheetName, columns) {
  const sheet   = getOrCreateSheet_(sheetName, columns);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, columns.length).clearContent();
  }
  return { success: true };
}

// ── Target Penjualan Bulanan (key = "yyyy-MM") ──────────────
function getTargets() {
  const sheet = getOrCreateSheet_(SHEET_TARGET, COLS_TARGET);
  const data  = sheet.getDataRange().getValues();
  const targets = {};
  data.slice(1).forEach(row => { targets[normMonth_(row[0])] = row[1]; });
  return targets;
}

// Sheets bisa mengubah teks "yyyy-MM" menjadi tanggal
function normMonth_(val) {
  return val instanceof Date ? formatDate_(val, "yyyy-MM") : val;
}

function setTarget(payload) {
  const sheet = getOrCreateSheet_(SHEET_TARGET, COLS_TARGET);
  const data  = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (normMonth_(data[r][0]) === payload.month) {
      sheet.getRange(r + 1, 2).setValue(payload.value);
      return { success: true };
    }
  }
  sheet.appendRow([payload.month, payload.value]);
  return { success: true };
}