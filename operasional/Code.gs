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
 * Sheet bernama "Operasional" (laporan harian) dan "ReturTracking" (pelacakan
 * retur) akan otomatis dibuat beserta header saat pertama kali dipakai.
 *
 * Setelah mengubah kode ini: Deploy > Manage deployments > Edit > New version.
 */

var SHEET_NAME = "Operasional";
var HEADERS = [
  "id", "date", "pendingYesterday", "pendingYesterdayNote", "newOrders",
  "totalLoad", "pickedUp", "pendingToday",
  "returnsJSON", "returnsTotal", "shippingErrorsJSON", "shippingErrorsTotal"
];

// ── ROUTER ──

// Semua permintaan lewat POST. Halaman ini tidak memakai password.
function doGet() {
  return ContentService.createTextOutput("Operasional API is running.");
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var action = body.action;
    var payload = body.payload;
    var result;

    if (action === "getDailyReports") {
      result = getDailyReports();
    } else if (action === "addDailyReport") {
      result = addDailyReport(payload);
    } else if (action === "updateDailyReport") {
      result = updateDailyReport(payload);
    } else if (action === "deleteDailyReport") {
      result = deleteDailyReport(payload);
    } else if (action === "getReturOrders") {
      result = returList_();
    } else if (action === "importReturOrders") {
      result = withLock_(function () { return returImport_(payload || {}); });
    } else if (action === "updateReturOrders") {
      result = withLock_(function () { return returUpdate_(payload || {}); });
    } else if (action === "deleteReturOrder") {
      result = withLock_(function () { return returDelete_(payload || {}); });
    } else {
      result = { success: false, error: "Unknown action: " + action };
    }
    return jsonOutput_(result);
  } catch (err) {
    return jsonOutput_({ success: false, error: String(err) });
  }
}

// Mencegah dua permintaan menulis ke sheet retur bersamaan
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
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

// ══════════════════════════════════════════════════════════
//  PELACAKAN RETUR (pesanan belum lunas dari Accurate)
// ══════════════════════════════════════════════════════════
var RETUR_SHEET_NAME     = "ReturTracking";
var RETUR_TZ             = "Asia/Jakarta";
var RETUR_COLS = ["invoiceNo","orderDate","customer","resi","amount","accNote",
                  "status","internalNote","history","importedAt","updatedAt"];
var RETUR_VALID_STATUS = ["belum_dicek","transit","proses_retur","retur_kembali","selesai"];

// ── util ──
function returSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(RETUR_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(RETUR_SHEET_NAME);
    sh.getRange(1, 1, 1, RETUR_COLS.length).setValues([RETUR_COLS]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function returText_(v) { return v == null ? "" : String(v); }

// Tanggal selalu dikembalikan sebagai teks "yyyy-MM-dd" (hindari pergeseran zona waktu).
function returDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, RETUR_TZ, "yyyy-MM-dd");
  return returText_(v);
}

function returNow_() { return Utilities.formatDate(new Date(), RETUR_TZ, "yyyy-MM-dd HH:mm"); }

// Format sel sebagai teks agar "2026-11-30" tidak diubah Sheets menjadi tipe tanggal.
function returPrepareRows_(sh, startRow, n) {
  sh.getRange(startRow, 1, n, RETUR_COLS.length).setNumberFormat("@");
  sh.getRange(startRow, 5, n, 1).setNumberFormat("General");   // kolom amount tetap angka
}

// ── baca semua pesanan ──
function returList_() {
  var sh = returSheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, RETUR_COLS.length).getValues();
  return vals.filter(function (r) { return String(r[0]) !== ""; }).map(function (r) {
    var hist = [];
    try { hist = JSON.parse(r[8] || "[]"); } catch (e) {}
    return {
      invoiceNo: returText_(r[0]), orderDate: returDate_(r[1]), customer: returText_(r[2]),
      resi: returText_(r[3]), amount: Number(r[4]) || 0, accNote: returText_(r[5]),
      status: returText_(r[6]) || "belum_dicek", internalNote: returText_(r[7]),
      history: hist, importedAt: returText_(r[9])
    };
  });
}

// ── import dari Accurate: tambah pesanan baru, perbarui data tagihan pesanan lama ──
// Status, catatan, dan riwayat follow-up pesanan yang sudah ada TIDAK diubah.
function returImport_(p) {
  var orders = p.orders || [];
  if (!orders.length) return { success: true, added: 0, updated: 0 };
  var sh = returSheet_(), last = sh.getLastRow();
  var existing = last >= 2 ? sh.getRange(2, 1, last - 1, 6).getValues() : [];   // kolom A..F
  var index = {};
  existing.forEach(function (r, i) { index[String(r[0])] = i; });

  var now = returNow_(), fresh = [], seenNew = {}, updated = 0;
  orders.forEach(function (o) {
    var key = String(o.invoiceNo == null ? "" : o.invoiceNo).trim();
    if (!key) return;
    var has = function (v) { return v !== null && v !== undefined && v !== ""; };
    if (index.hasOwnProperty(key)) {
      var row = existing[index[key]];
      if (has(o.orderDate)) row[1] = o.orderDate;
      if (has(o.customer))  row[2] = o.customer;
      if (has(o.resi))      row[3] = o.resi;
      if (o.amount !== null && o.amount !== undefined) row[4] = Number(o.amount) || 0;
      if (has(o.accNote))   row[5] = o.accNote;
      updated++;
    } else if (!seenNew.hasOwnProperty(key)) {
      seenNew[key] = true;
      fresh.push([key, o.orderDate || "", o.customer || "", o.resi || "", Number(o.amount) || 0, o.accNote || "",
                  "belum_dicek", "", "[]", now, now]);
    }
  });

  if (updated) {
    // tulis ulang kolom B..F saja (kolom status/riwayat tidak tersentuh)
    sh.getRange(2, 2, existing.length, 5).setValues(existing.map(function (r) { return r.slice(1, 6); }));
  }
  if (fresh.length) {
    var start = sh.getLastRow() + 1;
    returPrepareRows_(sh, start, fresh.length);
    sh.getRange(start, 1, fresh.length, RETUR_COLS.length).setValues(fresh);
  }
  return { success: true, added: fresh.length, updated: updated };
}

// ── ubah status / catatan / riwayat (satu atau banyak pesanan sekaligus) ──
function returUpdate_(p) {
  var ups = p.updates || [];
  if (!ups.length) return { success: true, updated: 0 };
  var sh = returSheet_(), last = sh.getLastRow();
  if (last < 2) return { success: false, error: "Data retur masih kosong" };
  var keys = sh.getRange(2, 1, last - 1, 1).getValues(), index = {};
  keys.forEach(function (r, i) { index[String(r[0])] = i; });

  var block = sh.getRange(2, 7, last - 1, 5).getValues();   // kolom G..K
  var now = returNow_(), n = 0, missing = [];
  ups.forEach(function (u) {
    var k = String(u.invoiceNo);
    if (!index.hasOwnProperty(k)) { missing.push(k); return; }
    var b = block[index[k]];
    if (RETUR_VALID_STATUS.indexOf(u.status) < 0) throw new Error("Status tidak dikenal: " + u.status);
    b[0] = u.status;
    b[1] = u.internalNote || "";
    b[2] = JSON.stringify(u.history || []);
    b[4] = now;
    n++;
  });
  if (!n) return { success: false, error: "Pesanan tidak ditemukan di sheet: " + missing.join(", ") };
  sh.getRange(2, 7, last - 1, 5).setValues(block);
  return { success: true, updated: n, missing: missing };
}

// ── hapus pesanan dari daftar ──
function returDelete_(p) {
  var sh = returSheet_(), last = sh.getLastRow();
  if (last < 2) return { success: false, error: "Data retur masih kosong" };
  var keys = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < keys.length; i++) {
    if (String(keys[i][0]) === String(p.invoiceNo)) { sh.deleteRow(i + 2); return { success: true }; }
  }
  return { success: false, error: "Pesanan tidak ditemukan" };
}
