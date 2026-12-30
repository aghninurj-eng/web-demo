// ============================================================
//  ADVERTISER WEEKLY REPORT — Code.gs
//  Apps Script Backend — TERPISAH dari project Kalender.
//  Pasang script ini di project Apps Script yang terikat pada
//  SPREADSHEET BARU khusus laporan advertiser mingguan.
// ============================================================

const SHEET_PRODUK = "Produk";
const SHEET_KONTEN = "Konten";
const SHEET_EVAL   = "Eval";
const SHEET_META   = "Meta";

// "periode" = tanggal Senin dari minggu laporan, format "YYYY-MM-DD".
// Setiap minggu baru, Produk & Eval mendapat baris baru (bukan overwrite),
// sehingga histori mingguan tersimpan penuh untuk perbandingan tren.
// "tipeIklan": "Manual" (produk spesifik) atau "Otomatis" (Iklan Otomatis Shopee —
// satu baris mewakili SATU akun/kampanye, bukan satu SKU, karena produknya
// berganti tiap hari oleh algoritma dan tidak bisa/perlu dicatat per-SKU).
// "tanggalMulai"/"tanggalStop": tanggal aktual iklan berjalan — independen dari
// "periode", supaya keputusan stop di tengah minggu (bukan cuma pas review
// mingguan) tetap tercatat sesuai kenyataan.
const COLS_PRODUK = ["id","periode","name","channel","hargaJual","bpp","qty","omsetIklan","biayaIklan","isTest","rekomendasi","tipeIklan","tanggalMulai","tanggalStop"];
const COLS_KONTEN = ["id","produk","channel","masalahListing","dampak","perbaikan","pic","deadline","selesai"];
const COLS_EVAL   = ["id","periode","kategoriTindakan","produk","channel","tindakan","target","hasil","berhasil","alasan","tindakLanjut"];
const COLS_META   = ["key","value"];

// ── Auth token ────────────────────────────────────────────────
// WAJIB diisi sebelum halaman dibuka ke publik, kalau tidak semua
// request akan ditolak. Set di: Project Settings ▸ Script Properties
// ▸ key "APP_TOKEN". Nilainya HARUS sama persis dengan variabel
// GATE_PASSWORD di advertiser.html (dipakai ulang sebagai token).
const APP_TOKEN = PropertiesService.getScriptProperties().getProperty("APP_TOKEN") || "";

function isAuthorized_(token) {
  return !!APP_TOKEN && token === APP_TOKEN;
}

// ── Entry Point: GET ─────────────────────────────────────────
// Dipanggil dari advertiser.html via fetch(URL + "?action=getReport")
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || "";
  const token  = (e && e.parameter && e.parameter.token) || "";

  if (action === "getReport") {
    if (!isAuthorized_(token)) {
      return jsonResponse_({ success: false, error: "Unauthorized" });
    }
    return jsonResponse_({
      meta:     getMeta(),
      products: getRows_(SHEET_PRODUK, COLS_PRODUK),
      content:  getRows_(SHEET_KONTEN, COLS_KONTEN),
      evals:    getRows_(SHEET_EVAL, COLS_EVAL)
    });
  }

  return ContentService.createTextOutput(
    "Advertiser Report API is running. Gunakan ?action=getReport untuk membaca data."
  );
}

// ── Entry Point: POST ────────────────────────────────────────
function doPost(e) {
  let result;
  try {
    const body = JSON.parse(e.postData.contents);
    if (!isAuthorized_(body.token)) {
      return jsonResponse_({ success: false, error: "Unauthorized" });
    }
    const action  = body.action;
    const payload = body.payload;

    switch (action) {
      case "addProduct":    result = addRow_(SHEET_PRODUK, COLS_PRODUK, payload); break;
      case "updateProduct": result = updateRow_(SHEET_PRODUK, COLS_PRODUK, payload); break;
      case "deleteProduct": result = deleteRow_(SHEET_PRODUK, payload); break;
      case "duplicateProdukPeriode": result = duplicateProdukPeriode_(payload); break;

      case "addContent":    result = addRow_(SHEET_KONTEN, COLS_KONTEN, payload); break;
      case "updateContent": result = updateRow_(SHEET_KONTEN, COLS_KONTEN, payload); break;
      case "deleteContent": result = deleteRow_(SHEET_KONTEN, payload); break;

      case "addEval":       result = addRow_(SHEET_EVAL, COLS_EVAL, payload); break;
      case "updateEval":    result = updateRow_(SHEET_EVAL, COLS_EVAL, payload); break;
      case "deleteEval":    result = deleteRow_(SHEET_EVAL, payload); break;

      case "setMeta":       result = setMeta(payload); break;

      default:
        result = { success: false, error: "Unknown action: " + action };
    }
  } catch (err) {
    result = { success: false, error: err.message };
  }
  return jsonResponse_(result);
}

// ── Duplikat semua Produk dari satu periode ke periode baru ─
// Dipakai tombol "Duplikat ke Minggu Baru": menyalin baris produk
// aktif minggu lalu jadi baris baru (id baru) untuk minggu ini,
// supaya advertiser tinggal mengubah angka yang berubah saja.
// Field "rekomendasi" sengaja dikosongkan lagi karena harus dinilai
// ulang tiap minggu, bukan dibawa otomatis dari minggu sebelumnya.
// Produk yang rekomendasinya sudah "Stop Iklan" TIDAK diikutkan — kalau
// sudah diputuskan berhenti (kapan pun di tengah minggu), tidak perlu
// terbawa lagi ke minggu berikutnya.
function duplicateProdukPeriode_(payload) {
  const sheet = getOrCreateSheet_(SHEET_PRODUK, COLS_PRODUK);
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return { success: true, count: 0, skipped: 0 };

  const headers     = data[0];
  const periodeCol  = headers.indexOf("periode");
  const idCol       = headers.indexOf("id");
  const rekomenCol  = headers.indexOf("rekomendasi");
  const stopCol     = headers.indexOf("tanggalStop");
  const newRows     = [];
  let   skipped     = 0;

  for (let r = 1; r < data.length; r++) {
    if (normalizeCell_(data[r][periodeCol]) === payload.fromPeriode) {
      if (data[r][rekomenCol] === "Stop Iklan") { skipped++; continue; }
      const row = data[r].slice();
      row[idCol]      = Utilities.getUuid();
      row[periodeCol] = payload.toPeriode;
      row[rekomenCol] = "";
      if (stopCol > -1) row[stopCol] = "";
      newRows.push(row);
    }
  }
  newRows.forEach(function(row) { sheet.appendRow(row); });
  return { success: true, count: newRows.length, skipped: skipped };
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Generic Sheet Helpers ────────────────────────────────────
function getOrCreateSheet_(name, columns) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(name);
  const styleHeader_ = function() {
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, columns.length)
         .setBackground("#1A1D2E")
         .setFontColor("#FFFFFF")
         .setFontWeight("bold");
  };
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(columns);
    styleHeader_();
  } else if (!sheet.getRange(1, 1).getValue()) {
    // Perbaikan otomatis: kalau baris judul (baris 1) kosong/hilang, tulis ulang
    // di tempat. Header kosong bikin getRows_ tidak tahu nama kolom, sehingga
    // SEMUA data ikut salah baca/terlihat hilang — jadi ini diperbaiki lebih dulu
    // sebelum baris data lain sempat dibaca.
    sheet.getRange(1, 1, 1, columns.length).setValues([columns]);
    styleHeader_();
  } else {
    // Migrasi otomatis: kalau field baru ditambahkan ke COLS_* (mis. update fitur
    // ini), TAMBAHKAN nama kolomnya di akhir baris judul secara otomatis — tanpa
    // perlu diedit manual di Sheet. Hanya dilakukan kalau kolom yang SUDAH ADA
    // persis sama & berurutan sama dengan awal array "columns" (aman ditambah di
    // belakang); kalau strukturnya beda dari dugaan, dibiarkan saja supaya tidak
    // berisiko salah menimpa data yang sudah ada.
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    const existingHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const isSafePrefix = columns.slice(0, existingHeaders.length).join("\u0001") === existingHeaders.join("\u0001");
    if (isSafePrefix && existingHeaders.length < columns.length) {
      const missing = columns.slice(existingHeaders.length);
      sheet.getRange(1, existingHeaders.length + 1, 1, missing.length).setValues([missing]);
      styleHeader_();
    }
  }
  // Paksa kolom "periode"/"deadline" jadi format Plain Text ("@"), supaya Sheets
  // TIDAK otomatis mengubah string tanggal ("2026-08-17") jadi objek Date saat
  // disimpan. Kalau ini kejadian, perbandingan periode di frontend gagal cocok
  // dan produk terlihat "hilang" begitu data dimuat ulang dari server.
  ["periode", "deadline", "tanggalMulai", "tanggalStop"].forEach(function(colName) {
    const idx = columns.indexOf(colName);
    if (idx > -1) {
      sheet.getRange(1, idx + 1, sheet.getMaxRows(), 1).setNumberFormat("@");
    }
  });
  return sheet;
}

// Kalau sebuah cell SUDAH kadung tersimpan sebagai Date (mis. data lama sebelum
// fix ini ada), kembalikan sebagai string "yyyy-MM-dd" yang bersih supaya tetap
// cocok dengan string periode yang dipakai di frontend.
function normalizeCell_(value) {
  if (Object.prototype.toString.call(value) === "[object Date]") {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return value;
}

function getRows_(sheetName, columns) {
  const sheet = getOrCreateSheet_(sheetName, columns);
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = normalizeCell_(row[i]));
    return obj;
  });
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

// ── Meta (key/value, misal Total Omset Marketplace) ─────────
function getMeta() {
  const sheet = getOrCreateSheet_(SHEET_META, COLS_META);
  const data  = sheet.getDataRange().getValues();
  const meta  = {};
  data.slice(1).forEach(row => { meta[row[0]] = row[1]; });
  return meta;
}

function setMeta(payload) {
  const sheet = getOrCreateSheet_(SHEET_META, COLS_META);
  const data  = sheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (data[r][0] === payload.key) {
      sheet.getRange(r + 1, 2).setValue(payload.value);
      return { success: true };
    }
  }
  sheet.appendRow([payload.key, payload.value]);
  return { success: true };
}