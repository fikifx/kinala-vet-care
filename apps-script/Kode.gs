// ================================================================
//  GIS Peralatan Medis & Obat - Kinaila Vet Care
//  Google Apps Script - Kode.gs  v5.0 — fix: baris baru tidak lagi nyelip di bawah TOTAL
//  Satu file HTML: dashboard-stok-kinaila-vetcare
// ================================================================

var DATA_START_ROW = 5;
var SHEETS = ["Dok Aila", "Dok Ratri"];
// Kolom I (STOK_MIN) bersifat opsional & baru — aman untuk data lama yang belum punya kolom ini.
var COL = {
  NO: 0,
  NAMA: 1,
  JUMLAH: 2,
  SATUAN: 3,
  KET: 4,
  HARGA_SAT: 5,
  TOTAL: 6,
  TS: 7,
  STOK_MIN: 8,
};
var NUM_COLS = 9;

// ── WEB APP ENTRY POINT ─────────────────────────────
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile("dashboard-stok-kinaila-vetcare")
    .setTitle("Dashboard Monitoring Stok — Kinaila Vet Care")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var action = payload.action;
    var args = payload.args || [];
    var result;

    // Simple RPC router
    var allowedFunctions = [
      "getDashboardData",
      "processForm",
      "updateItem",
      "deleteItem",
      "importCSV",
      "getPasienData",
      "processPasienForm",
      "updatePasien",
      "deletePasien",
      "uploadFileToDrive",
      "getKeuanganData",
      "processKeuanganForm",
      "updateKeuangan",
      "deleteKeuangan",
      "getRekapUmum",
      "fixPasienHeaders",
    ];

    if (allowedFunctions.indexOf(action) !== -1) {
      result = this[action].apply(this, args);
    } else {
      throw new Error("Action tidak diizinkan: " + action);
    }

    return ContentService.createTextOutput(
      JSON.stringify({ status: "success", data: result }),
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: "error", message: err.toString() }),
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

// ── MENU ───────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🐾 Kinaila Vet Care")
    .addItem("📊 Buka Dashboard", "showDashboard")
    .addSeparator()
    .addItem("📤 Export CSV - Dok Aila", "exportAila")
    .addItem("📤 Export CSV - Dok Ratri", "exportRatri")
    .addItem("📤 Export CSV - Semua", "exportAll")
    .addSeparator()
    .addItem("🔄 Refresh", "refreshAll")
    .addItem("✨ Perbaiki Format Header", "fixHeaders")
    .addItem("🏥 Perbaiki Header Pasien (21 Kolom)", "fixPasienHeaders")
    .addToUi();
}

function showDashboard() {
  var html = HtmlService.createHtmlOutputFromFile(
    "dashboard-stok-kinaila-vetcare",
  )
    .setWidth(1000)
    .setHeight(680);
  SpreadsheetApp.getUi().showModalDialog(
    html,
    "🐾 Kinaila Vet Care — Dashboard Monitoring Stok",
  );
}

// ── PERBAIKI HEADER ────────────────────────────────
function fixHeaders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var headers = [
    "No",
    "Nama Barang",
    "Jumlah",
    "Satuan",
    "Keterangan",
    "Harga Satuan",
    "Total (Rp)",
    "Timestamp",
    "Stok Minimum",
  ];

  SHEETS.forEach(function (sheetName) {
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }

    // Tulis Header di baris 4
    sheet.getRange(4, 1, 1, headers.length).setValues([headers]);
    sheet
      .getRange(4, 1, 1, headers.length)
      .setFontWeight("bold")
      .setBackground("#EAF2EE");
    sheet.setFrozenRows(4);

    // Tulis Judul di baris 2
    sheet.getRange(2, 2).setValue("DATA STOK - " + sheetName.toUpperCase());
    sheet.getRange(2, 2).setFontWeight("bold").setFontSize(14);
  });

  SpreadsheetApp.getUi().alert(
    "Format Header berhasil diperbaiki! Silakan cek sheet Dok Aila dan Dok Ratri.",
  );
}

function fixPasienHeaders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(PASIEN_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PASIEN_SHEET_NAME);
  }
<<<<<<< HEAD

=======
  
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
  var firstCell = sheet.getRange(1, 1).getValue();
  // Jika baris pertama bukan header, sisipkan baris kosong dulu
  if (String(firstCell).toLowerCase() !== "no") {
    sheet.insertRowBefore(1);
  }
<<<<<<< HEAD

  // Selalu tulis ulang header agar kolom baru ikut masuk
  sheet
    .getRange(1, 1, 1, 21)
    .setValues([
      [
        "No",
        "Timestamp",
        "Nama Owner",
        "No HP Owner",
        "Nama Kucing",
        "Umur",
        "BB",
        "Suhu",
        "Keluhan",
        "Diagnosa",
        "Treatment",
        "Biaya Layanan",
        "Metode Pembayaran",
        "Bukti Pembayaran",
        "Status Pembayaran",
        "Jenis Pengobatan",
        "Visit Rumah",
        "Detail Rawat Jalan",
        "Riwayat Bayar",
        "Riwayat Vaksin",
        "Riwayat Obat Cacing",
      ],
    ]);
  sheet.getRange(1, 1, 1, 21).setFontWeight("bold").setBackground("#EAF2EE");
  sheet.setFrozenRows(1);

  if (SpreadsheetApp.getUi) {
    try {
      SpreadsheetApp.getUi().alert(
        "Header Data Pasien berhasil diperbarui ke 21 kolom terbaru!",
      );
    } catch (e) {}
=======
  
  // Selalu tulis ulang header agar kolom baru ikut masuk
  sheet.getRange(1, 1, 1, 21).setValues([[
    "No",
    "Timestamp",
    "Nama Owner",
    "No HP Owner",
    "Nama Kucing",
    "Umur",
    "BB",
    "Suhu",
    "Keluhan",
    "Diagnosa",
    "Treatment",
    "Biaya Layanan",
    "Metode Pembayaran",
    "Bukti Pembayaran",
    "Status Pembayaran",
    "Jenis Pengobatan",
    "Visit Rumah",
    "Detail Rawat Jalan",
    "Riwayat Bayar",
    "Riwayat Vaksin",
    "Riwayat Obat Cacing"
  ]]);
  sheet.getRange(1, 1, 1, 21).setFontWeight("bold").setBackground("#EAF2EE");
  sheet.setFrozenRows(1);
  
  if(SpreadsheetApp.getUi) {
    try {
      SpreadsheetApp.getUi().alert("Header Data Pasien berhasil diperbarui ke 21 kolom terbaru!");
    } catch(e) {}
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
  }
}

// ── HELPERS ──────────────────────────────────────────
function getSheetOrThrow_(name) {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!s) throw new Error("Sheet '" + name + "' tidak ditemukan!");
  return s;
}

// Cari baris TOTAL (baris ringkasan di paling bawah tabel), kalau ada.
// Mencari di kolom A sampai G supaya tidak peduli di kolom mana label "TOTAL" ditulis.
function findTotalRow_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < DATA_START_ROW) return null;
  var rows = sheet
    .getRange(DATA_START_ROW, 1, lastRow - DATA_START_ROW + 1, 7)
    .getValues();
  for (var i = 0; i < rows.length; i++) {
    for (var c = 0; c < rows[i].length; c++) {
      if (String(rows[i][c]).trim().toUpperCase() === "TOTAL")
        return DATA_START_ROW + i;
    }
  }
  return null;
}

function nextNo_(sheet) {
  var totalRow = findTotalRow_(sheet);
  var boundary = totalRow ? totalRow - 1 : sheet.getLastRow();
  var noUrut = 1;
  if (boundary >= DATA_START_ROW) {
    sheet
      .getRange(DATA_START_ROW, 1, boundary - DATA_START_ROW + 1, 1)
      .getValues()
      .forEach(function (r) {
        var n = parseInt(r[0]);
        if (!isNaN(n) && n >= noUrut) noUrut = n + 1;
      });
  }
  return noUrut;
}

// Cari baris kosong (kolom Nama Barang kosong) di dalam area data, sebelum baris TOTAL.
// Kalau tidak ada baris kosong lagi, sisipkan baris baru tepat di atas TOTAL (TOTAL tetap di bawah).
// Kalau sheet belum punya baris TOTAL sama sekali, fallback ke baris terakhir + 1 seperti biasa.
function findWritableRow_(sheet) {
  var totalRow = findTotalRow_(sheet);
  var boundary = totalRow ? totalRow - 1 : sheet.getLastRow();

  if (boundary >= DATA_START_ROW) {
    var names = sheet
      .getRange(DATA_START_ROW, COL.NAMA + 1, boundary - DATA_START_ROW + 1, 1)
      .getValues();
    for (var i = 0; i < names.length; i++) {
      if (!names[i][0] || String(names[i][0]).trim() === "")
        return DATA_START_ROW + i;
    }
  }
  if (totalRow) {
    sheet.insertRowBefore(totalRow);
    return totalRow; // baris baru menempati posisi ini, TOTAL bergeser ke bawahnya
  }
  return Math.max(sheet.getLastRow() + 1, DATA_START_ROW);
}

// ── GET DASHBOARD DATA (ringkasan + daftar lengkap + alert stok) ──
function getDashboardData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = {
    sheets: {},
    total: { items: 0, harga: 0 },
    recent: [],
    alerts: [],
  };

  SHEETS.forEach(function (name) {
    var s = ss.getSheetByName(name);
    var stat = { items: 0, harga: 0, lastUpdate: "-", topItems: [], list: [] };

    if (s && s.getLastRow() >= DATA_START_ROW) {
      var numRows = s.getLastRow() - DATA_START_ROW + 1;
      var rows = s.getRange(DATA_START_ROW, 1, numRows, NUM_COLS).getValues();
      var latestTs = null;
      var topMap = {};

      rows.forEach(function (r, i) {
        if (!r[COL.NAMA] || r[COL.NAMA].toString().trim() === "") return;
        if (r[COL.NAMA].toString().trim().toUpperCase() === "TOTAL") return;
        var stokMin = parseFloat(r[COL.STOK_MIN]) || 0;
        var jumlah = parseFloat(r[COL.JUMLAH]) || 0;
        var total = parseFloat(r[COL.TOTAL]) || 0;

        stat.items++;
        stat.harga += total;
        if (r[COL.TS] instanceof Date && (!latestTs || r[COL.TS] > latestTs))
          latestTs = r[COL.TS];

        var key = r[COL.NAMA].toString().trim();
        topMap[key] = (topMap[key] || 0) + total;

        var rowNumber = DATA_START_ROW + i;
        var item = {
          row: rowNumber,
          sheet: name,
          nama: r[COL.NAMA],
          jumlah: jumlah,
          satuan: r[COL.SATUAN],
          keterangan: r[COL.KET],
          hargaSat: parseFloat(r[COL.HARGA_SAT]) || 0,
          total: total,
          stokMin: stokMin,
          ts: r[COL.TS] instanceof Date ? r[COL.TS].getTime() : 0,
        };
        stat.list.push(item);
        result.recent.push(item);

        if (stokMin > 0 && jumlah <= stokMin) {
          result.alerts.push({
            sheet: name,
            nama: item.nama,
            jumlah: jumlah,
            satuan: item.satuan,
            stokMin: stokMin,
            status: jumlah <= 0 ? "HABIS" : "MENIPIS",
          });
        }
      });

      if (latestTs)
        stat.lastUpdate = Utilities.formatDate(
          latestTs,
          Session.getScriptTimeZone(),
          "dd/MM/yy HH:mm",
        );
      stat.topItems = Object.keys(topMap)
        .map(function (k) {
          return { nama: k, total: topMap[k] };
        })
        .sort(function (a, b) {
          return b.total - a.total;
        })
        .slice(0, 8);
    }

    result.sheets[name] = stat;
    result.total.items += stat.items;
    result.total.harga += stat.harga;
  });

  result.recent.sort(function (a, b) {
    return b.ts - a.ts;
  });
  result.recent = result.recent.slice(0, 8);
  result.alerts.sort(function (a, b) {
    return a.jumlah - b.jumlah;
  });
  return result;
}

function ensureHeaders_(sheet) {
  var headerRange = sheet.getRange(4, 1);
  if (headerRange.getValue() === "") {
    var headers = [
      "No",
      "Nama Barang",
      "Jumlah",
      "Satuan",
      "Keterangan",
      "Harga Satuan",
      "Total (Rp)",
      "Timestamp",
      "Stok Minimum",
    ];
    sheet.getRange(4, 1, 1, headers.length).setValues([headers]);
    sheet
      .getRange(4, 1, 1, headers.length)
      .setFontWeight("bold")
      .setBackground("#EAF2EE");
    sheet.setFrozenRows(4);
    sheet
      .getRange(2, 2)
      .setValue("DATA STOK - " + sheet.getName().toUpperCase());
    sheet.getRange(2, 2).setFontWeight("bold").setFontSize(14);
  }
}

// ── TAMBAH BARANG ────────────────────────────────────
function debugPasien() {
  try {
    var data = getPasienData();
    var msg = "Jumlah data terbaca: " + data.length + "\n\n";
    if (data.length > 0) {
      msg += "Data pertama: " + JSON.stringify(data[0]);
    } else {
      var sheet = getPasienSheet_();
      var lastRow = sheet.getLastRow();
      msg += "lastRow di sheet: " + lastRow + "\n";
      msg += "PASIEN_START_ROW: " + PASIEN_START_ROW + "\n";
      if (lastRow >= PASIEN_START_ROW) {
<<<<<<< HEAD
        var rawData = sheet
          .getRange(PASIEN_START_ROW, 1, lastRow - PASIEN_START_ROW + 1, 18)
          .getValues();
=======
        var rawData = sheet.getRange(PASIEN_START_ROW, 1, lastRow - PASIEN_START_ROW + 1, 18).getValues();
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
        msg += "Jumlah raw row: " + rawData.length + "\n";
        msg += "Raw Row 1 Nama Owner (r[2]): '" + rawData[0][2] + "'\n";
      }
    }
    SpreadsheetApp.getUi().alert("DEBUG INFO:\n" + msg);
  } catch (e) {
    SpreadsheetApp.getUi().alert("DEBUG ERROR:\n" + e.message);
  }
}

function processForm(f) {
  var sheet = getSheetOrThrow_(f.pilihDokter);
  ensureHeaders_(sheet);
  var noUrut = nextNo_(sheet);
  var jumlah = parseFloat(f.jumlah) || 0;
  var harga = parseFloat(f.hargaSatuan) || 0;
  var stokMin = parseFloat(f.stokMinimum) || 0;
  var row = findWritableRow_(sheet);
  sheet
    .getRange(row, 1, 1, NUM_COLS)
    .setValues([
      [
        noUrut,
        (f.namaBarang || "").trim(),
        jumlah,
        (f.satuan || "").trim(),
        (f.keterangan || "").trim(),
        harga,
        jumlah * harga,
        new Date(),
        stokMin,
      ],
    ]);
  return { ok: true, no: noUrut, sheet: f.pilihDokter, row: row };
}

// ── EDIT BARANG ───────────────────────────────────────
function updateItem(sheetName, rowNumber, f) {
  var sheet = getSheetOrThrow_(sheetName);
  rowNumber = parseInt(rowNumber);
  var totalRow = findTotalRow_(sheet);
  var boundary = totalRow ? totalRow - 1 : sheet.getLastRow();
  if (isNaN(rowNumber) || rowNumber < DATA_START_ROW || rowNumber > boundary) {
    throw new Error(
      "Baris data tidak valid, mungkin sudah berubah. Silakan refresh dan coba lagi.",
    );
  }
  var existingNo = sheet.getRange(rowNumber, 1, 1, 1).getValue();
  var jumlah = parseFloat(f.jumlah) || 0;
  var harga = parseFloat(f.hargaSatuan) || 0;
  var stokMin = parseFloat(f.stokMinimum) || 0;
  sheet
    .getRange(rowNumber, 1, 1, NUM_COLS)
    .setValues([
      [
        existingNo,
        (f.namaBarang || "").trim(),
        jumlah,
        (f.satuan || "").trim(),
        (f.keterangan || "").trim(),
        harga,
        jumlah * harga,
        new Date(),
        stokMin,
      ],
    ]);
  return { ok: true, sheet: sheetName, row: rowNumber };
}

// ── HAPUS BARANG ──────────────────────────────────────
function deleteItem(sheetName, rowNumber) {
  var sheet = getSheetOrThrow_(sheetName);
  rowNumber = parseInt(rowNumber);
  var totalRow = findTotalRow_(sheet);
  var boundary = totalRow ? totalRow - 1 : sheet.getLastRow();
  if (isNaN(rowNumber) || rowNumber < DATA_START_ROW || rowNumber > boundary) {
    throw new Error(
      "Baris data tidak valid, mungkin sudah berubah. Silakan refresh dan coba lagi.",
    );
  }
  sheet.deleteRow(rowNumber);
  return { ok: true, sheet: sheetName };
}

// ── IMPORT CSV ──────────────────────────────────────
function importCSV(sheetName, csvData) {
  var sheet = getSheetOrThrow_(sheetName);
  ensureHeaders_(sheet);
  var lines = csvData.trim().split("\n");
  var added = 0;
  var noUrut = nextNo_(sheet);
  var start = lines[0].toLowerCase().indexOf("nama") > -1 ? 1 : 0;
  for (var i = start; i < lines.length; i++) {
    var cols = parseCSVLine(lines[i]);
    if (!cols || cols.length < 2) continue;
    var nama = (cols[0] || "").trim().replace(/^"|"$/g, "");
    if (!nama) continue;
    var jumlah = parseFloat(cols[1]) || 0;
    var satuan = (cols[2] || "pcs").trim().replace(/^"|"$/g, "");
    var ket = (cols[3] || "").trim().replace(/^"|"$/g, "");
    var hargaS = parseFloat(cols[4]) || 0;
    var stokMin = parseFloat(cols[5]) || 0;
    var row = findWritableRow_(sheet);
    sheet
      .getRange(row, 1, 1, NUM_COLS)
      .setValues([
        [
          noUrut++,
          nama,
          jumlah,
          satuan,
          ket,
          hargaS,
          jumlah * hargaS,
          new Date(),
          stokMin,
        ],
      ]);
    added++;
  }
  return { ok: true, added: added, sheet: sheetName };
}

function parseCSVLine(line) {
  var result = [],
    cur = "",
    inQ = false;
  for (var i = 0; i < line.length; i++) {
    var c = line[i];
    if (c === '"') {
      inQ = !inQ;
    } else if (c === "," && !inQ) {
      result.push(cur);
      cur = "";
    } else {
      cur += c;
    }
  }
  result.push(cur);
  return result;
}

// ── EXPORT CSV ──────────────────────────────────────
function exportSheetData(sheetName) {
  var sheet = getSheetOrThrow_(sheetName);
  if (sheet.getLastRow() < DATA_START_ROW)
    return { ok: true, csv: "", rows: 0 };

  var rows = sheet
    .getRange(
      DATA_START_ROW,
      1,
      sheet.getLastRow() - DATA_START_ROW + 1,
      NUM_COLS,
    )
    .getValues();
  var lines = [
    '"No","Nama Barang","Jumlah","Satuan","Keterangan","Harga Satuan","Total (Rp)","Timestamp","Stok Minimum"',
  ];
  rows.forEach(function (r) {
    if (!r[COL.NAMA] || r[COL.NAMA].toString().trim() === "") return;
    if (r[COL.NAMA].toString().trim().toUpperCase() === "TOTAL") return;
    var ts =
      r[COL.TS] instanceof Date
        ? Utilities.formatDate(
            r[COL.TS],
            Session.getScriptTimeZone(),
            "dd/MM/yyyy HH:mm:ss",
          )
        : "";
    lines.push(
      [
        r[COL.NO],
        q(r[COL.NAMA]),
        r[COL.JUMLAH],
        q(r[COL.SATUAN]),
        q(r[COL.KET]),
        r[COL.HARGA_SAT],
        r[COL.TOTAL],
        q(ts),
        r[COL.STOK_MIN] || 0,
      ].join(","),
    );
  });
  return {
    ok: true,
    csv: lines.join("\n"),
    rows: lines.length - 1,
    sheet: sheetName,
  };
}

function exportAllData() {
  var combined = [];
  SHEETS.forEach(function (name) {
    var res = exportSheetData(name);
    if (res.csv) {
      var csvLines = res.csv.split("\n");
      if (combined.length === 0) combined.push('"Dokter",' + csvLines[0]);
      for (var i = 1; i < csvLines.length; i++)
        combined.push('"' + name + '",' + csvLines[i]);
    }
  });
  return { ok: true, csv: combined.join("\n"), rows: combined.length - 1 };
}

function q(v) {
  return '"' + String(v).replace(/"/g, '""') + '"';
}

// Shortcut menu export
function exportAila() {
  _dlg('"Dok Aila"');
}
function exportRatri() {
  _dlg('"Dok Ratri"');
}
function exportAll() {
  _dlgAll();
}

function _dlg(sh) {
  var code =
    "<scr" +
    'ipt>google.script.run.withSuccessHandler(function(r){if(!r.csv)return;var b=new Blob([r.csv],{type:"text/csv"});var u=URL.createObjectURL(b);var a=document.createElement("a");a.href=u;a.download="export.csv";a.click();setTimeout(window.close,1000);}).exportSheetData(' +
    sh +
    ");</scr" +
    "ipt>";
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(code).setWidth(1).setHeight(1),
    "Exporting...",
  );
}
function _dlgAll() {
  var code =
    "<scr" +
    'ipt>google.script.run.withSuccessHandler(function(r){if(!r.csv)return;var b=new Blob([r.csv],{type:"text/csv"});var u=URL.createObjectURL(b);var a=document.createElement("a");a.href=u;a.download="export-all.csv";a.click();setTimeout(window.close,1000);}).exportAllData();</scr' +
    "ipt>";
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(code).setWidth(1).setHeight(1),
    "Exporting...",
  );
}

function refreshAll() {
  SpreadsheetApp.getActiveSpreadsheet().toast(
    "Data ter-refresh!",
    "🐾 Kinaila Vet Care",
    3,
  );
}

// ================================================================
// ================================================================
// FITUR DATA PASIEN
// ================================================================

var PASIEN_SHEET_NAME = "Data Pasien";
var PASIEN_START_ROW = 2; // Baris 1 = header

// Header lengkap 21 kolom
var PASIEN_HEADERS = [
<<<<<<< HEAD
  "No",
  "Timestamp",
  "Nama Owner",
  "No HP Owner",
  "Nama Kucing",
  "Umur",
  "BB",
  "Suhu",
  "Keluhan",
  "Diagnosa",
  "Treatment",
  "Biaya Layanan",
  "Metode Pembayaran",
  "Bukti Pembayaran",
  "Status Pembayaran",
  "Jenis Pengobatan",
  "Visit Rumah",
  "Detail Rawat Jalan",
  "Riwayat Bayar",
  "Riwayat Vaksin",
  "Riwayat Obat Cacing",
=======
  "No", "Timestamp", "Nama Owner", "No HP Owner", "Nama Kucing",
  "Umur", "BB", "Suhu", "Keluhan", "Diagnosa",
  "Treatment", "Biaya Layanan", "Metode Pembayaran", "Bukti Pembayaran", "Status Pembayaran",
  "Jenis Pengobatan", "Visit Rumah", "Detail Rawat Jalan",
  "Riwayat Bayar", "Riwayat Vaksin", "Riwayat Obat Cacing"
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
];

/**
 * Ambil sheet Data Pasien. Jika belum ada, buat + set header.
 * Jika sudah ada tapi kurang kolom, tambahkan header kolom baru.
 * Tidak menulis apapun kalau header sudah lengkap (cepat).
 */
function getPasienSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(PASIEN_SHEET_NAME);
<<<<<<< HEAD

  if (!sheet) {
    // Sheet belum ada — buat baru dengan header lengkap
    sheet = ss.insertSheet(PASIEN_SHEET_NAME);
    sheet
      .getRange(1, 1, 1, PASIEN_HEADERS.length)
      .setValues([PASIEN_HEADERS])
      .setFontWeight("bold")
      .setBackground("#EAF2EE");
    sheet.setFrozenRows(1);
    return sheet;
  }

=======
  
  if (!sheet) {
    // Sheet belum ada — buat baru dengan header lengkap
    sheet = ss.insertSheet(PASIEN_SHEET_NAME);
    sheet.getRange(1, 1, 1, PASIEN_HEADERS.length)
         .setValues([PASIEN_HEADERS])
         .setFontWeight("bold")
         .setBackground("#EAF2EE");
    sheet.setFrozenRows(1);
    return sheet;
  }
  
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
  // Sheet sudah ada — cek apakah header perlu ditambahkan
  var lastCol = sheet.getLastColumn();
  if (lastCol < PASIEN_HEADERS.length) {
    // Baca header yang ada
<<<<<<< HEAD
    var existingHeaders =
      lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];

=======
    var existingHeaders = lastCol > 0
      ? sheet.getRange(1, 1, 1, lastCol).getValues()[0]
      : [];
    
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
    // Cek apakah A1 sudah "No" (ada header). Kalau belum, set semua header
    var firstVal = String(existingHeaders[0] || "").toLowerCase();
    if (firstVal !== "no") {
      // Sheet punya data tapi tanpa header — tambahkan header di baris 1
      // Ini jarang terjadi, tapi handle untuk safety
      sheet.insertRowBefore(1);
<<<<<<< HEAD
      sheet
        .getRange(1, 1, 1, PASIEN_HEADERS.length)
        .setValues([PASIEN_HEADERS])
        .setFontWeight("bold")
        .setBackground("#EAF2EE");
=======
      sheet.getRange(1, 1, 1, PASIEN_HEADERS.length)
           .setValues([PASIEN_HEADERS])
           .setFontWeight("bold")
           .setBackground("#EAF2EE");
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
      sheet.setFrozenRows(1);
    } else {
      // Header ada, tapi kurang kolom — tambahkan kolom yang kurang
      for (var c = lastCol + 1; c <= PASIEN_HEADERS.length; c++) {
<<<<<<< HEAD
        sheet
          .getRange(1, c)
          .setValue(PASIEN_HEADERS[c - 1])
          .setFontWeight("bold")
          .setBackground("#EAF2EE");
      }
    }
  }

=======
        sheet.getRange(1, c)
             .setValue(PASIEN_HEADERS[c - 1])
             .setFontWeight("bold")
             .setBackground("#EAF2EE");
      }
    }
  }
  
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
  return sheet;
}

/**
 * Fungsi publik: jalankan sekali dari GAS Editor untuk migrasi header lama ke 21 kolom.
 */
function fixPasienHeaders() {
  getPasienSheet_(); // Trigger header fix
  SpreadsheetApp.getActiveSpreadsheet().toast(
    "Header 'Data Pasien' sudah diperbarui ke 21 kolom.",
<<<<<<< HEAD
    "✅ Fix Pasien Headers",
    4,
=======
    "✅ Fix Pasien Headers", 4
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
  );
}

/**
 * Baca semua data pasien dari sheet.
 * Mengembalikan array objek, diurutkan dari No terbesar (terbaru).
 */
function getPasienData() {
  var sheet = getPasienSheet_();
  var lastRow = sheet.getLastRow();
<<<<<<< HEAD

  // Tidak ada data (hanya header atau kosong)
  if (lastRow < PASIEN_START_ROW) return [];

  var numDataRows = lastRow - PASIEN_START_ROW + 1;
  var numCols = PASIEN_HEADERS.length; // Selalu baca 21 kolom

  // Pastikan sheet punya cukup kolom (bisa terjadi kalau data lama hanya 15 kolom)
  var sheetCols = sheet.getLastColumn();
  var readCols = Math.min(numCols, Math.max(sheetCols, 15));

  var raw = sheet
    .getRange(PASIEN_START_ROW, 1, numDataRows, readCols)
    .getValues();
  var result = [];

  for (var i = 0; i < raw.length; i++) {
    var r = raw[i];
    // Skip baris yang benar-benar kosong (tidak ada No DAN tidak ada Nama Owner)
    var noVal = String(r[0] || "").trim();
    var ownerVal = String(r[2] || "").trim();
    if (!noVal && !ownerVal) continue;

    result.push({
      no: r[0],
      ts:
        r[1] instanceof Date
          ? Utilities.formatDate(
              r[1],
              Session.getScriptTimeZone(),
              "dd/MM/yyyy HH:mm",
            )
          : String(r[1] || ""),
      namaOwner: String(r[2] || ""),
      noHp: String(r[3] || ""),
      namaKucing: String(r[4] || ""),
      umur: String(r[5] || ""),
      bb: String(r[6] || ""),
      suhu: String(r[7] || ""),
      keluhan: String(r[8] || ""),
      diagnosa: String(r[9] || ""),
      treatment: String(r[10] || ""),
      biaya: parseFloat(r[11]) || 0,
      metodePembayaran: String(r[12] || ""),
      buktiUrl: String(r[13] || ""),
      statusPembayaran: String(r[14] || "Belum Bayar"),
      jenisPengobatan: String(r[15] || ""),
      visitRumah: String(r[16] || ""),
      detailRawatJalan: String(r[17] || "[]"),
      riwayatBayar: String(r[18] || "[]"),
      riwayatVaksin: String(r[19] || "[]"),
      riwayatObatCacing: String(r[20] || "[]"),
      rowNumber: PASIEN_START_ROW + i,
    });
  }

  // Urutkan dari No terbesar (paling baru)
  result.sort(function (a, b) {
    return (Number(b.no) || 0) - (Number(a.no) || 0);
  });
=======
  
  // Tidak ada data (hanya header atau kosong)
  if (lastRow < PASIEN_START_ROW) return [];
  
  var numDataRows = lastRow - PASIEN_START_ROW + 1;
  var numCols     = PASIEN_HEADERS.length; // Selalu baca 21 kolom
  
  // Pastikan sheet punya cukup kolom (bisa terjadi kalau data lama hanya 15 kolom)
  var sheetCols = sheet.getLastColumn();
  var readCols  = Math.min(numCols, Math.max(sheetCols, 15));
  
  var raw = sheet.getRange(PASIEN_START_ROW, 1, numDataRows, readCols).getValues();
  var result = [];
  
  for (var i = 0; i < raw.length; i++) {
    var r = raw[i];
    // Skip baris yang benar-benar kosong (tidak ada No DAN tidak ada Nama Owner)
    var noVal    = String(r[0] || "").trim();
    var ownerVal = String(r[2] || "").trim();
    if (!noVal && !ownerVal) continue;
    
    result.push({
      no:               r[0],
      ts:               r[1] instanceof Date
                          ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm")
                          : String(r[1] || ""),
      namaOwner:        String(r[2]  || ""),
      noHp:             String(r[3]  || ""),
      namaKucing:       String(r[4]  || ""),
      umur:             String(r[5]  || ""),
      bb:               String(r[6]  || ""),
      suhu:             String(r[7]  || ""),
      keluhan:          String(r[8]  || ""),
      diagnosa:         String(r[9]  || ""),
      treatment:        String(r[10] || ""),
      biaya:            parseFloat(r[11]) || 0,
      metodePembayaran: String(r[12] || ""),
      buktiUrl:         String(r[13] || ""),
      statusPembayaran: String(r[14] || "Belum Bayar"),
      jenisPengobatan:  String(r[15] || ""),
      visitRumah:       String(r[16] || ""),
      detailRawatJalan: String(r[17] || "[]"),
      riwayatBayar:     String(r[18] || "[]"),
      riwayatVaksin:    String(r[19] || "[]"),
      riwayatObatCacing:String(r[20] || "[]"),
      rowNumber:        PASIEN_START_ROW + i,
    });
  }
  
  // Urutkan dari No terbesar (paling baru)
  result.sort(function (a, b) { return (Number(b.no) || 0) - (Number(a.no) || 0); });
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
  return result;
}

/**
 * Simpan data pasien baru ke spreadsheet.
 */
function processPasienForm(f) {
  var sheet   = getPasienSheet_();
  var lastRow = sheet.getLastRow();
<<<<<<< HEAD

=======
  
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
  // Cari nomor urut terbesar
  var noUrut = 1;
  if (lastRow >= PASIEN_START_ROW) {
    var nos = sheet.getRange(PASIEN_START_ROW, 1, lastRow - PASIEN_START_ROW + 1, 1).getValues();
    for (var i = 0; i < nos.length; i++) {
      var n = parseInt(nos[i][0], 10);
      if (!isNaN(n) && n >= noUrut) noUrut = n + 1;
    }
  }
<<<<<<< HEAD

  // Baris tujuan — minimal PASIEN_START_ROW agar tidak pernah menimpa header
  var targetRow = Math.max(lastRow + 1, PASIEN_START_ROW);

  sheet
    .getRange(targetRow, 1, 1, PASIEN_HEADERS.length)
    .setValues([
      [
        noUrut,
        new Date(),
        String(f.namaOwner || "").trim(),
        String(f.noHp || "").trim(),
        String(f.namaKucing || "").trim(),
        String(f.umur || "").trim(),
        String(f.bb || "").trim(),
        String(f.suhu || "").trim(),
        String(f.keluhan || "").trim(),
        String(f.diagnosa || "").trim(),
        String(f.treatment || "").trim(),
        parseFloat(f.biaya) || 0,
        String(f.metodePembayaran || "-").trim(),
        String(f.buktiUrl || "").trim(),
        String(f.statusPembayaran || "Belum Bayar").trim(),
        String(f.jenisPengobatan || "").trim(),
        String(f.visitRumah || "").trim(),
        String(f.detailRawatJalan || "[]").trim(),
        String(f.riwayatBayar || "[]").trim(),
        String(f.riwayatVaksin || "[]").trim(),
        String(f.riwayatObatCacing || "[]").trim(),
      ],
    ]);

=======
  
  // Baris tujuan — minimal PASIEN_START_ROW agar tidak pernah menimpa header
  var targetRow = Math.max(lastRow + 1, PASIEN_START_ROW);
  
  sheet.getRange(targetRow, 1, 1, PASIEN_HEADERS.length).setValues([[
    noUrut,
    new Date(),
    String(f.namaOwner           || "").trim(),
    String(f.noHp                || "").trim(),
    String(f.namaKucing          || "").trim(),
    String(f.umur                || "").trim(),
    String(f.bb                  || "").trim(),
    String(f.suhu                || "").trim(),
    String(f.keluhan             || "").trim(),
    String(f.diagnosa            || "").trim(),
    String(f.treatment           || "").trim(),
    parseFloat(f.biaya)          || 0,
    String(f.metodePembayaran    || "-").trim(),
    String(f.buktiUrl            || "").trim(),
    String(f.statusPembayaran    || "Belum Bayar").trim(),
    String(f.jenisPengobatan     || "").trim(),
    String(f.visitRumah          || "").trim(),
    String(f.detailRawatJalan    || "[]").trim(),
    String(f.riwayatBayar        || "[]").trim(),
    String(f.riwayatVaksin       || "[]").trim(),
    String(f.riwayatObatCacing   || "[]").trim(),
  ]]);
  
>>>>>>> ced720ed8d62722166085aa8c8c390ff59839a21
  return { ok: true, no: noUrut, sheet: PASIEN_SHEET_NAME, row: targetRow };
}


// ── EDIT PASIEN ──────────────────────────────────────
function updatePasien(rowNumber, f) {
  var sheet = getPasienSheet_();
  rowNumber = parseInt(rowNumber);
  if (
    isNaN(rowNumber) ||
    rowNumber < PASIEN_START_ROW ||
    rowNumber > sheet.getLastRow()
  ) {
    throw new Error(
      "Baris data pasien tidak valid, mungkin sudah berubah. Silakan refresh dan coba lagi.",
    );
  }
  var existing = sheet.getRange(rowNumber, 1, 1, 21).getValues()[0];
  var buktiUrl =
    f.buktiUrl && f.buktiUrl.trim() ? f.buktiUrl.trim() : existing[13];
  sheet
    .getRange(rowNumber, 1, 1, 21)
    .setValues([
      [
        existing[0],
        existing[1],
        (f.namaOwner || "").trim(),
        (f.noHp || "").trim(),
        (f.namaKucing || "").trim(),
        (f.umur || "").trim(),
        (f.bb || "").trim(),
        (f.suhu || "").trim(),
        (f.keluhan || "").trim(),
        (f.diagnosa || "").trim(),
        (f.treatment || "").trim(),
        parseFloat(f.biaya) || 0,
        (f.metodePembayaran || "").trim(),
        buktiUrl,
        (f.statusPembayaran || "").trim(),
        (f.jenisPengobatan || "").trim(),
        (f.visitRumah || "").trim(),
        (f.detailRawatJalan || "[]").trim(),
        (f.riwayatBayar || "[]").trim(),
        (f.riwayatVaksin || "[]").trim(),
        (f.riwayatObatCacing || "[]").trim(),
      ],
    ]);
  return { ok: true, row: rowNumber };
}

// ── HAPUS PASIEN ─────────────────────────────────────
function deletePasien(rowNumber) {
  var sheet = getPasienSheet_();
  rowNumber = parseInt(rowNumber);
  if (
    isNaN(rowNumber) ||
    rowNumber < PASIEN_START_ROW ||
    rowNumber > sheet.getLastRow()
  ) {
    throw new Error(
      "Baris data pasien tidak valid, mungkin sudah berubah. Silakan refresh dan coba lagi.",
    );
  }
  sheet.deleteRow(rowNumber);
  return { ok: true };
}

function uploadFileToDrive(base64Data, filename) {
  try {
    var folderName = "Kinaila Vet Care - Bukti Pembayaran";
    var folders = DriveApp.getFoldersByName(folderName);
    var folder;

    if (folders.hasNext()) {
      folder = folders.next();
    } else {
      folder = DriveApp.createFolder(folderName);
    }

    var splitBase = base64Data.split(",");
    var type = splitBase[0].split(";")[0].replace("data:", "");
    var byteCharacters = Utilities.base64Decode(splitBase[1]);
    var blob = Utilities.newBlob(byteCharacters, type, filename);

    var file = folder.createFile(blob);
    // Set file agar bisa dilihat oleh siapa saja yang memiliki link (opsional, agar gampang preview)
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return { ok: true, url: file.getUrl() };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

// ================================================================
// FITUR KEUANGAN — PEMASUKAN & PENGELUARAN KLINIK
// ================================================================

var KEUANGAN_SHEET_NAME = "Data Keuangan";
var KEUANGAN_START_ROW = 2; // baris 1 = header
// Kolom: No, Timestamp, Tanggal, Jenis, Kategori, Keterangan, Jumlah, Metode, Bukti URL, Terkait Dok
var KCOL = {
  NO: 0,
  TS: 1,
  TANGGAL: 2,
  JENIS: 3,
  KATEGORI: 4,
  KET: 5,
  JUMLAH: 6,
  METODE: 7,
  BUKTI: 8,
  TERKAIT: 9,
};
var NUM_COLS_KEUANGAN = 10;
var TERKAIT_DOK_LIST = ["Umum", "Dok Ratri", "Dok Aila"];

var KATEGORI_PEMASUKAN = [
  "Pembayaran Pasien",
  "Penjualan Obat/Alat",
  "Donasi/Lainnya",
];
var KATEGORI_PENGELUARAN = [
  "Pembelian Stok Obat/Alat",
  "Operasional (Listrik/Air/Sewa)",
  "Gaji Karyawan",
  "Lainnya",
];

function getKeuanganSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(KEUANGAN_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(KEUANGAN_SHEET_NAME);
    sheet.appendRow([
      "No",
      "Timestamp",
      "Tanggal",
      "Jenis",
      "Kategori",
      "Keterangan",
      "Jumlah (Rp)",
      "Metode",
      "Bukti URL",
      "Terkait Dok",
    ]);
    sheet
      .getRange(1, 1, 1, NUM_COLS_KEUANGAN)
      .setFontWeight("bold")
      .setBackground("#EAF2EE");
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(6, 240);
  } else if (sheet.getRange(1, 10).getValue() === "") {
    // Sheet lama (dibuat sebelum kolom "Terkait Dok" ada) — tambahkan headernya saja, data lama tidak diubah.
    sheet
      .getRange(1, 10)
      .setValue("Terkait Dok")
      .setFontWeight("bold")
      .setBackground("#EAF2EE");
  }
  return sheet;
}

function nextNoKeuangan_(sheet) {
  var lastRow = sheet.getLastRow();
  var noUrut = 1;
  if (lastRow >= KEUANGAN_START_ROW) {
    sheet
      .getRange(KEUANGAN_START_ROW, 1, lastRow - KEUANGAN_START_ROW + 1, 1)
      .getValues()
      .forEach(function (r) {
        var n = parseInt(r[0]);
        if (!isNaN(n) && n >= noUrut) noUrut = n + 1;
      });
  }
  return noUrut;
}

// ── BACA SEMUA TRANSAKSI + TOTAL ─────────────────────
function getKeuanganData() {
  var sheet = getKeuanganSheet_();
  var lastRow = sheet.getLastRow();
  var list = [];
  var totalPemasukan = 0,
    totalPengeluaran = 0;

  if (lastRow >= KEUANGAN_START_ROW) {
    var rows = sheet
      .getRange(
        KEUANGAN_START_ROW,
        1,
        lastRow - KEUANGAN_START_ROW + 1,
        NUM_COLS_KEUANGAN,
      )
      .getValues();
    rows.forEach(function (r, i) {
      if (!r[KCOL.JENIS] || String(r[KCOL.JENIS]).trim() === "") return;
      var jumlah = parseFloat(r[KCOL.JUMLAH]) || 0;
      var jenis = String(r[KCOL.JENIS]).trim();
      if (jenis === "Pemasukan") totalPemasukan += jumlah;
      else totalPengeluaran += jumlah;
      list.push({
        row: KEUANGAN_START_ROW + i,
        no: r[KCOL.NO],
        ts:
          r[KCOL.TS] instanceof Date
            ? Utilities.formatDate(
                r[KCOL.TS],
                Session.getScriptTimeZone(),
                "dd/MM/yy HH:mm",
              )
            : r[KCOL.TS],
        tanggal:
          r[KCOL.TANGGAL] instanceof Date
            ? Utilities.formatDate(
                r[KCOL.TANGGAL],
                Session.getScriptTimeZone(),
                "yyyy-MM-dd",
              )
            : r[KCOL.TANGGAL],
        jenis: jenis,
        kategori: r[KCOL.KATEGORI],
        keterangan: r[KCOL.KET],
        jumlah: jumlah,
        metode: r[KCOL.METODE],
        buktiUrl: r[KCOL.BUKTI],
        terkaitDok: r[KCOL.TERKAIT] || "Umum",
      });
    });
  }
  list.sort(function (a, b) {
    return (b.tanggal || "").localeCompare(a.tanggal || "") || b.no - a.no;
  });
  return {
    list: list,
    totalPemasukan: totalPemasukan,
    totalPengeluaran: totalPengeluaran,
  };
}

// ── TAMBAH TRANSAKSI ──────────────────────────────────
function processKeuanganForm(f) {
  var sheet = getKeuanganSheet_();
  var noUrut = nextNoKeuangan_(sheet);
  var jumlah = parseFloat(f.jumlah) || 0;
  var tanggal = f.tanggal ? new Date(f.tanggal) : new Date();
  var row = sheet.getLastRow() + 1;
  sheet
    .getRange(row, 1, 1, NUM_COLS_KEUANGAN)
    .setValues([
      [
        noUrut,
        new Date(),
        tanggal,
        (f.jenis || "").trim(),
        (f.kategori || "").trim(),
        (f.keterangan || "").trim(),
        jumlah,
        (f.metode || "").trim(),
        (f.buktiUrl || "").trim(),
        (f.terkaitDok || "Umum").trim(),
      ],
    ]);
  return { ok: true, no: noUrut, row: row };
}

// ── EDIT TRANSAKSI ────────────────────────────────────
function updateKeuangan(rowNumber, f) {
  var sheet = getKeuanganSheet_();
  rowNumber = parseInt(rowNumber);
  if (
    isNaN(rowNumber) ||
    rowNumber < KEUANGAN_START_ROW ||
    rowNumber > sheet.getLastRow()
  ) {
    throw new Error(
      "Baris data tidak valid, mungkin sudah berubah. Silakan refresh dan coba lagi.",
    );
  }
  var existing = sheet
    .getRange(rowNumber, 1, 1, NUM_COLS_KEUANGAN)
    .getValues()[0];
  var jumlah = parseFloat(f.jumlah) || 0;
  var tanggal = f.tanggal ? new Date(f.tanggal) : existing[KCOL.TANGGAL];
  var buktiUrl =
    f.buktiUrl && f.buktiUrl.trim() ? f.buktiUrl.trim() : existing[KCOL.BUKTI];
  var terkaitDok =
    (f.terkaitDok || "").trim() || existing[KCOL.TERKAIT] || "Umum";
  sheet
    .getRange(rowNumber, 1, 1, NUM_COLS_KEUANGAN)
    .setValues([
      [
        existing[KCOL.NO],
        existing[KCOL.TS],
        tanggal,
        (f.jenis || "").trim(),
        (f.kategori || "").trim(),
        (f.keterangan || "").trim(),
        jumlah,
        (f.metode || "").trim(),
        buktiUrl,
        terkaitDok,
      ],
    ]);
  return { ok: true, row: rowNumber };
}

// ── HAPUS TRANSAKSI ───────────────────────────────────
function deleteKeuangan(rowNumber) {
  var sheet = getKeuanganSheet_();
  rowNumber = parseInt(rowNumber);
  if (
    isNaN(rowNumber) ||
    rowNumber < KEUANGAN_START_ROW ||
    rowNumber > sheet.getLastRow()
  ) {
    throw new Error(
      "Baris data tidak valid, mungkin sudah berubah. Silakan refresh dan coba lagi.",
    );
  }
  sheet.deleteRow(rowNumber);
  return { ok: true };
}

// ── REKAP RINGKAS UNTUK HALAMAN DEPAN (NERACA SEDERHANA) ──
function getRekapUmum() {
  var barang = getDashboardData();
  var pasien = getPasienData();
  var keuangan = getKeuanganData();
  var pemasukanPasienLunas = 0;
  pasien.forEach(function (p) {
    if (String(p.statusPembayaran).trim() === "Lunas")
      pemasukanPasienLunas += parseFloat(p.biaya) || 0;
  });
  var totalPemasukan = keuangan.totalPemasukan + pemasukanPasienLunas;
  var totalPengeluaran = keuangan.totalPengeluaran;
  return {
    totalPasien: pasien.length,
    totalBarang: barang.total.items,
    nilaiStok: barang.total.harga,
    pemasukanPasien: pemasukanPasienLunas,
    pemasukanKeuangan: keuangan.totalPemasukan,
    totalPemasukan: totalPemasukan,
    totalPengeluaran: totalPengeluaran,
    saldo: totalPemasukan - totalPengeluaran,
  };
}
