var SHEET_NAME = "Paylater";
var NUM_COLS = 6;

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var action = e && e.parameter && e.parameter.action ? String(e.parameter.action) : '';
  if (action === 'init' || action === 'getTransactions') {
    try {
      return jsonOut_({
        ok: true,
        data: getTransactions(),
        config: getAppConfig()
      });
    } catch (err) {
      return jsonOut_({ ok: false, error: err && err.message ? err.message : 'Gagal memuat data.' });
    }
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle("Merlin Paylater's")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    var body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    var action = body.action || '';
    if (action === 'simpan') {
      var res = simpanTransaksi(body.data);
      return jsonOut_({ ok: true, status: res.status, data: res.data });
    }
    if (action === 'edit') {
      var resEdit = editTransaksi(body.id, body.data);
      return jsonOut_({ ok: true, status: resEdit.status, data: resEdit.data });
    }
    if (action === 'hapus') {
      var resDel = hapusTransaksiSatu(body.id);
      return jsonOut_({ ok: true, status: resDel.status, data: resDel.data });
    }
    if (action === 'clear') {
      var resClr = clearSemuaTransaksi();
      return jsonOut_({ ok: true, status: resClr.status, data: resClr.data });
    }
    if (action === 'saveConfig') {
      var cfg = saveAppConfig(body.config);
      return jsonOut_({ ok: true, config: cfg });
    }
    return jsonOut_({ ok: false, error: 'Aksi tidak dikenal.' });
  } catch (err) {
    return jsonOut_({ ok: false, error: err && err.message ? err.message : 'Terjadi kesalahan server.' });
  }
}

function getSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  // Skrip standalone: set Script Property SPREADSHEET_ID dengan ID spreadsheet.
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error("Spreadsheet tidak ditemukan. Set Script Property SPREADSHEET_ID.");
  return SpreadsheetApp.openById(id);
}

function getSheet() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(["ID", "Tanggal", "Keterangan", "Tipe", "Nominal", "Waktu Buat"]);
    sheet.getRange(1, 1, 1, NUM_COLS).setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    // Kolom tanggal disimpan sebagai teks agar tidak berubah jadi Date / bergeser zona waktu
    sheet.getRange("B:B").setNumberFormat("@");
  }
  return sheet;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function formatDate_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return v ? String(v) : '';
}

function readAll_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, NUM_COLS).getValues();
  var result = [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    if (!r[0]) continue;
    result.push({
      id: String(r[0]),
      tanggal: formatDate_(r[1]),
      keterangan: r[2] ? String(r[2]) : '',
      tipe: r[3] ? String(r[3]) : '',
      nominal: Number(r[4]) || 0,
      createdAt: r[5] ? String(r[5]) : ''
    });
  }
  return result.reverse();
}

function validate_(d) {
  if (!d || !/^\d{4}-\d{2}-\d{2}$/.test(String(d.tanggal))) throw new Error("Tanggal tidak valid.");
  if (d.tipe !== 'DEBIT' && d.tipe !== 'KREDIT') throw new Error("Tipe tidak valid.");
  var nominal = Number(d.nominal);
  if (!isFinite(nominal) || nominal <= 0) throw new Error("Nominal tidak valid.");
  var ket = String(d.keterangan || '').trim().slice(0, 200);
  if (!ket) throw new Error("Keterangan wajib diisi.");
  // Cegah formula injection di Sheets
  if (/^[=+\-@]/.test(ket)) ket = "'" + ket;
  return { tanggal: String(d.tanggal), keterangan: ket, tipe: d.tipe, nominal: nominal };
}

function simpanTransaksi(data) {
  var v = validate_(data);
  var id = String(data.id || ('TX-' + new Date().getTime()));
  return withLock_(function () {
    var sheet = getSheet();
    // Idempotent: abaikan jika ID sudah ada (double-submit / retry)
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === id) return { status: "duplicate", data: readAll_(sheet) };
      }
    }
    var row = lastRow + 1;
    sheet.getRange(row, 2).setNumberFormat("@");
    sheet.getRange(row, 1, 1, NUM_COLS).setValues([[
      id, v.tanggal, v.keterangan, v.tipe, v.nominal, String(data.createdAt || new Date().toISOString())
    ]]);
    return { status: "success", data: readAll_(sheet) };
  });
}

function getTransactions() {
  return readAll_(getSheet());
}

function hapusTransaksiSatu(id) {
  return withLock_(function () {
    var sheet = getSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === String(id)) {
          sheet.deleteRow(i + 2);
          return { status: "deleted", data: readAll_(sheet) };
        }
      }
    }
    return { status: "not_found", data: readAll_(sheet) };
  });
}

function clearSemuaTransaksi() {
  return withLock_(function () {
    var sheet = getSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, NUM_COLS).clearContent();
    }
    return { status: "cleared", data: [] };
  });
}

function editTransaksi(id, data) {
  var v = validate_(data);
  return withLock_(function () {
    var sheet = getSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === String(id)) {
          var row = i + 2;
          sheet.getRange(row, 2).setNumberFormat("@");
          sheet.getRange(row, 2, 1, 4).setValues([[v.tanggal, v.keterangan, v.tipe, v.nominal]]);
          return { status: "edited", data: readAll_(sheet) };
        }
      }
    }
    return { status: "not_found", data: readAll_(sheet) };
  });
}

function getAppConfig() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty('MERLIN_CONFIG');
    return raw ? JSON.parse(raw) : {};
  } catch (e) {
    return {};
  }
}

function saveAppConfig(cfg) {
  if (!cfg || typeof cfg !== 'object') throw new Error("Konfigurasi tidak valid.");
  var clean = {
    limit: Math.max(0, Number(cfg.limit) || 0),
    dueDay: Math.min(31, Math.max(0, Math.round(Number(cfg.dueDay) || 0)))
  };
  PropertiesService.getScriptProperties().setProperty('MERLIN_CONFIG', JSON.stringify(clean));
  return clean;
}
