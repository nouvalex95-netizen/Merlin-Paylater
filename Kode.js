var SHEET_NAME = "Paylater";
var ARCHIVE_SHEET_NAME = "Arsip";
var NUM_COLS = 6;

function hashPin_(pin) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'merlin_v1:' + String(pin || ''));
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function hasPin_() {
  return !!PropertiesService.getScriptProperties().getProperty('MERLIN_PIN_HASH');
}

function verifyPin_(pin) {
  var stored = PropertiesService.getScriptProperties().getProperty('MERLIN_PIN_HASH');
  if (!stored) return true;
  if (!pin) return false;
  return hashPin_(pin) === stored;
}

function setPin(oldPin, newPin) {
  if (hasPin_() && !verifyPin_(oldPin)) {
    throw new Error("PIN lama salah.");
  }
  var cleanNew = String(newPin || '').trim();
  if (!cleanNew) {
    PropertiesService.getScriptProperties().deleteProperty('MERLIN_PIN_HASH');
    return { pinEnabled: false };
  }
  if (!/^\d{4,6}$/.test(cleanNew)) {
    throw new Error("PIN harus 4 sampai 6 angka.");
  }
  PropertiesService.getScriptProperties().setProperty('MERLIN_PIN_HASH', hashPin_(cleanNew));
  return { pinEnabled: true };
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var action = e && e.parameter && e.parameter.action ? String(e.parameter.action) : '';
  if (action === 'init' || action === 'getTransactions') {
    try {
      var pin = e && e.parameter && e.parameter.pin ? String(e.parameter.pin) : '';
      if (!verifyPin_(pin)) {
        return jsonOut_({ ok: false, authRequired: true, pinEnabled: true, error: 'PIN diperlukan atau salah.' });
      }
      return jsonOut_({
        ok: true,
        data: getTransactions(),
        config: getAppConfig(),
        pinEnabled: hasPin_()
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
    if (action === 'setPin') {
      var resPin = setPin(body.oldPin || body.pin || '', body.newPin || '');
      return jsonOut_({ ok: true, pinEnabled: resPin.pinEnabled });
    }
    if (!verifyPin_(body.pin || '')) {
      return jsonOut_({ ok: false, authRequired: true, pinEnabled: true, error: 'PIN salah atau sesi terkunci.' });
    }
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
      return jsonOut_({ ok: true, status: resClr.status, archived: resClr.archived, data: resClr.data });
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

function getArchiveSheet_() {
  var ss = getSpreadsheet_();
  var sheet = ss.getSheetByName(ARCHIVE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(ARCHIVE_SHEET_NAME);
    sheet.appendRow(["ID", "Tanggal", "Keterangan", "Tipe", "Nominal", "Waktu Buat", "Diarsipkan Pada"]);
    sheet.getRange(1, 1, 1, NUM_COLS + 1).setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    sheet.getRange("B:B").setNumberFormat("@");
  }
  return sheet;
}

function clearSemuaTransaksi() {
  return withLock_(function () {
    var sheet = getSheet();
    var lastRow = sheet.getLastRow();
    var archivedCount = 0;
    if (lastRow > 1) {
      var values = sheet.getRange(2, 1, lastRow - 1, NUM_COLS).getValues();
      var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
      var toArchive = [];
      for (var i = 0; i < values.length; i++) {
        if (!values[i][0]) continue;
        toArchive.push([
          String(values[i][0]),
          formatDate_(values[i][1]),
          values[i][2] ? String(values[i][2]) : '',
          values[i][3] ? String(values[i][3]) : '',
          Number(values[i][4]) || 0,
          values[i][5] ? String(values[i][5]) : '',
          stamp
        ]);
      }
      if (toArchive.length > 0) {
        var arc = getArchiveSheet_();
        var startRow = arc.getLastRow() + 1;
        arc.getRange(startRow, 2, toArchive.length, 1).setNumberFormat("@");
        arc.getRange(startRow, 1, toArchive.length, NUM_COLS + 1).setValues(toArchive);
        archivedCount = toArchive.length;
      }
      sheet.getRange(2, 1, lastRow - 1, NUM_COLS).clearContent();
    }
    return { status: "cleared", archived: archivedCount, data: [] };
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
    var parsed = raw ? JSON.parse(raw) : {};
    parsed.pinEnabled = hasPin_();
    return parsed;
  } catch (e) {
    return { pinEnabled: hasPin_() };
  }
}

function saveAppConfig(cfg) {
  if (!cfg || typeof cfg !== 'object') throw new Error("Konfigurasi tidak valid.");
  var existing = getAppConfig();
  var clean = {
    limit: cfg.limit !== undefined ? Math.max(0, Number(cfg.limit) || 0) : (Number(existing.limit) || 0),
    dueDay: cfg.dueDay !== undefined ? Math.min(31, Math.max(0, Math.round(Number(cfg.dueDay) || 0))) : (Number(existing.dueDay) || 0)
  };
  if (Array.isArray(cfg.quickKet)) {
    clean.quickKet = cfg.quickKet
      .map(function (s) { return String(s || '').trim().slice(0, 60); })
      .filter(Boolean)
      .slice(0, 12);
  } else if (Array.isArray(existing.quickKet)) {
    clean.quickKet = existing.quickKet;
  }
  if (Array.isArray(cfg.quickNom)) {
    clean.quickNom = cfg.quickNom
      .map(function (n) { return Math.round(Number(n) || 0); })
      .filter(function (n) { return n > 0; })
      .slice(0, 10);
  } else if (Array.isArray(existing.quickNom)) {
    clean.quickNom = existing.quickNom;
  }
  PropertiesService.getScriptProperties().setProperty('MERLIN_CONFIG', JSON.stringify(clean));
  clean.pinEnabled = hasPin_();
  return clean;
}
