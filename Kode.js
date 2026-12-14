function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle("Merlin Paylater's")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Paylater");
  if (!sheet) {
    sheet = ss.insertSheet("Paylater");
    sheet.appendRow(["ID", "Tanggal", "Keterangan", "Tipe", "Nominal", "Waktu Buat"]);
    sheet.getRange("A1:F1").setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
  }
  return sheet;
}

function simpanTransaksi(data) {
  try {
    var sheet = getSheet();
    sheet.appendRow([
      data.id,
      data.tanggal,
      data.keterangan,
      data.tipe,
      data.nominal,
      data.createdAt
    ]);
    return { status: "success" };
  } catch (e) {
    throw new Error("Gagal menyimpan data.");
  }
}

function getTransactions() {
  try {
    var sheet = getSheet();
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];

    var result = [];
    for (var i = 1; i < data.length; i++) {
      var rawDate = data[i][1];
      var dateStr = rawDate;

      if (rawDate instanceof Date) {
        var yyyy = rawDate.getFullYear();
        var mm = String(rawDate.getMonth() + 1).padStart(2, '0');
        var dd = String(rawDate.getDate()).padStart(2, '0');
        dateStr = yyyy + '-' + mm + '-' + dd;
      }

      result.push({
        id: data[i][0] ? data[i][0].toString() : '',
        tanggal: dateStr ? dateStr.toString() : '',
        keterangan: data[i][2] ? data[i][2].toString() : '',
        tipe: data[i][3] ? data[i][3].toString() : '',
        nominal: Number(data[i][4]) || 0,
        createdAt: data[i][5] ? data[i][5].toString() : ''
      });
    }
    return result.reverse(); 
  } catch (e) {
    throw new Error("Gagal memuat data.");
  }
}

function hapusTransaksiSatu(id) {
  try {
    var sheet = getSheet();
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { status: "deleted" };
      }
    }
    return { status: "not_found" };
  } catch (e) {
    throw new Error("Gagal menghapus baris.");
  }
}

function clearSemuaTransaksi() {
  try {
    var sheet = getSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
    }
    return { status: "cleared" };
  } catch(e) {
    throw new Error("Gagal menghapus semua riwayat.");
  }
}