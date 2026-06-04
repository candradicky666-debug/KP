// ============================================================
// GOOGLE APPS SCRIPT - Ngampas Kerupuk Sales App
// Paste kode ini ke Extensions - Apps Script di Google Sheets
// ============================================================

var SPREADSHEET_ID = '1XD3LVPWFX9pt_ZiXZRMy738ONRunD2iDYzZw5g5tySA';

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var action = data.action;
    if (action === 'save' || action === 'saveHistory') {
      return simpanPenjualan(data);
    }
    return jsonResp({ success: false, error: 'Action tidak dikenal' });
  } catch (err) {
    return jsonResp({ success: false, error: err.message });
  }
}

function doGet(e) {
  return jsonResp({ success: true, message: 'API aktif' });
}

function simpanPenjualan(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var now = new Date();
  var trxId = data.transactionId || data.id || '';
  var tabName = trxId ? trxId : Utilities.formatDate(now, 'Asia/Jakarta', 'dd-MM-yyyy');

  var sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    buatTemplate(sheet);
  }

  var rowsCalc = data.rowsCalc || [];
  var rowsRaw = data.rows || [];
  var hargaDefault = parseInt(data.harga) || 8000;
  var namaSales = data.nama || '';
  var tanggal = data.tgl || Utilities.formatDate(now, 'Asia/Jakarta', 'dd-MM-yyyy');
  var stokDibawa = parseInt(data.stok) || 0;
  var waktu = Utilities.formatDate(now, 'Asia/Jakarta', 'HH:mm:ss');

  var dataRows = rowsCalc.length > 0 ? rowsCalc : rowsRaw;

  var totKeluar = 0;
  var totBS = 0;
  var totTerjual = 0;
  var totTotal = 0;
  var totTransfer = 0;
  var hasilRows = [];

  for (var i = 0; i < dataRows.length; i++) {
    var r = dataRows[i];
    var keluar = parseInt(r.keluar) || 0;
    var bs = parseInt(r.bs) || 0;
    var terjual = (r.terjual !== undefined) ? parseInt(r.terjual) : Math.max(0, keluar - bs);
    var harga = (r.hargaRow !== undefined) ? parseInt(r.hargaRow) : hargaDefault;
    var total = (r.totalRow !== undefined) ? parseInt(r.totalRow) : (terjual * harga);
    var note = r.note || '';

    totKeluar += keluar;
    totBS += bs;
    totTerjual += terjual;
    totTotal += total;
    if (/tf/i.test(note)) {
      totTransfer += total;
    }

    hasilRows.push([
      tanggal,
      trxId,
      i + 1,
      r.toko || '',
      keluar,
      bs,
      terjual,
      formatRupiahScript(harga),
      formatRupiahScript(total),
      r.note || '',
      r.waktu || waktu
    ]);
  }

  var stokSisa = Math.max(0, stokDibawa - totKeluar);
  var bensin = parseRp(data.bensin);
  var parkir = parseRp(data.parkir);
  var biayaLain = parseRp(data.lain);
  var totalBiaya = bensin + parkir + biayaLain;
  var hasil = (totTotal - totTransfer) - totalBiaya;

  var lastRow = Math.max(sheet.getLastRow(), 6);
  if (lastRow >= 6) {
    var rangeToClear = sheet.getRange(6, 2, lastRow - 5, 11);
    rangeToClear.clearContent();
    rangeToClear.setBackground(null);
    rangeToClear.setBorder(false, false, false, false, false, false);
  }
  sheet.getRange('N13:N24').clearContent();
  sheet.getRange('N13:N24').setBorder(false, false, false, false, false, false);

  sheet.getRange('B3').setValue(namaSales);
  sheet.getRange('B2').clearContent();
  sheet.getRange('M3').clearContent();

  if (hasilRows.length > 0) {
    var detailRange = sheet.getRange(5, 2, hasilRows.length + 1, 11);
    detailRange.setValues([['Tanggal', 'ID Transaksi', 'No', 'Nama Toko', 'Keluar', 'BS', 'Terjual', 'Harga', 'Total', 'Catatan', 'Waktu Simpan']].concat(hasilRows));
    detailRange.setBorder(true, true, true, true, true, true);

    // Highlight the entire row (Column B to L, width 11) with yellow color when price is Rp 7.000
    var rowRange = sheet.getRange(6, 2, hasilRows.length, 11);
    var backgroundColors = [];
    var textColors = [];
    for (var k = 0; k < hasilRows.length; k++) {
      var rowHarga = hasilRows[k][7];
      var rowBgs = [];
      var rowFgs = [];
      var isSevenThousand = (rowHarga === 'Rp 7.000' || rowHarga === 7000);
      for (var colIdx = 0; colIdx < 11; colIdx++) {
        rowBgs.push(isSevenThousand ? '#ffff00' : null);
        rowFgs.push('#000000');
      }
      backgroundColors.push(rowBgs);
      textColors.push(rowFgs);
    }
    rowRange.setBackgrounds(backgroundColors);
    rowRange.setFontColors(textColors);
  }

  var summaryRange = sheet.getRange(13, 13, 12, 2);
  summaryRange.setBorder(true, true, true, true, true, true);

  sheet.getRange('N13:N24').setValues([
    [stokDibawa],
    [totKeluar],
    [stokSisa],
    [totBS],
    [totTerjual],
    [formatRupiahScript(hargaDefault)],
    [formatRupiahScript(totTotal)],
    [formatRupiahScript(totTransfer)],
    [formatRupiahScript(bensin)],
    [formatRupiahScript(parkir)],
    [formatRupiahScript(biayaLain)],
    [formatRupiahScript(hasil)]
  ]);

  return jsonResp({
    success: true,
    message: 'Tersimpan ke tab: ' + tabName
  });
}

function buatTemplate(sheet) {
  sheet.getRange('B5:L5').setValues([[
    'Tanggal', 'ID Transaksi', 'No', 'Nama Toko',
    'Keluar', 'BS', 'Terjual', 'Harga', 'Total', 'Catatan', 'Waktu Simpan'
  ]]);

  var headerRange = sheet.getRange('B5:L5');
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#1769e0');
  headerRange.setFontColor('#ffffff');
  headerRange.setHorizontalAlignment('center');

  sheet.getRange('M13:M24').setValues([
    ['Stok Dibawa'],
    ['Stok Keluar'],
    ['Stok Sisa'],
    ['BS'],
    ['Terjual'],
    ['Harga Satuan'],
    ['Hasil Kotor'],
    ['Pembayaran Transfer'],
    ['Biaya Bensin'],
    ['Biaya Parkir'],
    ['Biaya Lainnya'],
    ['Hasil Bersih']
  ]);
  sheet.getRange('M13:M24').setFontWeight('bold');

  sheet.setColumnWidth(1, 30);
  sheet.setColumnWidth(2, 100);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 40);
  sheet.setColumnWidth(5, 140);
  sheet.setColumnWidth(6, 60);
  sheet.setColumnWidth(7, 50);
  sheet.setColumnWidth(8, 60);
  sheet.setColumnWidth(9, 80);
  sheet.setColumnWidth(10, 90);
  sheet.setColumnWidth(11, 120);
  sheet.setColumnWidth(12, 100);
  sheet.setColumnWidth(13, 150);
  sheet.setColumnWidth(14, 120);
}

function parseRp(val) {
  if (!val) return 0;
  return parseInt(String(val).replace(/[^\d]/g, '')) || 0;
}

function jsonResp(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatRupiahScript(val) {
  var num = parseInt(val) || 0;
  var isNeg = num < 0;
  num = Math.abs(num);
  var str = num.toString();
  var formatted = '';
  while (str.length > 3) {
    formatted = '.' + str.slice(-3) + formatted;
    str = str.slice(0, -3);
  }
  formatted = str + formatted;
  return (isNeg ? '-Rp ' : 'Rp ') + formatted;
}
