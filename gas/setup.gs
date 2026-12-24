/**
 * setup.gs — Container-Bound Setup untuk Rekon Kasda
 * Semua database, konfigurasi, dan hasil BA tersimpan di Spreadsheet yang SAMA
 * (melalui menu Ekstensi -> Apps Script).
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Rekon Kasda')
    .addItem('Cek & Inisialisasi Database Sheet', 'menuSetupDatabase')
    .addSeparator()
    .addItem('Info URL Web App', 'menuInfoWebApp')
    .addToUi();
}

function menuSetupDatabase() {
  const res = setupDatabase();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuInfoWebApp() {
  const url = ScriptApp.getService().getUrl();
  const msg = url
    ? 'Web App aktif di:\n' + url + '\n\nJika belum muncul versi terbaru, lakukan Deploy -> Kelola deployment -> Edit -> Versi baru.'
    : 'Aplikasi belum di-deploy sebagai Web App.\nKlik Deploy -> Deployment baru -> Jenis: Aplikasi web -> Akses: Siapa saja / Organisasi Anda.';
  SpreadsheetApp.getUi().alert(msg);
}

/**
 * Memastikan sheet pendukung tersedia di Spreadsheet aktif yang SAMA.
 * Tidak membuat file Spreadsheet baru.
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Pastikan 6 sheet sumber + Pejabat penntd tersedia (jika spreadsheet masih kosong, dibuatkan otomatis beserta headernya)
  const createdSheets = [];
  const ensureSource = (name, headers, headerRowIdx) => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      if (headers && headers.length) {
        sh.getRange(headerRowIdx, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
        sh.setFrozenRows(headerRowIdx);
      }
      createdSheets.push(name);
    }
    return sh;
  };

  ensureSource('BUKU PEMBANTU KASDA', ['Tanggal', 'Bulan', 'Uraian', 'Ref', 'No. Bukti/ Dok. Sumber', 'SKPD', 'Debit', 'Kredit', 'Saldo'], 9);
  const bankHeaders = ['No.', '', 'Tgl. Transaksi', 'Time Stamp', 'No. Arsip', 'Kode TX', 'Keterangan', 'Mutasi Debet', 'Mutasi Kredit', 'Saldo', 'D/K', 'UserId', 'Cab Lok', 'Rekening'];
  ensureSource('RKUD', bankHeaders, 5);
  ensureSource('OTSUS UMUM', bankHeaders, 5);
  ensureSource('OTSUS KHUSUS', bankHeaders, 5);
  ensureSource('DTI', bankHeaders, 5);
  ensureSource('DBH MIGAS OTSUS', bankHeaders, 5);
  ensureSource('Pejabat penntd', ['Jabatan / Keterangan', 'Nilai'], 1);

  // Sheet pendukung di file Spreadsheet yang sama
  getOrCreateSheet_(ss, 'REKON_CONFIG', ['Key', 'Value']);
  getOrCreateSheet_(ss, 'REKON_SELISIH_MANUAL', ['PeriodKey', 'Id', 'Section', 'Tanggal', 'Keterangan', 'RKUD', 'Kasda']);
  getOrCreateSheet_(ss, 'REKON_PB_EXCLUDED', ['TxId']);

  const extra = createdSheets.length
    ? '\n\nSheet baru yang otomatis dibuat:\n- ' + createdSheets.join('\n- ') + '\n(Silakan isi/impor data transaksi ke sheet tersebut, atau gunakan File -> Impor dari Excel.)'
    : '';

  return {
    success: true,
    spreadsheetName: ss.getName(),
    spreadsheetId: ss.getId(),
    message: 'Database siap di Spreadsheet "' + ss.getName() + '"!' + extra
  };
}

function getOrCreateSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}
