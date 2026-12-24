/**
 * Kode.gs — Backend Google Apps Script (Container-Bound)
 * Membaca & menyimpan seluruh data langsung ke Spreadsheet aktif yang sama.
 */

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'dataset') {
    return ContentService
      .createTextOutput(JSON.stringify(getActiveDataset()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const raw = HtmlService.createTemplateFromFile('Index').getRawContent();
  const html = raw
    .replace("<?!= include('Stylesheet'); ?>", include('Stylesheet'))
    .replace("<?!= include('JavaScript'); ?>", include('JavaScript'));
  return HtmlService.createHtmlOutput(html)
    .setTitle('Rekon Kasda — Kab. Teluk Wondama')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    let result = { success: false, message: 'Aksi tidak dikenal' };
    if (body.action === 'saveConfig') result = savePejabatConfig(body.data);
    else if (body.action === 'saveManual') result = saveManualSelisihMap(body.data);
    else if (body.action === 'savePbExcluded') result = savePbExcludedIds(body.data);
    else if (body.action === 'writeBA') result = writeBASheetToSpreadsheet(body.sheetName, body.rows);
    else if (body.action === 'importSheet') result = importSheetData(body.sheetName, body.rows, body.clearFirst);
    else if (body.action === 'appendBankScan') result = appendBankTransactions(body.sheetName, body.bankTag, body.rows);
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function include(filename) {
  return HtmlService.createTemplateFromFile(filename).getRawContent();
}

/**
 * Mengambil seluruh data transaksi dari Spreadsheet aktif dalam satu panggilan batch.
 */
function getActiveDataset() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const setupRes = setupDatabase();
    if (!setupRes.success) {
      return { success: false, message: setupRes.message };
    }

    const kasda = parseKasdaSheet_(ss.getSheetByName('BUKU PEMBANTU KASDA'));
    const bankDefs = [
      { key: 'RKUD', sheetName: 'RKUD', label: '3020106013783 - RKUD', code: '3020106013783' },
      { key: 'OTSUS_UMUM', sheetName: 'OTSUS UMUM', label: '3020106000052 - OTSUS UMUM', code: '3020106000052' },
      { key: 'OTSUS_KHUSUS', sheetName: 'OTSUS KHUSUS', label: '3020106000063 - OTSUS KHUSUS', code: '3020106000063' },
      { key: 'DTI', sheetName: 'DTI', label: '3020106000122 - DTI', code: '3020106000122' },
      { key: 'DBH_MIGAS', sheetName: 'DBH MIGAS OTSUS', label: '3020106000096 - DBH MIGAS', code: '3020106000096' }
    ];

    const banks = {};
    let minDate = kasda.transactions.length ? kasda.transactions[0].date : '2026-01-01';
    let maxDate = kasda.transactions.length ? kasda.transactions[kasda.transactions.length - 1].date : '2026-01-01';

    bankDefs.forEach(def => {
      const parsed = parseBankSheet_(ss.getSheetByName(def.sheetName), def);
      banks[def.key] = {
        key: def.key,
        sheetName: def.sheetName,
        label: def.label,
        code: def.code,
        saldoAwalTahun: parsed.saldoAwalTahun,
        transactions: parsed.transactions
      };
      parsed.transactions.forEach(t => {
        if (t.date < minDate) minDate = t.date;
        if (t.date > maxDate) maxDate = t.date;
      });
    });

    kasda.transactions.forEach(t => {
      if (t.date < minDate) minDate = t.date;
      if (t.date > maxDate) maxDate = t.date;
    });

    const year = parseInt(maxDate.slice(0, 4), 10) || 2026;
    const config = readConfigMap_(ss);
    const manualMap = readManualMap_(ss);
    const pbExcluded = readPbExcluded_(ss);

    return {
      success: true,
      spreadsheetName: ss.getName(),
      dataset: { year, minDate, maxDate, kasda, banks },
      pejabat: config,
      manualSelisihMap: manualMap,
      pbExcludedIds: pbExcluded
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function parseKasdaSheet_(sheet) {
  const rows = sheet.getDataRange().getValues();
  let hIdx = -1;
  for (let i = 0; i < Math.min(30, rows.length); i++) {
    const low = rows[i].map(c => String(c).trim().toLowerCase());
    if (low.indexOf('tanggal') !== -1 && low.indexOf('uraian') !== -1) {
      hIdx = i;
      break;
    }
  }
  if (hIdx === -1) throw new Error('Header BUKU PEMBANTU KASDA tidak ditemukan.');

  const hdr = rows[hIdx].map(c => String(c).trim().toLowerCase());
  const cTgl = hdr.indexOf('tanggal');
  const cUraian = hdr.indexOf('uraian');
  const cRef = hdr.indexOf('ref');
  const cBukti = hdr.findIndex(h => h.indexOf('bukti') !== -1);
  const cSkpd = hdr.indexOf('skpd');
  const cDebit = hdr.indexOf('debit');
  const cKredit = hdr.indexOf('kredit');
  const cSaldo = hdr.indexOf('saldo');

  let saldoAwalTahun = 0;
  const transactions = [];

  for (let i = hIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    const uraian = String(r[cUraian] || '').trim();
    const refVal = String(r[cRef] || '').trim();
    const tglStr = String(r[cTgl] || '').trim().toUpperCase();
    if (uraian.toLowerCase().indexOf('saldo awal') !== -1 || refVal.toLowerCase().indexOf('saldo awal') !== -1) {
      saldoAwalTahun = toNumGas_(r[cSaldo]) || toNumGas_(r[cDebit]);
      continue;
    }
    if (tglStr === 'JUMLAH' || uraian.toUpperCase() === 'JUMLAH') continue;
    const iso = toIsoDateGas_(r[cTgl]);
    if (!iso) continue;

    const debit = toNumGas_(r[cDebit]);
    const kredit = toNumGas_(r[cKredit]);
    if (debit === 0 && kredit === 0 && !uraian) continue;

    transactions.push({
      id: 'K-' + i,
      date: iso,
      uraian: uraian,
      ref: refVal,
      bukti: String(r[cBukti] || '').trim(),
      skpd: String(r[cSkpd] || '').trim(),
      penerimaan: debit,
      pengeluaran: kredit,
      saldo: toNumGas_(r[cSaldo])
    });
  }
  return { saldoAwalTahun, transactions };
}

function parseBankSheet_(sheet, def) {
  const rows = sheet.getDataRange().getValues();
  let hIdx = -1;
  for (let i = 0; i < Math.min(20, rows.length); i++) {
    const low = rows[i].map(c => String(c).trim().toLowerCase());
    if (low.some(c => c.indexOf('tgl. transaksi') !== -1 || c === 'tgl transaksi')) {
      hIdx = i;
      break;
    }
  }
  if (hIdx === -1) throw new Error('Header "Tgl. Transaksi" tidak ditemukan di sheet ' + def.sheetName);

  const hdr = rows[hIdx].map(c => String(c).trim().toLowerCase());
  const cTgl = hdr.findIndex(c => c.indexOf('tgl') !== -1);
  const cArsip = hdr.findIndex(c => c.indexOf('arsip') !== -1);
  const cKode = hdr.findIndex(c => c.indexOf('kode') !== -1);
  const cKet = hdr.findIndex(c => c.indexOf('keterangan') !== -1);
  const cDebet = hdr.findIndex(c => c.indexOf('debet') !== -1 || c.indexOf('debit') !== -1);
  const cKredit = hdr.findIndex(c => c.indexOf('kredit') !== -1);
  const cSaldo = hdr.findIndex(c => c.indexOf('saldo') !== -1);

  let saldoAwalTahun = 0;
  const transactions = [];

  for (let i = hIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    const rowText = r.slice(0, 6).map(x => String(x || '').toUpperCase()).join(' ');
    if (rowText.indexOf('SALDO AWAL') !== -1) {
      saldoAwalTahun = toNumGas_(r[cSaldo]);
      continue;
    }
    const iso = toIsoDateGas_(r[cTgl]);
    if (!iso) continue;

    const debet = toNumGas_(r[cDebet]);
    const kredit = toNumGas_(r[cKredit]);
    const ket = String(r[cKet] || '').trim();
    if (debet === 0 && kredit === 0 && !ket) continue;

    transactions.push({
      id: def.key + '-' + i,
      bankKey: def.key,
      bankLabel: def.label,
      date: iso,
      arsip: String(r[cArsip] || '').trim(),
      kodeTx: String(r[cKode] || '').trim(),
      keterangan: ket,
      pengeluaran: debet,
      penerimaan: kredit,
      saldo: toNumGas_(r[cSaldo])
    });
  }
  return { saldoAwalTahun, transactions };
}

function toNumGas_(v) {
  if (typeof v === 'number') return isFinite(v) ? Math.round(v * 100) / 100 : 0;
  if (typeof v === 'string') {
    const p = parseFloat(v.replace(/[^0-9.,-]/g, '').replace(/,/g, ''));
    return isFinite(p) ? Math.round(p * 100) / 100 : 0;
  }
  return 0;
}

function toIsoDateGas_(v) {
  if (!v) return null;
  if (typeof v === 'number' && v > 20000 && v < 90000) {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return d.toISOString().slice(0, 10);
  }
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(v).trim();
  const m1 = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m1) {
    return m1[3] + '-' + ('0' + m1[2]).slice(-2) + '-' + ('0' + m1[1]).slice(-2);
  }
  const m2 = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m2 ? m2[1] + '-' + m2[2] + '-' + m2[3] : null;
}

function readConfigMap_(ss) {
  const sh = ss.getSheetByName('REKON_CONFIG');
  if (!sh) return {};
  const vals = sh.getDataRange().getValues();
  const obj = {};
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0]) obj[String(vals[i][0])] = String(vals[i][1] || '');
  }
  return obj;
}

function savePejabatConfig(cfg) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = getOrCreateSheet_(ss, 'REKON_CONFIG', ['Key', 'Value']);
    sh.clearContents();
    const rows = [['Key', 'Value']];
    Object.keys(cfg || {}).forEach(k => rows.push([k, cfg[k] || '']));
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function readManualMap_(ss) {
  const sh = ss.getSheetByName('REKON_SELISIH_MANUAL');
  if (!sh) return {};
  const vals = sh.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < vals.length; i++) {
    const pKey = String(vals[i][0] || '');
    if (!pKey) continue;
    if (!map[pKey]) map[pKey] = [];
    map[pKey].push({
      id: String(vals[i][1]),
      section: String(vals[i][2]),
      date: toIsoDateGas_(vals[i][3]) || String(vals[i][3]),
      keterangan: String(vals[i][4]),
      rkud: toNumGas_(vals[i][5]),
      kasda: toNumGas_(vals[i][6]),
      source: 'manual'
    });
  }
  return map;
}

function saveManualSelisihMap(map) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = getOrCreateSheet_(ss, 'REKON_SELISIH_MANUAL', ['PeriodKey', 'Id', 'Section', 'Tanggal', 'Keterangan', 'RKUD', 'Kasda']);
    sh.clearContents();
    const rows = [['PeriodKey', 'Id', 'Section', 'Tanggal', 'Keterangan', 'RKUD', 'Kasda']];
    Object.keys(map || {}).forEach(pKey => {
      (map[pKey] || []).forEach(it => {
        rows.push([pKey, it.id, it.section, it.date, it.keterangan, it.rkud || 0, it.kasda || 0]);
      });
    });
    sh.getRange(1, 1, rows.length, 7).setValues(rows);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function readPbExcluded_(ss) {
  const sh = ss.getSheetByName('REKON_PB_EXCLUDED');
  if (!sh) return [];
  const vals = sh.getDataRange().getValues();
  const ids = [];
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0]) ids.push(String(vals[i][0]));
  }
  return ids;
}

function savePbExcludedIds(ids) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = getOrCreateSheet_(ss, 'REKON_PB_EXCLUDED', ['TxId']);
    sh.clearContents();
    const rows = [['TxId']];
    (ids || []).forEach(id => rows.push([id]));
    sh.getRange(1, 1, rows.length, 1).setValues(rows);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menulis/memperbarui sheet BA Rekon langsung di Spreadsheet aktif yang sama.
 */
function writeBASheetToSpreadsheet(sheetName, aoaRows) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cleanName = String(sheetName || 'BA REKON').slice(0, 99);
    let sh = ss.getSheetByName(cleanName);
    if (!sh) {
      sh = ss.insertSheet(cleanName);
    } else {
      sh.clear();
    }

    const maxCols = aoaRows.reduce((m, r) => Math.max(m, r.length), 10);
    const padded = aoaRows.map(r => {
      const row = r.slice();
      while (row.length < maxCols) row.push('');
      return row;
    });

    sh.getRange(1, 1, padded.length, maxCols).setValues(padded);
    sh.getRange(1, 1, 1, 10).merge().setFontWeight('bold').setFontSize(13).setHorizontalAlignment('center');
    if (maxCols >= 10) {
      sh.getRange(1, 8, padded.length, 3).setNumberFormat('#,##0.00;(#,##0.00);"-"');
    }
    sh.setColumnWidth(1, 35);
    sh.setColumnWidth(2, 45);
    sh.setColumnWidth(3, 110);
    sh.setColumnWidth(4, 340);
    sh.setColumnWidth(8, 150);
    sh.setColumnWidth(9, 165);
    sh.setColumnWidth(10, 140);

    return { success: true, sheetName: cleanName };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Mengimpor data baris dari file Excel (.xlsx) langsung ke sheet di Spreadsheet aktif yang sama.
 */
function importSheetData(sheetName, rows, clearFirst) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(sheetName);
    if (!sh) {
      sh = ss.insertSheet(sheetName);
    }
    if (clearFirst) {
      sh.clearContents();
    }
    if (!rows || rows.length === 0) {
      return { success: true, written: 0 };
    }
    const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 1);
    const padded = rows.map(r => {
      const copy = r.slice();
      while (copy.length < maxCols) copy.push('');
      return copy;
    });
    const startRow = clearFirst ? 1 : (sh.getLastRow() + 1);
    sh.getRange(startRow, 1, padded.length, maxCols).setValues(padded);
    return { success: true, written: padded.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menambahkan baris hasil scan PDF / Foto Rekening Koran Bank Papua ke sheet masing-masing
 * dengan pengecekan anti-duplikat berdasarkan No. Arsip + Tanggal + Nominal.
 */
function appendBankTransactions(sheetName, bankTag, rows) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { success: false, message: 'Sheet "' + sheetName + '" tidak ditemukan.' };
    if (!rows || rows.length === 0) return { success: true, inserted: 0, skipped: 0 };

    const existing = sh.getDataRange().getValues();
    let hIdx = -1;
    for (let i = 0; i < Math.min(20, existing.length); i++) {
      const low = existing[i].map(c => String(c).trim().toLowerCase());
      if (low.some(c => c.indexOf('tgl. transaksi') !== -1 || c === 'tgl transaksi')) {
        hIdx = i;
        break;
      }
    }
    if (hIdx === -1) return { success: false, message: 'Header "Tgl. Transaksi" tidak ditemukan di ' + sheetName };

    const hdr = existing[hIdx].map(c => String(c).trim().toLowerCase());
    const cTgl = hdr.findIndex(c => c.indexOf('tgl') !== -1);
    const cArsip = hdr.findIndex(c => c.indexOf('arsip') !== -1);
    const cDebet = hdr.findIndex(c => c.indexOf('debet') !== -1 || c.indexOf('debit') !== -1);
    const cKredit = hdr.findIndex(c => c.indexOf('kredit') !== -1);

    const seenKeys = new Set();
    let lastTxRow = hIdx + 1;
    let maxNo = 0;
    for (let i = hIdx + 1; i < existing.length; i++) {
      const r = existing[i];
      const iso = toIsoDateGas_(r[cTgl]);
      if (iso) {
        lastTxRow = i + 1; // 1-indexed
        const noVal = parseInt(r[0], 10);
        if (!isNaN(noVal) && noVal > maxNo) maxNo = noVal;
        const arsip = String(r[cArsip] || '').trim().toUpperCase();
        const amt = Math.round((toNumGas_(r[cDebet]) || toNumGas_(r[cKredit])) * 100);
        seenKeys.add(iso + '|' + arsip + '|' + amt);
      }
    }

    const bulanNames = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
    const toInsert = [];
    let skipped = 0;

    rows.forEach(tx => {
      const iso = toIsoDateGas_(tx.tgl);
      if (!iso) return;
      const arsip = String(tx.arsip || '').trim().toUpperCase();
      const debet = toNumGas_(tx.debet);
      const kredit = toNumGas_(tx.kredit);
      const amt = Math.round((debet || kredit) * 100);
      const key = iso + '|' + arsip + '|' + amt;
      if (arsip && seenKeys.has(key)) {
        skipped++;
        return;
      }
      seenKeys.add(key);
      maxNo++;
      const monIdx = parseInt(iso.slice(5, 7), 10) - 1;
      const bulan = bulanNames[monIdx] || '';
      const ddmmyyyy = iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4);
      toInsert.push([
        maxNo,
        '',
        ddmmyyyy,
        bulan,
        tx.arsip || '',
        tx.kode || '',
        tx.keterangan || '',
        debet,
        kredit,
        toNumGas_(tx.saldo),
        'K',
        tx.userid || '',
        tx.cab || '',
        bankTag || ''
      ]);
    });

    if (toInsert.length > 0) {
      sh.insertRowsAfter(lastTxRow, toInsert.length);
      sh.getRange(lastTxRow + 1, 1, toInsert.length, 14).setValues(toInsert);
    }

    return { success: true, inserted: toInsert.length, skipped: skipped, sheetName: sheetName };
  } finally {
    lock.releaseLock();
  }
}
