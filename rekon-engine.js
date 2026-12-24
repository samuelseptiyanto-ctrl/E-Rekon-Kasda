/**
 * Rekon Kasda Engine — Kabupaten Teluk Wondama
 * Parses Buku Pembantu Kasda & 5 Rekening Koran Bank Papua,
 * computes Harian / Bulanan / Triwulanan / Semesteran / Tahunan / Kustom BA Rekon,
 * detects internal Pemindahbukuan & unmatched transactions, and exports .xlsx.
 */

const BANK_ACCOUNTS = [
  { key: 'RKUD', sheetName: 'RKUD', label: '3020106013783 - RKUD', code: '3020106013783' },
  { key: 'OTSUS_UMUM', sheetName: 'OTSUS UMUM', label: '3020106000052 - OTSUS UMUM', code: '3020106000052' },
  { key: 'OTSUS_KHUSUS', sheetName: 'OTSUS KHUSUS', label: '3020106000063 - OTSUS KHUSUS', code: '3020106000063' },
  { key: 'DTI', sheetName: 'DTI', label: '3020106000122 - DTI', code: '3020106000122' },
  { key: 'DBH_MIGAS', sheetName: 'DBH MIGAS OTSUS', label: '3020106000096 - DBH MIGAS', code: '3020106000096' }
];

const BULAN_NAMES = [
  'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
];

const DEFAULT_PEJABAT = {
  budNama: 'NIXON N. N. BARANSANO, SE',
  budNip: '19751128 200909 1 001',
  budAlamat: 'Jln. Raya Rasiei-Kompleks Perkantoran Isei Distrik Rasiei Kode Pos 98343',
  kuasaNama: '',
  kuasaNip: '',
  kuasaAlamat: '',
  bankNama: 'PT. Bank Papua Cabang Wasior',
  bankAlamat: 'Jl. Topay, Wasior, Kabupaten Teluk Wondama, 98362',
  bankPejabat: 'Pimpinan Cabang',
  bankJabatan: 'PT. Bank Papua Cabang Wasior',
  tempat: 'Rasiei',
  tglBa: '',
  jamBa: '10.00 WIT'
};

function round2(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function toNum(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? round2(v) : 0;
  if (typeof v === 'string') {
    const cleaned = v.replace(/[^0-9.,-]/g, '').replace(/,/g, '');
    const parsed = parseFloat(cleaned);
    return Number.isFinite(parsed) ? round2(parsed) : 0;
  }
  return 0;
}

function pad2(n) {
  return String(n).padStart(2, '0');
}

/**
 * Parse Excel serial number or DD/MM/YYYY or YYYY-MM-DD into YYYY-MM-DD.
 */
function parseExcelDate(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const d = XLSX.SSF.parse_date_code(val);
    if (d && d.y && d.m && d.d) {
      return `${d.y}-${pad2(d.m)}-${pad2(d.d)}`;
    }
  }
  if (val instanceof Date && !isNaN(val.getTime())) {
    return `${val.getFullYear()}-${pad2(val.getMonth() + 1)}-${pad2(val.getDate())}`;
  }
  const s = String(val).trim();
  // DD/MM/YYYY or DD-MM-YYYY
  let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) {
    const day = parseInt(m[1], 10);
    const mon = parseInt(m[2], 10);
    const yr = parseInt(m[3], 10);
    if (mon >= 1 && mon <= 12 && day >= 1 && day <= 31) {
      return `${yr}-${pad2(mon)}-${pad2(day)}`;
    }
  }
  // YYYY-MM-DD
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  return null;
}

function formatDateID(isoDate) {
  if (!isoDate) return '-';
  const [y, m, d] = isoDate.split('-').map(Number);
  return `${d} ${BULAN_NAMES[m - 1]} ${y}`;
}

function formatDateShort(isoDate) {
  if (!isoDate) return '-';
  const [y, m, d] = isoDate.split('-');
  return `${d}/${m}/${y}`;
}

function formatIDR(num) {
  const n = round2(num);
  const abs = Math.abs(n);
  const str = abs.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  if (Math.abs(n) < 0.005) return '-';
  return n < 0 ? `(${str})` : str;
}

/**
 * Parse workbook into structured dataset.
 */
function parseRekonWorkbook(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: false });

  // 1. Parse BUKU PEMBANTU KASDA
  const kasdaSheet = wb.Sheets['BUKU PEMBANTU KASDA'];
  if (!kasdaSheet) {
    throw new Error('Sheet "BUKU PEMBANTU KASDA" tidak ditemukan dalam file Excel.');
  }
  const kasdaRows = XLSX.utils.sheet_to_json(kasdaSheet, { header: 1, defval: '' });

  let kasdaHeaderIdx = -1;
  for (let i = 0; i < Math.min(30, kasdaRows.length); i++) {
    const rowStr = kasdaRows[i].map(c => String(c).trim().toLowerCase());
    if (rowStr.includes('tanggal') && rowStr.includes('uraian')) {
      kasdaHeaderIdx = i;
      break;
    }
  }
  if (kasdaHeaderIdx === -1) {
    throw new Error('Header tabel pada sheet "BUKU PEMBANTU KASDA" tidak dikenali.');
  }

  const hdr = kasdaRows[kasdaHeaderIdx].map(c => String(c).trim().toLowerCase());
  const colTgl = hdr.indexOf('tanggal');
  const colUraian = hdr.indexOf('uraian');
  const colRef = hdr.indexOf('ref');
  const colBukti = hdr.findIndex(h => h.includes('bukti'));
  const colSkpd = hdr.indexOf('skpd');
  const colDebit = hdr.indexOf('debit');
  const colKredit = hdr.indexOf('kredit');
  const colSaldo = hdr.indexOf('saldo');

  let kasdaSaldoAwalTahun = 0;
  const kasdaTx = [];
  for (let i = kasdaHeaderIdx + 1; i < kasdaRows.length; i++) {
    const r = kasdaRows[i];
    const uraian = String(r[colUraian] || '').trim();
    const refVal = String(r[colRef] || '').trim();
    const tglRaw = String(r[colTgl] || '').trim();
    if (uraian.toLowerCase().includes('saldo awal') || refVal.toLowerCase().includes('saldo awal')) {
      kasdaSaldoAwalTahun = toNum(r[colSaldo]) || toNum(r[colDebit]);
      continue;
    }
    if (tglRaw.toUpperCase() === 'JUMLAH' || uraian.toUpperCase() === 'JUMLAH') continue;
    const iso = parseExcelDate(r[colTgl]);
    if (!iso) continue;

    const debit = toNum(r[colDebit]);
    const kredit = toNum(r[colKredit]);
    if (debit === 0 && kredit === 0 && !uraian) continue;

    kasdaTx.push({
      id: `K-${i}`,
      date: iso,
      uraian,
      ref: String(r[colRef] || '').trim(),
      bukti: String(r[colBukti] || '').trim(),
      skpd: String(r[colSkpd] || '').trim(),
      penerimaan: debit,   // Debit di Buku Pembantu Kasda = Penerimaan
      pengeluaran: kredit, // Kredit di Buku Pembantu Kasda = Pengeluaran
      saldo: toNum(r[colSaldo])
    });
  }

  // 2. Parse 5 Rekening Koran Sheets
  const banks = {};
  let minDate = kasdaTx.length ? kasdaTx[0].date : '2026-01-01';
  let maxDate = kasdaTx.length ? kasdaTx[kasdaTx.length - 1].date : '2026-01-01';

  for (const acc of BANK_ACCOUNTS) {
    const ws = wb.Sheets[acc.sheetName];
    if (!ws) {
      throw new Error(`Sheet rekening koran "${acc.sheetName}" tidak ditemukan.`);
    }
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

    let hIdx = -1;
    for (let i = 0; i < Math.min(20, rows.length); i++) {
      const rowLower = rows[i].map(c => String(c).trim().toLowerCase());
      if (rowLower.some(c => c.includes('tgl. transaksi') || c === 'tgl transaksi')) {
        hIdx = i;
        break;
      }
    }
    if (hIdx === -1) {
      throw new Error(`Header "Tgl. Transaksi" tidak ditemukan di sheet "${acc.sheetName}".`);
    }

    const bHdr = rows[hIdx].map(c => String(c).trim().toLowerCase());
    const cTgl = bHdr.findIndex(c => c.includes('tgl'));
    const cArsip = bHdr.findIndex(c => c.includes('arsip'));
    const cKode = bHdr.findIndex(c => c.includes('kode'));
    const cKet = bHdr.findIndex(c => c.includes('keterangan'));
    const cDebet = bHdr.findIndex(c => c.includes('debet') || c.includes('debit'));
    const cKredit = bHdr.findIndex(c => c.includes('kredit'));
    const cSaldo = bHdr.findIndex(c => c.includes('saldo'));

    let saldoAwalTahun = 0;
    const txs = [];
    for (let i = hIdx + 1; i < rows.length; i++) {
      const r = rows[i];
      const rowText = r.slice(0, 6).map(x => String(x || '').toUpperCase()).join(' ');
      if (rowText.includes('SALDO AWAL')) {
        saldoAwalTahun = toNum(r[cSaldo]);
        continue;
      }
      const iso = parseExcelDate(r[cTgl]);
      if (!iso) continue;

      const debet = toNum(r[cDebet]);   // Mutasi Debet = Pengeluaran Bank
      const kredit = toNum(r[cKredit]); // Mutasi Kredit = Penerimaan Bank
      const ket = String(r[cKet] || '').trim();
      if (debet === 0 && kredit === 0 && !ket) continue;

      if (iso < minDate) minDate = iso;
      if (iso > maxDate) maxDate = iso;

      txs.push({
        id: `${acc.key}-${i}`,
        bankKey: acc.key,
        bankLabel: acc.label,
        date: iso,
        arsip: String(r[cArsip] || '').trim(),
        kodeTx: String(r[cKode] || '').trim(),
        keterangan: ket,
        pengeluaran: debet,
        penerimaan: kredit,
        saldo: toNum(r[cSaldo])
      });
    }

    banks[acc.key] = {
      ...acc,
      saldoAwalTahun,
      transactions: txs
    };
  }

  for (const t of kasdaTx) {
    if (t.date < minDate) minDate = t.date;
    if (t.date > maxDate) maxDate = t.date;
  }

  return {
    year: parseInt(maxDate.slice(0, 4), 10) || 2026,
    minDate,
    maxDate,
    kasda: {
      saldoAwalTahun: kasdaSaldoAwalTahun,
      transactions: kasdaTx
    },
    banks
  };
}

/**
 * Check if a bank transaction description indicates an internal transfer / correction.
 */
function isInternalOrCorrection(ket) {
  const u = (ket || '').toUpperCase();
  return (
    u.includes('P/B') ||
    u.includes('PBK') ||
    u.includes('PINDAHBUKU') ||
    u.includes('PINDAH BUKU') ||
    u.includes('PEMINDAHBUKUAN') ||
    u.includes('PMINDAHBUKUAN') ||
    u.includes('PMINDHBUKUAN') ||
    u.includes('PEMINDHBUKUAN') ||
    u.includes('KOREKSI') ||
    u.includes('DOBLE POSTING') ||
    u.includes('DOUBLE POSTING') ||
    u.includes('JSA GIRO DARI 30201060') ||
    u.includes('JSA GIRO KE 30201060')
  );
}

function extractStsNumber(text) {
  const m = String(text || '').match(/(?:NO\.?\s*STS|STS(?:\s*NO\.?)?)\s*(\d+)/i);
  return m ? m[1] : null;
}

function extractSp2dNumber(text) {
  const m = String(text || '').match(/92\.07\/\d{2}\.\d\/\d+\/[A-Z]{2}\/[0-9.]+\/[A-Z0-9.]+\/\d{1,2}\/\d{4}/i);
  return m ? m[0].toUpperCase() : null;
}

/**
 * Remove any STS or SP2D group whose net RKUD and net Kasda adjustments are both 0,
 * and also remove same-date Kasda-column items whose net sum on that date is 0.
 */
function filterZeroNetGroups(items) {
  const groupSums = new Map();
  for (const it of items) {
    const g = getGroupKey(it.keterangan);
    if (!g) continue;
    if (!groupSums.has(g.key)) groupSums.set(g.key, { rkud: 0, kasda: 0 });
    const acc = groupSums.get(g.key);
    acc.rkud = round2(acc.rkud + (it.rkud || 0));
    acc.kasda = round2(acc.kasda + (it.kasda || 0));
  }
  const afterGroup = items.filter(it => {
    const g = getGroupKey(it.keterangan);
    if (!g) return true;
    const acc = groupSums.get(g.key);
    return Math.abs(acc.rkud) >= 0.005 || Math.abs(acc.kasda) >= 0.005;
  });

  // Check same-date Kasda-only adjustments (rkud === 0) that net to 0 on that date
  const dateKasdaSums = new Map();
  for (const it of afterGroup) {
    if (Math.abs(it.rkud || 0) < 0.005 && Math.abs(it.kasda || 0) >= 0.005) {
      const d = it.date || '';
      dateKasdaSums.set(d, round2((dateKasdaSums.get(d) || 0) + (it.kasda || 0)));
    }
  }
  const afterDate = afterGroup.filter(it => {
    if (Math.abs(it.rkud || 0) < 0.005 && Math.abs(it.kasda || 0) >= 0.005) {
      const d = it.date || '';
      if (Math.abs(dateKasdaSums.get(d) || 0) < 0.005) return false;
    }
    return true;
  });

  // Eliminate any 2-item or 3-item zero-sum subsets among remaining rkud===0 items (e.g. 155,790,473.00 - 155,790,473.10 + 0.10 = 0)
  const kasdaIndices = [];
  afterDate.forEach((it, idx) => {
    if (Math.abs(it.rkud || 0) < 0.005 && Math.abs(it.kasda || 0) >= 0.005) {
      kasdaIndices.push(idx);
    }
  });
  const eliminated = new Set();
  const centVal = idx => Math.round((afterDate[idx].kasda || 0) * 100);

  // 2-item exact opposite pairs
  for (let a = 0; a < kasdaIndices.length; a++) {
    const i = kasdaIndices[a];
    if (eliminated.has(i)) continue;
    for (let b = a + 1; b < kasdaIndices.length; b++) {
      const j = kasdaIndices[b];
      if (eliminated.has(j)) continue;
      if (centVal(i) + centVal(j) === 0) {
        eliminated.add(i);
        eliminated.add(j);
        break;
      }
    }
  }

  // 3-item zero-sum triples (O(N^2) with hash map, capped at 120 items for speed)
  if (kasdaIndices.length <= 120) {
    const byCent = new Map();
    for (const idx of kasdaIndices) {
      if (eliminated.has(idx)) continue;
      const c = centVal(idx);
      if (!byCent.has(c)) byCent.set(c, []);
      byCent.get(c).push(idx);
    }
    for (let a = 0; a < kasdaIndices.length; a++) {
      const i = kasdaIndices[a];
      if (eliminated.has(i)) continue;
      for (let b = a + 1; b < kasdaIndices.length; b++) {
        const j = kasdaIndices[b];
        if (eliminated.has(j)) continue;
        const need = -(centVal(i) + centVal(j));
        const candidates = byCent.get(need);
        if (!candidates) continue;
        const k = candidates.find(idx => idx !== i && idx !== j && !eliminated.has(idx));
        if (k !== undefined) {
          eliminated.add(i);
          eliminated.add(j);
          eliminated.add(k);
          break;
        }
      }
    }
  }

  return afterDate.filter((_, idx) => !eliminated.has(idx));
}

function getGroupKey(text) {
  const sts = extractStsNumber(text);
  if (sts) return { type: 'STS', key: `STS:${sts}`, num: Number(sts) };
  const sp2d = extractSp2dNumber(text);
  if (sp2d) return { type: 'SP2D', key: `SP2D:${sp2d}`, num: 0 };
  return null;
}

/**
 * Sort Penjelasan Selisih items neatly:
 * - Items sharing an STS or SP2D number are grouped together:
 *   Kasda row (negative) on top, followed by its Bank detail rows below.
 * - Groups & ungrouped items are ordered chronologically by earliest date.
 */
function sortSelisihItems(arr) {
  const groupEarliestDate = new Map();
  for (const it of arr) {
    const g = getGroupKey(it.keterangan);
    if (g) {
      const prev = groupEarliestDate.get(g.key);
      if (!prev || (it.date && it.date < prev)) {
        groupEarliestDate.set(g.key, it.date || '');
      }
    }
  }

  return [...arr].sort((a, b) => {
    const gA = getGroupKey(a.keterangan);
    const gB = getGroupKey(b.keterangan);
    const dateA = gA ? (groupEarliestDate.get(gA.key) || a.date || '') : (a.date || '');
    const dateB = gB ? (groupEarliestDate.get(gB.key) || b.date || '') : (b.date || '');

    if (dateA !== dateB) return dateA.localeCompare(dateB);
    if (gA && gB && gA.key !== gB.key) {
      if (gA.type === 'STS' && gB.type === 'STS') return gA.num - gB.num;
      return gA.key.localeCompare(gB.key);
    }
    if (gA && !gB) return 1;
    if (!gA && gB) return -1;

    // Inside the same STS/SP2D group: put Kasda row (negative / source auto_kasda_only) on top, Bank details below
    if (gA && gB && gA.key === gB.key) {
      const isKasdaA = a.source === 'auto_kasda_only' || (a.kasda || 0) < 0 ? 0 : 1;
      const isKasdaB = b.source === 'auto_kasda_only' || (b.kasda || 0) < 0 ? 0 : 1;
      if (isKasdaA !== isKasdaB) return isKasdaA - isKasdaB;
    }

    return (a.date || '').localeCompare(b.date || '');
  });
}

/**
 * Match bank transactions vs kasda transactions:
 * 1) First: Group match by exact SP2D number (pengeluaran) & STS number (penerimaan)
 *    so 30jt GU doesn't steal 30jt LS-online!
 * 2) Second: Exact 1-to-1 cent amount match for remaining non-internal bank vs kasda
 * 3) Third: Kasda unmatched vs internal-flagged bank (e.g. Jasa Giro)
 * 4) Fourth: Pair internal Penerimaan vs internal Pengeluaran
 */
function matchTransactions(bankTxList, kasdaTxList) {
  const internalItems = [];
  const bankNonInternal = [];

  for (const t of bankTxList) {
    if (isInternalOrCorrection(t.keterangan)) {
      internalItems.push(t);
    } else {
      bankNonInternal.push(t);
    }
  }

  // Flatten bankNonInternal & kasdaTxList into directional entries
  const bankEntries = [];
  bankNonInternal.forEach(t => {
    if (t.penerimaan > 0) bankEntries.push({ ...t, dir: 'penerimaan', amount: t.penerimaan });
    if (t.pengeluaran > 0) bankEntries.push({ ...t, dir: 'pengeluaran', amount: t.pengeluaran });
  });
  const kasdaEntries = [];
  kasdaTxList.forEach(k => {
    if (k.penerimaan > 0) kasdaEntries.push({ ...k, dir: 'penerimaan', amount: k.penerimaan });
    if (k.pengeluaran > 0) kasdaEntries.push({ ...k, dir: 'pengeluaran', amount: k.pengeluaran });
  });

  const bankUsed = new Set();
  const kasdaUsed = new Set();

  // Pass 1A: Group match by STS number (penerimaan)
  const stsBankMap = new Map();
  const stsKasdaMap = new Map();
  bankEntries.forEach((b, i) => {
    if (b.dir === 'penerimaan') {
      const sts = extractStsNumber(b.keterangan);
      if (sts) {
        if (!stsBankMap.has(sts)) stsBankMap.set(sts, []);
        stsBankMap.get(sts).push(i);
      }
    }
  });
  kasdaEntries.forEach((k, i) => {
    if (k.dir === 'penerimaan') {
      const sts = extractStsNumber(k.uraian);
      if (sts) {
        if (!stsKasdaMap.has(sts)) stsKasdaMap.set(sts, []);
        stsKasdaMap.get(sts).push(i);
      }
    }
  });
  for (const [sts, bIdxs] of stsBankMap.entries()) {
    const kIdxs = stsKasdaMap.get(sts);
    if (!kIdxs || kIdxs.length === 0) continue;
    const bSum = round2(bIdxs.reduce((s, i) => s + bankEntries[i].amount, 0));
    const kSum = round2(kIdxs.reduce((s, i) => s + kasdaEntries[i].amount, 0));
    if (bSum > 0 && Math.abs(bSum - kSum) < 0.005) {
      bIdxs.forEach(i => bankUsed.add(i));
      kIdxs.forEach(i => kasdaUsed.add(i));
    }
  }

  // Pass 1B: Group match by SP2D number (pengeluaran)
  const sp2dBankMap = new Map();
  const sp2dKasdaMap = new Map();
  bankEntries.forEach((b, i) => {
    if (!bankUsed.has(i) && b.dir === 'pengeluaran') {
      const sp2d = extractSp2dNumber(b.keterangan);
      if (sp2d) {
        if (!sp2dBankMap.has(sp2d)) sp2dBankMap.set(sp2d, []);
        sp2dBankMap.get(sp2d).push(i);
      }
    }
  });
  kasdaEntries.forEach((k, i) => {
    if (!kasdaUsed.has(i) && k.dir === 'pengeluaran') {
      const sp2d = extractSp2dNumber(k.bukti || k.uraian);
      if (sp2d) {
        if (!sp2dKasdaMap.has(sp2d)) sp2dKasdaMap.set(sp2d, []);
        sp2dKasdaMap.get(sp2d).push(i);
      }
    }
  });
  for (const [sp2d, bIdxs] of sp2dBankMap.entries()) {
    const kIdxs = sp2dKasdaMap.get(sp2d);
    if (!kIdxs || kIdxs.length === 0) continue;
    const bSum = round2(bIdxs.reduce((s, i) => s + bankEntries[i].amount, 0));
    const kSum = round2(kIdxs.reduce((s, i) => s + kasdaEntries[i].amount, 0));
    if (bSum > 0 && Math.abs(bSum - kSum) < 0.005) {
      bIdxs.forEach(i => bankUsed.add(i));
      kIdxs.forEach(i => kasdaUsed.add(i));
    }
  }

  // Pass 2: Exact 1-to-1 cent amount match for remaining entries
  const kasdaByTerimaAmt = new Map();
  const kasdaByKeluarAmt = new Map();
  kasdaEntries.forEach((k, idx) => {
    if (kasdaUsed.has(idx)) return;
    const key = Math.round(k.amount * 100);
    const map = k.dir === 'penerimaan' ? kasdaByTerimaAmt : kasdaByKeluarAmt;
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(idx);
  });

  const bankOnlyItems = [];
  bankEntries.forEach((b, i) => {
    if (bankUsed.has(i)) return;
    const key = Math.round(b.amount * 100);
    const map = b.dir === 'penerimaan' ? kasdaByTerimaAmt : kasdaByKeluarAmt;
    const candidates = map.get(key) || [];
    const matchIdx = candidates.find(idx => !kasdaUsed.has(idx));
    if (matchIdx !== undefined) {
      bankUsed.add(i);
      kasdaUsed.add(matchIdx);
    } else {
      bankOnlyItems.push(b);
    }
  });

  // Pass 3: Kasda unmatched vs internal-flagged Bank (e.g. Jasa Giro recorded in Kasda)
  const internalUsed = new Set();
  const kasdaOnlyItems = [];
  kasdaEntries.forEach((k, idx) => {
    if (kasdaUsed.has(idx)) return;
    const key = Math.round(k.amount * 100);
    const intIdx = internalItems.findIndex((it, i) =>
      !internalUsed.has(i) &&
      Math.round((k.dir === 'penerimaan' ? it.penerimaan : it.pengeluaran) * 100) === key
    );
    if (intIdx !== -1) {
      internalUsed.add(intIdx);
    } else {
      kasdaOnlyItems.push({
        ...k,
        displayUraian: k.bukti && k.bukti !== '-' ? `[${k.bukti}] ${k.uraian}` : k.uraian
      });
    }
  });

  const remainingInternal = internalItems.filter((_, i) => !internalUsed.has(i));

  // Pass 4: Pair internal Penerimaan vs internal Pengeluaran by exact cent amount
  const intIn = remainingInternal.filter(t => t.penerimaan > 0);
  const intOut = remainingInternal.filter(t => t.pengeluaran > 0);
  const intOutUsed = new Set();
  const unpairedInternal = [];

  for (const tIn of intIn) {
    const key = Math.round(tIn.penerimaan * 100);
    const outIdx = intOut.findIndex((tOut, idx) => !intOutUsed.has(idx) && Math.round(tOut.pengeluaran * 100) === key);
    if (outIdx !== -1) {
      intOutUsed.add(outIdx);
    } else {
      unpairedInternal.push({ ...tIn, dir: 'penerimaan', amount: tIn.penerimaan });
    }
  }
  intOut.forEach((tOut, idx) => {
    if (!intOutUsed.has(idx)) {
      unpairedInternal.push({ ...tOut, dir: 'pengeluaran', amount: tOut.pengeluaran });
    }
  });

  return { internalItems: remainingInternal, bankOnlyItems, kasdaOnlyItems, unpairedInternal };
}

/**
 * Find the minimal date window (afterDate, upToDate] needed to explain the cumulative
 * Bank-vs-Kasda difference just before `beforeDate`:
 * - `afterDate`: latest date < beforeDate where diff == 0 (or null)
 * - `upToDate`: earliest date > afterDate where diff already equals the final diff before `beforeDate`
 *   (so subsequent zero-net days/months don't clutter Penjelasan Selisih).
 */
function findWindowBounds(dataset, beforeDate) {
  const dailyBankNet = new Map();
  const dailyKasdaNet = new Map();
  const dates = new Set();

  for (const t of dataset.kasda.transactions) {
    if (t.date < beforeDate) {
      dates.add(t.date);
      dailyKasdaNet.set(t.date, round2((dailyKasdaNet.get(t.date) || 0) + t.penerimaan - t.pengeluaran));
    }
  }
  for (const acc of BANK_ACCOUNTS) {
    for (const t of dataset.banks[acc.key].transactions) {
      if (t.date < beforeDate) {
        dates.add(t.date);
        dailyBankNet.set(t.date, round2((dailyBankNet.get(t.date) || 0) + t.penerimaan - t.pengeluaran));
      }
    }
  }

  let bankBal = BANK_ACCOUNTS.reduce((s, a) => round2(s + dataset.banks[a.key].saldoAwalTahun), 0);
  let kasdaBal = dataset.kasda.saldoAwalTahun;
  let lastZero = null;
  const timeline = [];

  for (const d of Array.from(dates).sort()) {
    bankBal = round2(bankBal + (dailyBankNet.get(d) || 0));
    kasdaBal = round2(kasdaBal + (dailyKasdaNet.get(d) || 0));
    const diff = round2(bankBal - kasdaBal);
    timeline.push({ d, diff });
    if (Math.abs(diff) < 0.005) {
      lastZero = d;
    }
  }

  const finalDiff = timeline.length ? timeline[timeline.length - 1].diff : 0;
  let upToDate = null;
  if (Math.abs(finalDiff) >= 0.005) {
    for (const pt of timeline) {
      if ((!lastZero || pt.d > lastZero) && Math.abs(pt.diff - finalDiff) < 0.005) {
        upToDate = pt.d;
        break;
      }
    }
  }

  return { afterDate: lastZero, upToDate };
}

/**
 * Compute full Berita Acara reconciliation for [startDate, endDate].
 */
function computeReconciliation(dataset, startDate, endDate, manualSelisih = []) {
  const awalWin = findWindowBounds(dataset, startDate);
  const nextDayAfterEnd = (() => {
    const dt = new Date(endDate + 'T00:00:00Z');
    dt.setUTCDate(dt.getUTCDate() + 1);
    return dt.toISOString().slice(0, 10);
  })();
  const akhirWin = findWindowBounds(dataset, nextDayAfterEnd);

  // 1. Saldo Awal per startDate & Mutasi [startDate, endDate] for Buku Pembantu Kasda
  let kasdaAwal = dataset.kasda.saldoAwalTahun;
  let kasdaTerima = 0;
  let kasdaKeluar = 0;
  const kasdaBeforeTx = [];
  const kasdaPeriodTx = [];
  const kasdaUpToEndTx = [];

  for (const t of dataset.kasda.transactions) {
    if (t.date < startDate) {
      kasdaAwal = round2(kasdaAwal + t.penerimaan - t.pengeluaran);
      if ((!awalWin.afterDate || t.date > awalWin.afterDate) && (!awalWin.upToDate || t.date <= awalWin.upToDate)) {
        kasdaBeforeTx.push(t);
      }
      if ((!akhirWin.afterDate || t.date > akhirWin.afterDate) && (!akhirWin.upToDate || t.date <= akhirWin.upToDate)) {
        kasdaUpToEndTx.push(t);
      }
    } else if (t.date <= endDate) {
      kasdaTerima = round2(kasdaTerima + t.penerimaan);
      kasdaKeluar = round2(kasdaKeluar + t.pengeluaran);
      kasdaPeriodTx.push(t);
      if ((!akhirWin.afterDate || t.date > akhirWin.afterDate) && (!akhirWin.upToDate || t.date <= akhirWin.upToDate)) {
        kasdaUpToEndTx.push(t);
      }
    }
  }
  const kasdaAkhir = round2(kasdaAwal + kasdaTerima - kasdaKeluar);

  // 2. Per-bank calculations
  const bankDetails = [];
  let bankAwalTotal = 0;
  let bankTerimaTotal = 0;
  let bankKeluarTotal = 0;
  let bankAkhirTotal = 0;
  const bankBeforeTx = [];
  const bankPeriodTx = [];
  const bankUpToEndTx = [];

  for (const acc of BANK_ACCOUNTS) {
    const b = dataset.banks[acc.key];
    let awal = b.saldoAwalTahun;
    let terima = 0;
    let keluar = 0;

    for (const t of b.transactions) {
      if (t.date < startDate) {
        awal = round2(awal + t.penerimaan - t.pengeluaran);
        if ((!awalWin.afterDate || t.date > awalWin.afterDate) && (!awalWin.upToDate || t.date <= awalWin.upToDate)) {
          bankBeforeTx.push(t);
        }
        if ((!akhirWin.afterDate || t.date > akhirWin.afterDate) && (!akhirWin.upToDate || t.date <= akhirWin.upToDate)) {
          bankUpToEndTx.push(t);
        }
      } else if (t.date <= endDate) {
        terima = round2(terima + t.penerimaan);
        keluar = round2(keluar + t.pengeluaran);
        bankPeriodTx.push(t);
        if ((!akhirWin.afterDate || t.date > akhirWin.afterDate) && (!akhirWin.upToDate || t.date <= akhirWin.upToDate)) {
          bankUpToEndTx.push(t);
        }
      }
    }
    const akhir = round2(awal + terima - keluar);
    bankAwalTotal = round2(bankAwalTotal + awal);
    bankTerimaTotal = round2(bankTerimaTotal + terima);
    bankKeluarTotal = round2(bankKeluarTotal + keluar);
    bankAkhirTotal = round2(bankAkhirTotal + akhir);

    bankDetails.push({
      key: acc.key,
      label: acc.label,
      awal,
      terima,
      keluar,
      akhir
    });
  }

  // 3. Match transactions for Period (Penerimaan & Pengeluaran), Before Start (Saldo Awal), and Up To End (Saldo Akhir)
  const periodMatch = matchTransactions(bankPeriodTx, kasdaPeriodTx);
  const beforeMatch = matchTransactions(bankBeforeTx, kasdaBeforeTx);
  const upToEndMatch = matchTransactions(bankUpToEndTx, kasdaUpToEndTx);

  const selisihPenerimaanAuto = [];
  const selisihPengeluaranAuto = [];
  const selisihAwalAuto = [];
  const selisihAkhirAuto = [];
  const analysisItems = [];

  // 3a. Period Penerimaan & Pengeluaran adjustments (matching BA REKON JANUARI / SEPTEMBER format)
  const netTerimaKasdaAdj = round2(
    periodMatch.bankOnlyItems.filter(t => t.dir === 'penerimaan').reduce((s, t) => s + t.amount, 0) -
    periodMatch.kasdaOnlyItems.filter(k => k.dir === 'penerimaan').reduce((s, k) => s + k.amount, 0)
  );
  const netKeluarKasdaAdj = round2(
    periodMatch.bankOnlyItems.filter(t => t.dir === 'pengeluaran').reduce((s, t) => s + t.amount, 0) -
    periodMatch.kasdaOnlyItems.filter(k => k.dir === 'pengeluaran').reduce((s, k) => s + k.amount, 0)
  );
  const showTerimaNonInternal = Math.abs(netTerimaKasdaAdj) >= 0.005;
  const showKeluarNonInternal = Math.abs(netKeluarKasdaAdj) >= 0.005;

  const upToEndBankOnlyIds = new Set(upToEndMatch.bankOnlyItems.map(x => x.id));
  const upToEndKasdaOnlyIds = new Set(upToEndMatch.kasdaOnlyItems.map(x => x.id));

  for (const t of periodMatch.bankOnlyItems) {
    if (t.dir === 'penerimaan' && showTerimaNonInternal) {
      selisihPenerimaanAuto.push({
        date: t.date,
        keterangan: `${t.bankLabel}: ${t.keterangan}`,
        bankLabel: t.bankLabel,
        rkud: 0,
        kasda: t.amount,
        source: 'auto_bank_only'
      });
    } else if (t.dir === 'pengeluaran' && showKeluarNonInternal) {
      selisihPengeluaranAuto.push({
        date: t.date,
        keterangan: t.keterangan,
        bankLabel: t.bankLabel,
        rkud: 0,
        kasda: t.amount,
        source: 'auto_bank_only'
      });
    }
    if (upToEndBankOnlyIds.has(t.id)) {
      analysisItems.push({
        type: 'bank_only',
        date: t.date,
        bankLabel: t.bankLabel,
        keterangan: t.keterangan,
        penerimaan: t.dir === 'penerimaan' ? t.amount : 0,
        pengeluaran: t.dir === 'pengeluaran' ? t.amount : 0
      });
    }
  }

  for (const k of periodMatch.kasdaOnlyItems) {
    const labelUraian = k.displayUraian || k.uraian;
    if (k.dir === 'penerimaan' && showTerimaNonInternal) {
      selisihPenerimaanAuto.push({
        date: k.date,
        keterangan: labelUraian,
        bankLabel: 'Buku Pembantu Kasda',
        rkud: 0,
        kasda: -k.amount,
        source: 'auto_kasda_only'
      });
    } else if (k.dir === 'pengeluaran' && showKeluarNonInternal) {
      selisihPengeluaranAuto.push({
        date: k.date,
        keterangan: labelUraian,
        bankLabel: 'Buku Pembantu Kasda',
        rkud: 0,
        kasda: -k.amount,
        source: 'auto_kasda_only'
      });
    }
    if (upToEndKasdaOnlyIds.has(k.id)) {
      analysisItems.push({
        type: 'kasda_only',
        date: k.date,
        bankLabel: 'Buku Pembantu Kasda',
        keterangan: labelUraian,
        penerimaan: k.dir === 'penerimaan' ? k.amount : 0,
        pengeluaran: k.dir === 'pengeluaran' ? k.amount : 0
      });
    }
  }

  for (const t of periodMatch.internalItems) {
    if (t.penerimaan > 0) {
      selisihPenerimaanAuto.push({
        date: t.date,
        keterangan: t.keterangan,
        bankLabel: t.bankLabel,
        rkud: -t.penerimaan,
        kasda: 0,
        source: 'auto_internal'
      });
    }
    if (t.pengeluaran > 0) {
      selisihPengeluaranAuto.push({
        date: t.date,
        keterangan: t.keterangan,
        bankLabel: t.bankLabel,
        rkud: -t.pengeluaran,
        kasda: 0,
        source: 'auto_internal'
      });
    }
    analysisItems.push({
      type: 'internal',
      date: t.date,
      bankLabel: t.bankLabel,
      keterangan: t.keterangan,
      penerimaan: t.penerimaan,
      pengeluaran: t.pengeluaran
    });
  }

  // 3b. Saldo Awal adjustments (unmatched items prior to startDate)
  // If Saldo Awal before adjustment is already equal (NIHIL), do not display historical settled items.
  const rawAwalDiff = round2(bankAwalTotal - kasdaAwal);
  if (Math.abs(rawAwalDiff) >= 0.005) {
    const netUnpairedAwal = round2(
      beforeMatch.unpairedInternal.reduce((s, t) => s + (t.dir === 'penerimaan' ? t.amount : -t.amount), 0)
    );
    const onlyUnpairedAwal = Math.abs(netUnpairedAwal - rawAwalDiff) < 0.005;
    const bankList = onlyUnpairedAwal
      ? beforeMatch.unpairedInternal
      : [...beforeMatch.bankOnlyItems, ...beforeMatch.unpairedInternal];

    for (const t of bankList) {
      const kasdaAdj = t.dir === 'penerimaan' ? t.amount : -t.amount;
      selisihAwalAuto.push({
        date: t.date,
        keterangan: t.keterangan,
        bankLabel: t.bankLabel,
        rkud: 0,
        kasda: kasdaAdj,
        source: 'auto_bank_only'
      });
    }
    if (!onlyUnpairedAwal) {
      for (const k of beforeMatch.kasdaOnlyItems) {
        const kasdaAdj = k.dir === 'penerimaan' ? -k.amount : k.amount;
        selisihAwalAuto.push({
          date: k.date,
          keterangan: k.displayUraian || k.uraian,
          bankLabel: 'Buku Pembantu Kasda',
          rkud: 0,
          kasda: kasdaAdj,
          source: 'auto_kasda_only'
        });
      }
    }
  }

  // 3c. Saldo Akhir adjustments
  // If Saldo Akhir before adjustment is already equal (NIHIL), do not display settled items.
  // If Saldo Awal was already NIHIL (0), Saldo Akhir diff comes strictly from [startDate, endDate] (periodMatch).
  // Furthermore, if unpairedInternal alone already explains rawDiff (meaning bankOnly + kasdaOnly net to 0),
  // display only unpairedInternal so the BA stays clean and free of offsetting +/- clutter.
  const rawAkhirDiff = round2(bankAkhirTotal - kasdaAkhir);
  if (Math.abs(rawAkhirDiff) >= 0.005) {
    if (Math.abs(rawAkhirDiff - rawAwalDiff) < 0.005 && selisihAwalAuto.length > 0) {
      // Saldo Akhir diff is identical to Saldo Awal diff (no net new discrepancy in this period, e.g. Juni 0.60 or Des 4.799.959)
      selisihAkhirAuto.push(...selisihAwalAuto);
    } else {
      const akhirSource = Math.abs(rawAwalDiff) < 0.005 ? periodMatch : upToEndMatch;
      const netUnpairedAkhir = round2(
        akhirSource.unpairedInternal.reduce((s, t) => s + (t.dir === 'penerimaan' ? t.amount : -t.amount), 0)
      );
      const onlyUnpairedAkhir = Math.abs(netUnpairedAkhir - rawAkhirDiff) < 0.005;
      const bankList = onlyUnpairedAkhir
        ? akhirSource.unpairedInternal
        : [...akhirSource.bankOnlyItems, ...akhirSource.unpairedInternal];

      for (const t of bankList) {
        const kasdaAdj = t.dir === 'penerimaan' ? t.amount : -t.amount;
        selisihAkhirAuto.push({
          date: t.date,
          keterangan: t.keterangan,
          bankLabel: t.bankLabel,
          rkud: 0,
          kasda: kasdaAdj,
          source: 'auto_bank_only'
        });
      }
      if (!onlyUnpairedAkhir) {
        for (const k of akhirSource.kasdaOnlyItems) {
          const kasdaAdj = k.dir === 'penerimaan' ? -k.amount : k.amount;
          selisihAkhirAuto.push({
            date: k.date,
            keterangan: k.displayUraian || k.uraian,
            bankLabel: 'Buku Pembantu Kasda',
            rkud: 0,
            kasda: kasdaAdj,
            source: 'auto_kasda_only'
          });
        }
      }
    }
  }

  // Merge manual selisih items
  const manAwal = manualSelisih.filter(m => m.section === 'saldo_awal');
  const manTerima = manualSelisih.filter(m => m.section === 'penerimaan');
  const manKeluar = manualSelisih.filter(m => m.section === 'pengeluaran');
  const manAkhir = manualSelisih.filter(m => m.section === 'saldo_akhir');

  const itemsAwal = sortSelisihItems(filterZeroNetGroups([...selisihAwalAuto, ...manAwal]));
  const itemsTerima = sortSelisihItems(filterZeroNetGroups([...selisihPenerimaanAuto, ...manTerima]));
  const itemsKeluar = sortSelisihItems(filterZeroNetGroups([...selisihPengeluaranAuto, ...manKeluar]));
  const itemsAkhir = sortSelisihItems(filterZeroNetGroups([...selisihAkhirAuto, ...manAkhir]));

  const sumRkud = arr => round2(arr.reduce((s, x) => s + (x.rkud || 0), 0));
  const sumKasda = arr => round2(arr.reduce((s, x) => s + (x.kasda || 0), 0));

  const adjAwalRkud = sumRkud(itemsAwal);
  const adjAwalKasda = sumKasda(itemsAwal);
  const adjTerimaRkud = sumRkud(itemsTerima);
  const adjTerimaKasda = sumKasda(itemsTerima);
  const adjKeluarRkud = sumRkud(itemsKeluar);
  const adjKeluarKasda = sumKasda(itemsKeluar);
  const adjAkhirRkud = sumRkud(itemsAkhir);
  const adjAkhirKasda = sumKasda(itemsAkhir);

  const finalAwalBank = round2(bankAwalTotal + adjAwalRkud);
  const finalAwalKasda = round2(kasdaAwal + adjAwalKasda);
  const finalTerimaBank = round2(bankTerimaTotal + adjTerimaRkud);
  const finalTerimaKasda = round2(kasdaTerima + adjTerimaKasda);
  const finalKeluarBank = round2(bankKeluarTotal + adjKeluarRkud);
  const finalKeluarKasda = round2(kasdaKeluar + adjKeluarKasda);
  const finalAkhirBank = round2(bankAkhirTotal + adjAkhirRkud);
  const finalAkhirKasda = round2(kasdaAkhir + adjAkhirKasda);

  return {
    startDate,
    endDate,
    banks: bankDetails,
    saldoAwal: {
      bankTotal: bankAwalTotal,
      kasdaTotal: kasdaAwal,
      rawDiff: round2(bankAwalTotal - kasdaAwal),
      items: itemsAwal,
      adjRkud: adjAwalRkud,
      adjKasda: adjAwalKasda,
      finalBank: finalAwalBank,
      finalKasda: finalAwalKasda,
      finalDiff: round2(finalAwalBank - finalAwalKasda)
    },
    penerimaan: {
      bankTotal: bankTerimaTotal,
      kasdaTotal: kasdaTerima,
      rawDiff: round2(kasdaTerima - bankTerimaTotal),
      items: itemsTerima,
      adjRkud: adjTerimaRkud,
      adjKasda: adjTerimaKasda,
      finalBank: finalTerimaBank,
      finalKasda: finalTerimaKasda,
      finalDiff: round2(finalTerimaKasda - finalTerimaBank)
    },
    pengeluaran: {
      bankTotal: bankKeluarTotal,
      kasdaTotal: kasdaKeluar,
      rawDiff: round2(bankKeluarTotal - kasdaKeluar),
      items: itemsKeluar,
      adjRkud: adjKeluarRkud,
      adjKasda: adjKeluarKasda,
      finalBank: finalKeluarBank,
      finalKasda: finalKeluarKasda,
      finalDiff: round2(finalKeluarBank - finalKeluarKasda)
    },
    saldoAkhir: {
      bankTotal: bankAkhirTotal,
      kasdaTotal: kasdaAkhir,
      rawDiff: round2(bankAkhirTotal - kasdaAkhir),
      items: itemsAkhir,
      adjRkud: adjAkhirRkud,
      adjKasda: adjAkhirKasda,
      finalBank: finalAkhirBank,
      finalKasda: finalAkhirKasda,
      finalDiff: round2(finalAkhirBank - finalAkhirKasda)
    },
    analysisItems
  };
}

/**
 * Generate period definitions for Bulanan, Triwulanan, Semesteran, Tahunan, Harian.
 */
function getPeriodsList(mode, dataset) {
  const yr = dataset.year;
  const maxD = dataset.maxDate;
  const capEnd = d => (d > maxD ? maxD : d);

  if (mode === 'bulanan') {
    const res = [];
    for (let m = 1; m <= 12; m++) {
      const start = `${yr}-${pad2(m)}-01`;
      const lastDay = new Date(yr, m, 0).getDate();
      const end = `${yr}-${pad2(m)}-${pad2(lastDay)}`;
      if (start > maxD) break;
      res.push({
        key: `${yr}-${pad2(m)}`,
        label: BULAN_NAMES[m - 1],
        sheetName: `BA REKON ${BULAN_NAMES[m - 1].toUpperCase()}`,
        startDate: start,
        endDate: capEnd(end)
      });
    }
    return res;
  }

  if (mode === 'triwulanan') {
    const defs = [
      { key: 'TW1', label: 'Triwulan I (Jan–Mar)', start: `${yr}-01-01`, end: `${yr}-03-31` },
      { key: 'TW2', label: 'Triwulan II (Apr–Jun)', start: `${yr}-04-01`, end: `${yr}-06-30` },
      { key: 'TW3', label: 'Triwulan III (Jul–Sep)', start: `${yr}-07-01`, end: `${yr}-09-30` },
      { key: 'TW4', label: 'Triwulan IV (Okt–Des)', start: `${yr}-10-01`, end: `${yr}-12-31` }
    ];
    return defs.filter(d => d.start <= maxD).map(d => ({
      key: d.key,
      label: d.label,
      sheetName: `BA ${d.key}`,
      startDate: d.start,
      endDate: capEnd(d.end)
    }));
  }

  if (mode === 'semesteran') {
    const defs = [
      { key: 'SMT1', label: 'Semester I (Jan–Jun)', start: `${yr}-01-01`, end: `${yr}-06-30` },
      { key: 'SMT2', label: 'Semester II (Jul–Des)', start: `${yr}-07-01`, end: `${yr}-12-31` }
    ];
    return defs.filter(d => d.start <= maxD).map(d => ({
      key: d.key,
      label: d.label,
      sheetName: `BA ${d.key}`,
      startDate: d.start,
      endDate: capEnd(d.end)
    }));
  }

  if (mode === 'tahunan') {
    return [{
      key: `TAHUN-${yr}`,
      label: `Tahun Anggaran ${yr}`,
      sheetName: `BA TAHUN ${yr}`,
      startDate: `${yr}-01-01`,
      endDate: maxD
    }];
  }

  if (mode === 'harian') {
    const dateSet = new Set();
    for (const t of dataset.kasda.transactions) dateSet.add(t.date);
    for (const acc of BANK_ACCOUNTS) {
      for (const t of dataset.banks[acc.key].transactions) dateSet.add(t.date);
    }
    return Array.from(dateSet).sort().map(d => ({
      key: d,
      label: formatDateShort(d),
      sheetName: `BA ${d}`,
      startDate: d,
      endDate: d
    }));
  }

  return [];
}

/**
 * Build AoA (Array of Arrays) matching BA REKON SEPTEMBER Excel layout.
 */
function buildBAAoA(rekon, periodLabel, pejabat) {
  const rows = [];
  const tglText = pejabat.tglBa ? pejabat.tglBa : formatDateID(rekon.endDate);
  const jamText = pejabat.jamBa || '.......';

  rows.push(['BERITA ACARA REKONSILIASI KAS']);
  rows.push([]);
  rows.push(['PERIODE', '', periodLabel]);
  rows.push([]);
  rows.push([`Pada hari ini tanggal ${tglText} jam ${jamText} Sampai dengan selesai, telah melakukan rekonsiliasi`]);
  rows.push(['Saldo Kas di Kas Daerah Pemerintah Kabupaten Teluk Wondama, dengan hasil rekonsiliasi sebagai berikut :']);
  rows.push([]);

  rows.push([1, 'Bendahara Umum Daerah']);
  rows.push(['', 'Nama', '', `: ${pejabat.budNama}`]);
  rows.push(['', 'NIP', '', `: ${pejabat.budNip}`]);
  rows.push(['', 'Alamat', '', `: ${pejabat.budAlamat}`]);
  rows.push(['', 'Selaku Bendahara Umum Daerah Kabupaten Teluk Wondama']);
  rows.push([]);

  rows.push([2, 'Kuasa Bendahara Umum Daerah']);
  rows.push(['', 'Nama', '', `: ${pejabat.kuasaNama}`]);
  rows.push(['', 'NIP', '', `: ${pejabat.kuasaNip}`]);
  rows.push(['', 'Alamat', '', `: ${pejabat.kuasaAlamat}`]);
  rows.push(['', 'Selaku Kuasa Bendahara Umum Daerah']);
  rows.push([]);

  rows.push([3, 'Pemegang Rekening Kas Daerah']);
  rows.push(['', 'Nama', '', `: ${pejabat.bankNama}`]);
  rows.push(['', 'Alamat', '', `: ${pejabat.bankAlamat}`]);
  rows.push(['', 'Selaku Pemegang Rekening Kas Daerah']);
  rows.push([]);

  rows.push([4, 'Pencatatan']);
  rows.push(['', 'Pencatatan Penerimaan dan Pengeluaran Kas Umum Daerah dilakukan dalam Aplikasi SIPD pada akun']);
  rows.push([]);

  const pushSection = (num, title, fieldKey, secObj, footerLabel) => {
    rows.push([num, title, '', '', '', '', '', 'RKUD', 'BUKU PEMBANTU KAS DAERAH', 'SELISIH']);
    rows.push(['', 'a', 'Menurut buku besar pembantu 1.1.01.01.01.0001 Kas di Kas Daerah', '', '', '', '', 0, secObj.kasdaTotal, '']);
    const letters = ['b', 'c', 'd', 'e', 'f'];
    rekon.banks.forEach((b, idx) => {
      rows.push(['', letters[idx], `Menurut rekening koran no Rekening ${b.label}`, '', '', '', '', b[fieldKey], '', '']);
    });
    rows.push(['', '', 'Jumlah Sebelum Penyesuaian', '', '', '', '', secObj.bankTotal, secObj.kasdaTotal, secObj.rawDiff]);
    rows.push(['', '', 'Penjelasan Selisih']);

    if (secObj.items.length === 0) {
      rows.push(['', 1, 'Nihil', 'Nihil', '', '', '', 0, 0, '']);
    } else {
      secObj.items.forEach((it, idx) => {
        rows.push(['', idx + 1, formatDateShort(it.date), it.keterangan, '', '', '', it.rkud || 0, it.kasda || 0, '']);
      });
    }

    rows.push(['', '', 'Jumlah Selisih', '', '', '', '', secObj.adjRkud, secObj.adjKasda, '']);
    const statusText = Math.abs(secObj.finalDiff) < 0.005 ? 'NIHIL' : secObj.finalDiff;
    rows.push(['', '', footerLabel, '', '', '', '', secObj.finalBank, secObj.finalKasda, statusText]);
    rows.push([]);
  };

  pushSection(
    5,
    `Saldo Awal ${periodLabel} (per ${formatDateID(rekon.startDate)})`,
    'awal',
    rekon.saldoAwal,
    'Jumlah Saldo Awal'
  );
  pushSection(
    6,
    `Jumlah Penerimaan periode ${formatDateID(rekon.startDate)} sd ${formatDateID(rekon.endDate)}`,
    'terima',
    rekon.penerimaan,
    `Jumlah Penerimaan ${periodLabel}`
  );
  pushSection(
    7,
    `Jumlah Pengeluaran periode ${formatDateID(rekon.startDate)} sd ${formatDateID(rekon.endDate)}`,
    'keluar',
    rekon.pengeluaran,
    `Jumlah Pengeluaran ${periodLabel}`
  );
  pushSection(
    8,
    `Saldo Akhir ${periodLabel} (per ${formatDateID(rekon.endDate)})`,
    'akhir',
    rekon.saldoAkhir,
    'Jumlah Saldo Akhir'
  );

  rows.push([]);
  rows.push(['', `${pejabat.tempat || 'Rasiei'}, ${tglText}`]);
  rows.push(['', 'Pemegang Rekening Kas Daerah', '', '', 'Kuasa Bendahara Umum Daerah', '', '', 'Bendahara Umum Daerah']);
  rows.push(['', pejabat.bankNama, '', '', 'Kabupaten Teluk Wondama', '', '', 'Kabupaten Teluk Wondama']);
  rows.push([]);
  rows.push([]);
  rows.push([]);
  rows.push(['', pejabat.bankPejabat || '....................', '', '', pejabat.kuasaNama || '....................', '', '', pejabat.budNama || '....................']);
  rows.push(['', pejabat.bankJabatan || '', '', '', pejabat.kuasaNip ? `NIP. ${pejabat.kuasaNip}` : '', '', '', pejabat.budNip ? `NIP. ${pejabat.budNip}` : '']);

  return rows;
}

/**
 * Export one or multiple BA sheets to an .xlsx download.
 */
function exportBAWorkbook(items, fileName, pejabat, includeSummarySheet = false) {
  const wb = XLSX.utils.book_new();

  if (includeSummarySheet && items.length > 0) {
    const sumRows = [
      ['REKAPITULASI REKONSILIASI KAS DAERAH KABUPATEN TELUK WONDAMA'],
      [],
      ['Periode', 'Tgl Mulai', 'Tgl Akhir', 'Saldo Awal (Bank)', 'Saldo Awal (Kasda)', 'Penerimaan (Bank)', 'Penerimaan (Kasda)', 'Pengeluaran (Bank)', 'Pengeluaran (Kasda)', 'Saldo Akhir (Bank)', 'Saldo Akhir (Kasda)', 'Selisih Akhir']
    ];
    for (const it of items) {
      const r = it.rekon;
      sumRows.push([
        it.label,
        formatDateShort(r.startDate),
        formatDateShort(r.endDate),
        r.saldoAwal.bankTotal,
        r.saldoAwal.kasdaTotal,
        r.penerimaan.bankTotal,
        r.penerimaan.kasdaTotal,
        r.pengeluaran.bankTotal,
        r.pengeluaran.kasdaTotal,
        r.saldoAkhir.bankTotal,
        r.saldoAkhir.kasdaTotal,
        r.saldoAkhir.finalDiff
      ]);
    }
    const wsSum = XLSX.utils.aoa_to_sheet(sumRows);
    wsSum['!cols'] = [
      { wch: 24 }, { wch: 12 }, { wch: 12 },
      { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 20 },
      { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 18 }
    ];
    XLSX.utils.book_append_sheet(wb, wsSum, 'REKAPITULASI');
  }

  for (const it of items) {
    const aoa = buildBAAoA(it.rekon, it.label, pejabat);
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 9 } }];
    ws['!cols'] = [
      { wch: 4 }, { wch: 6 }, { wch: 18 }, { wch: 44 }, { wch: 10 },
      { wch: 8 }, { wch: 8 }, { wch: 22 }, { wch: 24 }, { wch: 18 }
    ];
    // Apply number format to numeric cells in cols H, I, J (indices 7, 8, 9)
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let R = 0; R <= range.e.r; R++) {
      for (let C = 7; C <= 9; C++) {
        const ref = XLSX.utils.encode_cell({ r: R, c: C });
        if (ws[ref] && typeof ws[ref].v === 'number') {
          ws[ref].z = '#,##0.00;(#,##0.00);"-"';
        }
      }
    }
    const safeName = (it.sheetName || it.label).slice(0, 31).replace(/[\\\/\?\*\[\]:]/g, '-');
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  }

  XLSX.writeFile(wb, fileName);
}

/**
 * Compute Pemindahbukuan (P/B) monthly summary and BKU-style running ledger
 * across all 5 Rekening Koran from start of year to latest date.
 */
// Exact Lacak Salur 2026 amounts (both individual & combined batch transfers from RKUD -> Otsus Umum, Otsus Khusus, DTI)
const PENYALURAN_PUSAT_AMOUNTS = new Set([
  // Otsus Umum (Total 49,658,102,000)
  14184106200, 1188874000, 11820088500, 21276159300,
  // Otsus Khusus (Total 67,026,804,000)
  18674943300, 2388496500, 15562452750, 28012414950,
  // DTI (Total 15,976,832,000)
  2578711800, 3690563000, 2148926500, 3868067700,
  // Combined RKUD batch transfers (Otsus Umum + Otsus Khusus + DTI)
  35437761300, // Mar
  53156641950, // Agu
  7267933500,  // Sep & Des
  29531467750  // Okt
]);

function computePBReport(dataset, mode = 'pure_pb', bankFilter = 'ALL', excludedIds = [], excludeJanAndSalur = true) {
  const excludedSet = new Set(excludedIds);

  // Kumpulkan ID transaksi internal yang benar-benar muncul di Penjelasan Selisih BA Rekon (Januari s.d. Desember)
  const baSelisihIds = new Set();
  const months = getPeriodsList('bulanan', dataset);
  for (const m of months) {
    const kPeriod = dataset.kasda.transactions.filter(t => t.date >= m.startDate && t.date <= m.endDate);
    const bPeriod = [];
    for (const acc of BANK_ACCOUNTS) {
      for (const t of dataset.banks[acc.key].transactions) {
        if (t.date >= m.startDate && t.date <= m.endDate) bPeriod.push(t);
      }
    }
    const matched = matchTransactions(bPeriod, kPeriod);
    for (const it of matched.internalItems) {
      baSelisihIds.add(it.id);
    }
  }

  const isPurePB = ket => {
    const u = (ket || '').toUpperCase();
    if (
      u.includes('JSA GIRO') ||
      u.includes('JASA GIRO') ||
      u.includes('DOBEL') ||
      u.includes('DOUBLE') ||
      u.includes('KOREKSI')
    ) {
      return false;
    }
    return (
      u.includes('P/B') ||
      u.includes('PBK') ||
      u.includes('PINDAHBUKU') ||
      u.includes('PINDAH BUKU') ||
      u.includes('PEMINDAHBUKUAN') ||
      u.includes('PMINDAHBUKUAN') ||
      u.includes('PMINDHBUKUAN') ||
      u.includes('PEMINDHBUKUAN')
    );
  };

  const rows = [];
  for (const acc of BANK_ACCOUNTS) {
    if (bankFilter !== 'ALL' && acc.key !== bankFilter) continue;
    for (const t of dataset.banks[acc.key].transactions) {
      if (excludedSet.has(t.id)) continue;
      // Hanya ambil transaksi yang benar-benar muncul di Penjelasan Selisih BA Rekon Jan–Des
      if (!baSelisihIds.has(t.id)) continue;
      if (excludeJanAndSalur) {
        // 1. Kecualikan P/B bulan Januari (pengembalian pinjaman tahun sebelumnya)
        if (t.date.startsWith(`${dataset.year}-01-`)) continue;
        // 2. Kecualikan Penyaluran Dana Pusat (RKUD Keluar -> Otsus/DTI Masuk sesuai Lacak Salur, termasuk gabungan)
        const amt = Math.round((t.penerimaan || t.pengeluaran) * 100) / 100;
        if (PENYALURAN_PUSAT_AMOUNTS.has(Math.round(amt))) {
          if (acc.key === 'RKUD' && t.pengeluaran > 0) continue;
          if (['OTSUS_UMUM', 'OTSUS_KHUSUS', 'DTI'].includes(acc.key) && t.penerimaan > 0) continue;
        }
        // 3. Kecualikan penyaluran/transit dari RKUD ke DBH MIGAS (atau Otsus/DTI) yang bukan peminjaman/pengembalian
        const uKet = (t.keterangan || '').toUpperCase();
        const isLoanOrReturn = uKet.includes('PINJAM') || uKet.includes('PEMINJAMAN') || uKet.includes('PENGEMBL') || uKet.includes('PENGEMBALIAN');
        if (!isLoanOrReturn) {
          if (acc.key === 'RKUD' && t.pengeluaran > 0 && (uKet.includes('DBH') || uKet.includes('BAGI HASIL') || uKet.includes('OTSUS') || uKet.includes('DTI'))) {
            continue;
          }
          if (acc.key === 'DBH_MIGAS' && t.penerimaan > 0 && (uKet.includes('RKUD') || uKet.includes('BAGI HASIL'))) {
            continue;
          }
        }
      }
      const match = mode === 'pure_pb' ? isPurePB(t.keterangan) : isInternalOrCorrection(t.keterangan);
      if (match) {
        rows.push({
          id: t.id,
          date: t.date,
          bankKey: acc.key,
          bankLabel: acc.label,
          arsip: t.arsip,
          keterangan: t.keterangan,
          penerimaan: t.penerimaan,  // Kredit (masuk)
          pengeluaran: t.pengeluaran // Debet (keluar)
        });
      }
    }
  }

  rows.sort((a, b) => a.date.localeCompare(b.date) || a.bankKey.localeCompare(b.bankKey));

  // Running BKU balance (Penerimaan - Pengeluaran)
  let runningSaldo = 0;
  let totalTerima = 0;
  let totalKeluar = 0;
  const bkuRows = rows.map((r, idx) => {
    runningSaldo = round2(runningSaldo + r.penerimaan - r.pengeluaran);
    totalTerima = round2(totalTerima + r.penerimaan);
    totalKeluar = round2(totalKeluar + r.pengeluaran);
    return {
      no: idx + 1,
      ...r,
      saldo: runningSaldo
    };
  });

  // Per-account summary & Loan/Return tracking (Penyaluran Pusat vs Pinjaman Keluar vs Pengembalian Masuk)
  const accountSummary = BANK_ACCOUNTS.map(acc => {
    let terima = 0;
    let keluar = 0;
    let count = 0;
    let penyaluranMasuk = 0;
    let pengembalianMasuk = 0;
    let pinjamanKeluar = 0;
    let pengembalianKeluar = 0;

    for (const r of bkuRows) {
      if (r.bankKey !== acc.key) continue;
      count += 1;
      const u = (r.keterangan || '').toUpperCase();
      const isReturn = u.includes('PENGEMBL') || u.includes('PENGEMBALIAN') || u.includes('KEMBALI');
      const isLoan = u.includes('PINJAM') || u.includes('PEMINJAMAN');

      if (r.penerimaan > 0) {
        terima = round2(terima + r.penerimaan);
        if (acc.key === 'RKUD') {
          // RKUD menerima P/B dari Otsus/DBH = pinjaman masuk atau pengembalian ke RKUD
          if (isReturn) pengembalianMasuk = round2(pengembalianMasuk + r.penerimaan);
          else pengembalianMasuk = round2(pengembalianMasuk + r.penerimaan);
        } else {
          // Rekening Otsus/DTI/DBH: jika berlabel pengembalian/pinjaman -> pengembalian masuk; selain itu -> penyaluran dari RKUD
          if (isReturn || isLoan) {
            pengembalianMasuk = round2(pengembalianMasuk + r.penerimaan);
          } else {
            penyaluranMasuk = round2(penyaluranMasuk + r.penerimaan);
          }
        }
      }
      if (r.pengeluaran > 0) {
        keluar = round2(keluar + r.pengeluaran);
        if (isReturn) {
          pengembalianKeluar = round2(pengembalianKeluar + r.pengeluaran);
        } else {
          pinjamanKeluar = round2(pinjamanKeluar + r.pengeluaran);
        }
      }
    }

    // Untuk Otsus/DTI/DBH: Sisa Pinjaman = Keluar (Dipinjamkan) - Pengembalian Masuk
    // Untuk RKUD: Sisa = Keluar (Penyaluran + Pinjaman) - Masuk
    const sisaPinjaman = acc.key === 'RKUD'
      ? round2(keluar - terima)
      : round2(keluar - pengembalianMasuk);

    return {
      key: acc.key,
      label: acc.label,
      count,
      terima,
      keluar,
      neto: round2(terima - keluar),
      penyaluranMasuk,
      pengembalianMasuk,
      pinjamanKeluar,
      pengembalianKeluar,
      sisaPinjaman
    };
  });

  // Monthly summary (Jan - Dec)
  const monthlyMap = new Map();
  for (let m = 1; m <= 12; m++) {
    const mKey = `${dataset.year}-${pad2(m)}`;
    monthlyMap.set(mKey, {
      monthKey: mKey,
      label: BULAN_NAMES[m - 1],
      count: 0,
      terima: 0,
      keluar: 0,
      diff: 0
    });
  }
  for (const r of bkuRows) {
    const mKey = r.date.slice(0, 7);
    if (!monthlyMap.has(mKey)) {
      monthlyMap.set(mKey, { monthKey: mKey, label: mKey, count: 0, terima: 0, keluar: 0, diff: 0 });
    }
    const m = monthlyMap.get(mKey);
    m.count += 1;
    m.terima = round2(m.terima + r.penerimaan);
    m.keluar = round2(m.keluar + r.pengeluaran);
    m.diff = round2(m.terima - m.keluar);
  }

  const monthly = Array.from(monthlyMap.values()).filter(m => m.monthKey <= dataset.maxDate.slice(0, 7));

  return {
    totalTerima,
    totalKeluar,
    netDiff: round2(totalTerima - totalKeluar),
    count: bkuRows.length,
    accountSummary,
    monthly,
    bkuRows
  };
}

/**
 * Export Rekap P/B & Histori BKU to .xlsx.
 */
function exportPBWorkbook(pbReport, datasetYear) {
  const wb = XLSX.utils.book_new();

  const sumAoA = [
    [`REKAPITULASI PEMINDAHBUKUAN (P/B) KAS DAERAH TAHUN ${datasetYear}`],
    [],
    ['Bulan', 'Jumlah Transaksi', 'Penerimaan / Kredit (Rp)', 'Pengeluaran / Debet (Rp)', 'Selisih (Kredit - Debet)', 'Status']
  ];
  for (const m of pbReport.monthly) {
    const status = Math.abs(m.diff) < 0.005 ? 'BALANCE' : 'SELISIH';
    sumAoA.push([m.label, m.count, m.terima, m.keluar, m.diff, status]);
  }
  sumAoA.push([
    'TOTAL',
    pbReport.count,
    pbReport.totalTerima,
    pbReport.totalKeluar,
    pbReport.netDiff,
    Math.abs(pbReport.netDiff) < 0.005 ? 'BALANCE' : 'SELISIH'
  ]);
  const wsSum = XLSX.utils.aoa_to_sheet(sumAoA);
  wsSum['!cols'] = [{ wch: 18 }, { wch: 18 }, { wch: 24 }, { wch: 24 }, { wch: 24 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, wsSum, 'REKAP_PB_BULANAN');

  const bkuAoA = [
    [`HISTORI BKU PEMINDAHBUKUAN (P/B) TAHUN ${datasetYear}`],
    [],
    ['No', 'Tanggal', 'Rekening Koran', 'No. Arsip', 'Uraian / Keterangan', 'Penerimaan (Kredit)', 'Pengeluaran (Debet)', 'Saldo']
  ];
  for (const r of pbReport.bkuRows) {
    bkuAoA.push([r.no, formatDateShort(r.date), r.bankLabel, r.arsip, r.keterangan, r.penerimaan, r.pengeluaran, r.saldo]);
  }
  const wsBku = XLSX.utils.aoa_to_sheet(bkuAoA);
  wsBku['!cols'] = [{ wch: 6 }, { wch: 12 }, { wch: 28 }, { wch: 16 }, { wch: 52 }, { wch: 20 }, { wch: 20 }, { wch: 20 }];
  XLSX.utils.book_append_sheet(wb, wsBku, 'HISTORI_BKU_PB');

  XLSX.writeFile(wb, `Rekap_PB_BKU_Kasda_${datasetYear}.xlsx`);
}

/**
 * Generate and download a clean Excel import template (.xlsx) with all 6 required sheets.
 */
function downloadImportTemplate() {
  if (typeof XLSX === 'undefined') {
    alert('Library SheetJS (XLSX) belum termuat.');
    return;
  }
  const wb = XLSX.utils.book_new();

  // 1. BUKU PEMBANTU KASDA
  const kasdaAoA = [
    ['PEMERINTAH KABUPATEN TELUK WONDAMA'],
    ['BUKU BESAR PEMBANTU KAS DAERAH'],
    [],
    [],
    ['KODE REKENING', '', ': 1.1.01.01.01.0001'],
    ['NAMA REKENING', '', ': Kas di Kas Daerah'],
    [],
    [],
    ['Tanggal', 'Bulan', 'Uraian', 'Ref', 'No. Bukti/ Dok. Sumber', 'SKPD', 'Debit', 'Kredit', 'Saldo'],
    ['01/01/2026', 'Januari', '1.1.01.01.01.0001 - Kas di Kas Daerah', 'Saldo Awal Tahun', '-', '', 0, 0, 0],
    ['02/01/2026', 'Januari', 'Contoh Penerimaan (DAU/STS)', '92.07/11.0/000001/JUR-PEND/STS/...', '92.07/42.0/000001/STS/...', 'Badan Pengelolaan Keuangan dan Aset Daerah', 1000000, 0, 1000000],
    ['05/01/2026', 'Januari', 'Contoh Pengeluaran (SP2D LS/GU/TU)', '92.07/11.0/000001/JUR-BLJ/SP2D-LS/...', '92.07/04.0/000001/LS/...', 'Dinas Contoh', 0, 500000, 500000]
  ];
  const wsKasda = XLSX.utils.aoa_to_sheet(kasdaAoA);
  wsKasda['!cols'] = [{ wch: 13 }, { wch: 12 }, { wch: 45 }, { wch: 36 }, { wch: 36 }, { wch: 30 }, { wch: 18 }, { wch: 18 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, wsKasda, 'BUKU PEMBANTU KASDA');

  // 2-6. 5 Rekening Koran Sheets
  for (const acc of BANK_ACCOUNTS) {
    const bankAoA = [
      [],
      ['', 'No. Rekening', '', acc.label],
      ['', 'Nama', '', 'RKUD KAB TELUK WONDAMA'],
      [],
      ['No.', '', 'Tgl. Transaksi', 'Time Stamp', 'No. Arsip', 'Kode TX', 'Keterangan', 'Mutasi Debet', 'Mutasi Kredit', 'Saldo', 'D/K', 'UserId', 'Cab Lok', acc.key],
      ['', 'SALDO AWAL', '', '', '', '', '', '', '', 0, 'K', '', '', ''],
      [1, '', '02/01/2026', 'Januari', 'i962900001', '296', 'Contoh Penerimaan Bank (Kredit)', 0, 1000000, 1000000, 'K', 'i9629', '302', acc.key],
      [2, '', '05/01/2026', 'Januari', 'SIPD000001', '199', '92.07/04.0/000001/LS/... Contoh Pengeluaran Bank (Debet)', 500000, 0, 500000, 'K', 'SIPD1', '100', acc.key]
    ];
    const wsBank = XLSX.utils.aoa_to_sheet(bankAoA);
    wsBank['!cols'] = [{ wch: 6 }, { wch: 12 }, { wch: 14 }, { wch: 12 }, { wch: 14 }, { wch: 9 }, { wch: 48 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 6 }, { wch: 10 }, { wch: 10 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, wsBank, acc.sheetName);
  }

  XLSX.writeFile(wb, 'Template_Import_Rekon_Kasda_2026.xlsx');
}
