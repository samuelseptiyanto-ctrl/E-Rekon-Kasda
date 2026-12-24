/**
 * Rekon Kasda UI Controller
 */
(function () {
  const STORAGE_PEJABAT = 'rekon_kasda_pejabat_v1';
  const STORAGE_MANUAL = 'rekon_kasda_manual_v1';
  const STORAGE_PB_EXCLUDED = 'rekon_kasda_pb_excluded_v1';
  const STORAGE_GEMINI_KEY = 'rekon_kasda_gemini_key_v1';
  const DEFAULT_GAS_URL = 'https://script.google.com/macros/s/AKfycbymAJNgQH4mYNArGFApNE-VGzXVsC04HcfcRw-HjvxYZS7nziOvjBig7MP0LcXFHcxvyQ/exec';

  const state = {
    dataset: null,
    fileName: '',
    activeView: 'ba',
    periodMode: 'bulanan',
    selectedPeriodKey: null,
    customStart: '2026-01-01',
    customEnd: '2026-12-31',
    rekapMode: 'bulanan',
    currentRekon: null,
    currentLabel: '',
    pejabat: loadPejabat(),
    manualSelisihMap: loadManualMap(),
    pbExcludedIds: loadPbExcluded(),
    pbCheckedIds: new Set(),
    ledgerAccount: 'KASDA',
    ledgerShowAll: false,
    chartMonthlyInst: null,
    chartBankInst: null
  };

  function loadPbExcluded() {
    try {
      const raw = localStorage.getItem(STORAGE_PB_EXCLUDED);
      return raw ? JSON.parse(raw) : [];
    } catch {
      return [];
    }
  }

  function savePbExcluded() {
    localStorage.setItem(STORAGE_PB_EXCLUDED, JSON.stringify(state.pbExcludedIds));
  }

  function loadPejabat() {
    try {
      const raw = localStorage.getItem(STORAGE_PEJABAT);
      return raw ? { ...DEFAULT_PEJABAT, ...JSON.parse(raw) } : { ...DEFAULT_PEJABAT };
    } catch {
      return { ...DEFAULT_PEJABAT };
    }
  }

  function savePejabat() {
    localStorage.setItem(STORAGE_PEJABAT, JSON.stringify(state.pejabat));
  }

  function loadManualMap() {
    try {
      const raw = localStorage.getItem(STORAGE_MANUAL);
      return raw ? JSON.parse(raw) : {};
    } catch {
      return {};
    }
  }

  function saveManualMap() {
    localStorage.setItem(STORAGE_MANUAL, JSON.stringify(state.manualSelisihMap));
  }

  function getPeriodKey() {
    if (state.periodMode === 'kustom') {
      return `KUSTOM:${state.customStart}:${state.customEnd}`;
    }
    return `${state.periodMode}:${state.selectedPeriodKey}`;
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // DOM refs
  const fileInput = document.getElementById('fileInput');
  const dropZone = document.getElementById('dropZone');
  const emptyState = document.getElementById('emptyState');

  // Upload & Google Sheets handlers
  document.getElementById('btnLoadGas').addEventListener('click', e => {
    e.stopPropagation();
    loadFromGasApi();
  });
  document.getElementById('btnChooseFile').addEventListener('click', e => {
    e.stopPropagation();
    fileInput.click();
  });
  document.getElementById('btnHeroUpload').addEventListener('click', () => fileInput.click());
  document.getElementById('btnDownloadTemplate').addEventListener('click', downloadImportTemplate);
  document.getElementById('btnSidebarTemplate').addEventListener('click', e => {
    e.stopPropagation();
    downloadImportTemplate();
  });
  dropZone.addEventListener('click', () => fileInput.click());

  dropZone.addEventListener('dragover', e => {
    e.preventDefault();
    dropZone.classList.add('dragover');
  });
  dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
  dropZone.addEventListener('drop', e => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
    if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
  });
  fileInput.addEventListener('change', e => {
    if (e.target.files.length) handleFile(e.target.files[0]);
  });

  function handleFile(file) {
    if (typeof XLSX === 'undefined') {
      alert('Library SheetJS (XLSX) belum termuat. Pastikan koneksi internet aktif lalu muat ulang halaman.');
      return;
    }
    const titleEl = document.getElementById('fileStatusTitle');
    const subEl = document.getElementById('fileStatusSub');
    titleEl.textContent = 'Membaca file...';
    subEl.textContent = file.name;

    const reader = new FileReader();
    reader.onload = ev => {
      try {
        const ds = parseRekonWorkbook(ev.target.result);
        state.dataset = ds;
        state.fileName = file.name;
        state.customStart = `${ds.year}-01-01`;
        state.customEnd = ds.maxDate;

        titleEl.textContent = 'File Berhasil Dimuat';
        subEl.textContent = file.name;

        const bankRows = BANK_ACCOUNTS.reduce((s, a) => s + ds.banks[a.key].transactions.length, 0);
        document.getElementById('dataSummaryBox').style.display = 'flex';
        document.getElementById('sumDateRange').textContent = `${formatDateShort(ds.minDate)} - ${formatDateShort(ds.maxDate)}`;
        document.getElementById('sumKasdaCount').textContent = ds.kasda.transactions.length.toLocaleString('id-ID');
        document.getElementById('sumBankCount').textContent = bankRows.toLocaleString('id-ID');

        emptyState.style.display = 'none';
        // Default to Oktober if available, otherwise latest month
        const periods = getPeriodsList('bulanan', ds);
        const okt = periods.find(p => p.label === 'Oktober');
        state.periodMode = 'bulanan';
        state.selectedPeriodKey = okt ? okt.key : (periods[periods.length - 1]?.key || null);

        switchView('ba');
      } catch (err) {
        console.error(err);
        titleEl.textContent = 'Gagal Membaca File';
        subEl.textContent = err.message;
        alert('Gagal memproses Excel: ' + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  // Navigation
  document.querySelectorAll('.nav-item').forEach(btn => {
    btn.addEventListener('click', () => {
      if (!state.dataset && btn.dataset.view !== 'settings') {
        alert('Silakan unggah file Excel Rekon Kasda terlebih dahulu.');
        return;
      }
      switchView(btn.dataset.view);
    });
  });

  function switchView(viewName) {
    state.activeView = viewName;
    document.querySelectorAll('.nav-item').forEach(b => b.classList.toggle('active', b.dataset.view === viewName));
    document.querySelectorAll('.view-section').forEach(sec => {
      sec.style.display = sec.id === `view-${viewName}` ? 'block' : 'none';
    });
    if (viewName === 'dashboard' && state.dataset) {
      renderDashboard();
    } else if (viewName === 'ba' && state.dataset) {
      renderPeriodControls();
      renderBA();
    } else if (viewName === 'rekap' && state.dataset) {
      renderRekap();
    } else if (viewName === 'mutasi' && state.dataset) {
      renderMutasi();
    } else if (viewName === 'pb' && state.dataset) {
      renderPB();
    } else if (viewName === 'ledger' && state.dataset) {
      initLedgerDates();
      renderLedger();
    } else if (viewName === 'scan') {
      const savedKey = localStorage.getItem(STORAGE_GEMINI_KEY) || '';
      document.getElementById('scanGeminiKey').value = savedKey;
    } else if (viewName === 'settings') {
      fillSettingsForm();
    }
  }

  // Period mode tabs
  document.querySelectorAll('#periodModeTabs .tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      state.periodMode = btn.dataset.mode;
      document.querySelectorAll('#periodModeTabs .tab-btn').forEach(b => b.classList.toggle('active', b === btn));
      if (state.periodMode !== 'kustom') {
        const list = getPeriodsList(state.periodMode, state.dataset);
        state.selectedPeriodKey = list[list.length - 1]?.key || null;
      }
      renderPeriodControls();
      renderBA();
    });
  });

  function renderPeriodControls() {
    const container = document.getElementById('periodControls');
    document.querySelectorAll('#periodModeTabs .tab-btn').forEach(b => {
      b.classList.toggle('active', b.dataset.mode === state.periodMode);
    });

    if (state.periodMode === 'kustom') {
      container.innerHTML = `
        <input type="date" id="inpCustomStart" class="form-input" value="${state.customStart}" min="${state.dataset.minDate}" max="${state.dataset.maxDate}" />
        <span>s.d.</span>
        <input type="date" id="inpCustomEnd" class="form-input" value="${state.customEnd}" min="${state.dataset.minDate}" max="${state.dataset.maxDate}" />
        <button type="button" class="btn btn-outline btn-sm" id="btnApplyCustom">Terapkan</button>
      `;
      document.getElementById('btnApplyCustom').addEventListener('click', () => {
        state.customStart = document.getElementById('inpCustomStart').value;
        state.customEnd = document.getElementById('inpCustomEnd').value;
        if (state.customStart > state.customEnd) {
          alert('Tanggal mulai tidak boleh lebih besar dari tanggal akhir.');
          return;
        }
        renderBA();
      });
      return;
    }

    const list = getPeriodsList(state.periodMode, state.dataset);
    if (state.periodMode === 'harian') {
      const selDate = state.selectedPeriodKey || state.dataset.maxDate;
      state.selectedPeriodKey = selDate;
      container.innerHTML = `
        <input type="date" id="inpDailyDate" class="form-input" value="${selDate}" min="${state.dataset.minDate}" max="${state.dataset.maxDate}" />
      `;
      document.getElementById('inpDailyDate').addEventListener('change', e => {
        state.selectedPeriodKey = e.target.value;
        renderBA();
      });
      return;
    }

    if (!list.some(p => p.key === state.selectedPeriodKey)) {
      state.selectedPeriodKey = list[list.length - 1]?.key || null;
    }
    const opts = list.map(p => `<option value="${p.key}" ${p.key === state.selectedPeriodKey ? 'selected' : ''}>${escapeHtml(p.label)}</option>`).join('');
    container.innerHTML = `<select id="selPeriodItem" class="form-select">${opts}</select>`;
    document.getElementById('selPeriodItem').addEventListener('change', e => {
      state.selectedPeriodKey = e.target.value;
      renderBA();
    });
  }

  function resolveCurrentRange() {
    if (state.periodMode === 'kustom') {
      return {
        label: `Periode ${formatDateShort(state.customStart)} s/d ${formatDateShort(state.customEnd)}`,
        sheetName: 'BA REKON KUSTOM',
        startDate: state.customStart,
        endDate: state.customEnd
      };
    }
    if (state.periodMode === 'harian') {
      const d = state.selectedPeriodKey || state.dataset.maxDate;
      return {
        label: `Harian (${formatDateID(d)})`,
        sheetName: `BA ${d}`,
        startDate: d,
        endDate: d
      };
    }
    const list = getPeriodsList(state.periodMode, state.dataset);
    return list.find(p => p.key === state.selectedPeriodKey) || list[0];
  }

  function renderBA() {
    const range = resolveCurrentRange();
    if (!range) return;
    const pKey = getPeriodKey();
    const manualList = state.manualSelisihMap[pKey] || [];
    const rekon = computeReconciliation(state.dataset, range.startDate, range.endDate, manualList);
    state.currentRekon = rekon;
    state.currentLabel = range.label;

    // KPI strip
    const kpi = document.getElementById('baKpiStrip');
    const diffBadge = d => Math.abs(d) < 0.005
      ? `<span class="badge-ok">NIHIL (Sesuai)</span>`
      : `<span class="badge-warn">Selisih: ${formatIDR(d)}</span>`;

    kpi.innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Saldo Awal (${formatDateShort(rekon.startDate)})</div>
        <div class="kpi-value">Rp ${formatIDR(rekon.saldoAwal.kasdaTotal)}</div>
        <div class="kpi-sub">${diffBadge(rekon.saldoAwal.finalDiff)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Penerimaan (Kasda)</div>
        <div class="kpi-value">Rp ${formatIDR(rekon.penerimaan.kasdaTotal)}</div>
        <div class="kpi-sub">${diffBadge(rekon.penerimaan.finalDiff)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Pengeluaran (Kasda)</div>
        <div class="kpi-value">Rp ${formatIDR(rekon.pengeluaran.kasdaTotal)}</div>
        <div class="kpi-sub">${diffBadge(rekon.pengeluaran.finalDiff)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Saldo Akhir (${formatDateShort(rekon.endDate)})</div>
        <div class="kpi-value">Rp ${formatIDR(rekon.saldoAkhir.kasdaTotal)}</div>
        <div class="kpi-sub">${diffBadge(rekon.saldoAkhir.finalDiff)}</div>
      </div>
    `;

    // Official BA Paper
    const p = state.pejabat;
    const tglText = p.tglBa ? p.tglBa : formatDateID(rekon.endDate);
    const jamText = p.jamBa || '.......';

    const renderSectionTable = (num, title, fieldKey, secObj, footerLabel) => {
      const letters = ['b', 'c', 'd', 'e', 'f'];
      const bankRows = rekon.banks.map((b, idx) => `
        <tr>
          <td class="center">${letters[idx]}</td>
          <td colspan="3">Menurut rekening koran no Rekening ${escapeHtml(b.label)}</td>
          <td class="num">${formatIDR(b[fieldKey])}</td>
          <td class="num"></td>
          <td class="num"></td>
        </tr>
      `).join('');

      let selisihRows = '';
      if (secObj.items.length === 0) {
        selisihRows = `
          <tr>
            <td class="center">1</td>
            <td>Nihil</td>
            <td colspan="2">Nihil</td>
            <td class="num">-</td>
            <td class="num">-</td>
            <td></td>
          </tr>
        `;
      } else {
        selisihRows = secObj.items.map((it, idx) => `
          <tr>
            <td class="center">${idx + 1}</td>
            <td>${escapeHtml(formatDateShort(it.date))}</td>
            <td colspan="2">
              ${escapeHtml(it.keterangan)}
              ${it.source === 'manual' ? `<button type="button" class="ba-del-btn no-print" data-del-id="${it.id}">Hapus</button>` : ''}
            </td>
            <td class="num">${formatIDR(it.rkud || 0)}</td>
            <td class="num">${formatIDR(it.kasda || 0)}</td>
            <td></td>
          </tr>
        `).join('');
      }

      const finalStatus = Math.abs(secObj.finalDiff) < 0.005 ? 'NIHIL' : formatIDR(secObj.finalDiff);

      return `
        <table class="ba-table">
          <thead>
            <tr>
              <th style="width:36px;">${num}</th>
              <th colspan="3" style="text-align:left;">${escapeHtml(title)}</th>
              <th style="width:145px;">RKUD</th>
              <th style="width:155px;">BUKU PEMBANTU<br/>KAS DAERAH</th>
              <th style="width:130px;">SELISIH</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td class="center">a</td>
              <td colspan="3">Menurut buku besar pembantu 1.1.01.01.01.0001 Kas di Kas Daerah</td>
              <td class="num">-</td>
              <td class="num">${formatIDR(secObj.kasdaTotal)}</td>
              <td class="num"></td>
            </tr>
            ${bankRows}
            <tr class="total-row">
              <td></td>
              <td colspan="3">Jumlah Sebelum Penyesuaian</td>
              <td class="num">${formatIDR(secObj.bankTotal)}</td>
              <td class="num">${formatIDR(secObj.kasdaTotal)}</td>
              <td class="num">${formatIDR(secObj.rawDiff)}</td>
            </tr>
            <tr class="subhead">
              <td></td>
              <td colspan="6">Penjelasan Selisih</td>
            </tr>
            ${selisihRows}
            <tr class="total-row">
              <td></td>
              <td colspan="3">Jumlah Selisih</td>
              <td class="num">${formatIDR(secObj.adjRkud)}</td>
              <td class="num">${formatIDR(secObj.adjKasda)}</td>
              <td class="num"></td>
            </tr>
            <tr class="final-row">
              <td></td>
              <td colspan="3">${escapeHtml(footerLabel)}</td>
              <td class="num">${formatIDR(secObj.finalBank)}</td>
              <td class="num">${formatIDR(secObj.finalKasda)}</td>
              <td class="num center">${finalStatus}</td>
            </tr>
          </tbody>
        </table>
      `;
    };

    const paper = document.getElementById('baPaper');
    paper.innerHTML = `
      <div class="ba-title">BERITA ACARA REKONSILIASI KAS</div>
      <div class="ba-meta">
        <div class="ba-meta-row"><strong style="width:90px;">PERIODE</strong><span>: ${escapeHtml(range.label)} (${formatDateShort(rekon.startDate)} s.d. ${formatDateShort(rekon.endDate)})</span></div>
      </div>
      <p style="margin:8px 0 12px;">
        Pada hari ini tanggal ${escapeHtml(tglText)} jam ${escapeHtml(jamText)} sampai dengan selesai, telah melakukan rekonsiliasi Saldo Kas di Kas Daerah Pemerintah Kabupaten Teluk Wondama, dengan hasil rekonsiliasi sebagai berikut :
      </p>

      <div class="ba-party">
        <div class="ba-party-title">1. Bendahara Umum Daerah</div>
        <div class="ba-party-grid">
          <span>Nama</span><span>:</span><span>${escapeHtml(p.budNama)}</span>
          <span>NIP</span><span>:</span><span>${escapeHtml(p.budNip)}</span>
          <span>Alamat</span><span>:</span><span>${escapeHtml(p.budAlamat)}</span>
        </div>
        <div style="margin-left:16px; margin-top:2px;">Selaku Bendahara Umum Daerah Kabupaten Teluk Wondama</div>
      </div>

      <div class="ba-party">
        <div class="ba-party-title">2. Kuasa Bendahara Umum Daerah</div>
        <div class="ba-party-grid">
          <span>Nama</span><span>:</span><span>${escapeHtml(p.kuasaNama || '-')}</span>
          <span>NIP</span><span>:</span><span>${escapeHtml(p.kuasaNip || '-')}</span>
          <span>Alamat</span><span>:</span><span>${escapeHtml(p.kuasaAlamat || '-')}</span>
        </div>
        <div style="margin-left:16px; margin-top:2px;">Selaku Kuasa Bendahara Umum Daerah</div>
      </div>

      <div class="ba-party">
        <div class="ba-party-title">3. Pemegang Rekening Kas Daerah</div>
        <div class="ba-party-grid">
          <span>Nama</span><span>:</span><span>${escapeHtml(p.bankNama)}</span>
          <span>Alamat</span><span>:</span><span>${escapeHtml(p.bankAlamat)}</span>
        </div>
        <div style="margin-left:16px; margin-top:2px;">Selaku Pemegang Rekening Kas Daerah</div>
      </div>

      <div class="ba-party">
        <div class="ba-party-title">4. Pencatatan</div>
        <div style="margin-left:16px;">Pencatatan Penerimaan dan Pengeluaran Kas Umum Daerah dilakukan dalam Aplikasi SIPD pada akun Kas di Kas Daerah (1.1.01.01.01.0001).</div>
      </div>

      ${renderSectionTable(5, `Saldo Awal ${range.label} (per ${formatDateID(rekon.startDate)})`, 'awal', rekon.saldoAwal, 'Jumlah Saldo Awal')}
      ${renderSectionTable(6, `Jumlah Penerimaan periode ${formatDateID(rekon.startDate)} sd ${formatDateID(rekon.endDate)}`, 'terima', rekon.penerimaan, `Jumlah Penerimaan ${range.label}`)}
      ${renderSectionTable(7, `Jumlah Pengeluaran periode ${formatDateID(rekon.startDate)} sd ${formatDateID(rekon.endDate)}`, 'keluar', rekon.pengeluaran, `Jumlah Pengeluaran ${range.label}`)}
      ${renderSectionTable(8, `Saldo Akhir ${range.label} (per ${formatDateID(rekon.endDate)})`, 'akhir', rekon.saldoAkhir, 'Jumlah Saldo Akhir')}

      <div style="text-align:right; margin-top:18px;">${escapeHtml(p.tempat || 'Rasiei')}, ${escapeHtml(tglText)}</div>
      <div class="ba-signatures">
        <div>
          <div>Pemegang Rekening Kas Daerah</div>
          <div>${escapeHtml(p.bankNama)}</div>
          <div class="ba-sig-space"></div>
          <div class="ba-sig-name">${escapeHtml(p.bankPejabat || '....................')}</div>
          <div>${escapeHtml(p.bankJabatan || '')}</div>
        </div>
        <div>
          <div>Kuasa Bendahara Umum Daerah</div>
          <div>Kabupaten Teluk Wondama</div>
          <div class="ba-sig-space"></div>
          <div class="ba-sig-name">${escapeHtml(p.kuasaNama || '....................')}</div>
          <div>${p.kuasaNip ? `NIP. ${escapeHtml(p.kuasaNip)}` : ''}</div>
        </div>
        <div>
          <div>Bendahara Umum Daerah</div>
          <div>Kabupaten Teluk Wondama</div>
          <div class="ba-sig-space"></div>
          <div class="ba-sig-name">${escapeHtml(p.budNama || '....................')}</div>
          <div>${p.budNip ? `NIP. ${escapeHtml(p.budNip)}` : ''}</div>
        </div>
      </div>
    `;

    // Bind delete manual selisih
    paper.querySelectorAll('.ba-del-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        const id = btn.dataset.delId;
        state.manualSelisihMap[pKey] = (state.manualSelisihMap[pKey] || []).filter(x => x.id !== id);
        saveManualMap();
        renderBA();
      });
    });
  }

  // Export single BA & Print buttons across views
  document.getElementById('btnPrintDash').addEventListener('click', () => window.print());
  document.getElementById('btnPrintBA').addEventListener('click', () => window.print());
  document.getElementById('btnPrintRekap').addEventListener('click', () => window.print());
  document.getElementById('btnPrintMutasi').addEventListener('click', () => window.print());
  document.getElementById('btnPrintPB').addEventListener('click', () => window.print());
  document.getElementById('btnPrintLedger').addEventListener('click', () => window.print());
  document.getElementById('btnExportSingleXlsx').addEventListener('click', () => {
    if (!state.currentRekon) return;
    const range = resolveCurrentRange();
    const safeFile = `BA_Rekon_Kasda_${range.sheetName.replace(/\s+/g, '_')}.xlsx`;
    exportBAWorkbook([{ label: range.label, sheetName: range.sheetName, rekon: state.currentRekon }], safeFile, state.pejabat, false);
  });

  // Manual Selisih Modal
  const modal = document.getElementById('modalSelisih');
  document.getElementById('btnAddSelisihManual').addEventListener('click', () => {
    const r = resolveCurrentRange();
    document.getElementById('manTanggal').value = r ? r.endDate : state.dataset.maxDate;
    document.getElementById('manKeterangan').value = '';
    document.getElementById('manRkud').value = '0';
    document.getElementById('manKasda').value = '0';
    modal.style.display = 'grid';
  });
  document.getElementById('btnCloseModal').addEventListener('click', () => (modal.style.display = 'none'));
  document.getElementById('btnCancelModal').addEventListener('click', () => (modal.style.display = 'none'));
  document.getElementById('btnSaveManualSelisih').addEventListener('click', () => {
    const section = document.getElementById('manSection').value;
    const date = document.getElementById('manTanggal').value;
    const keterangan = document.getElementById('manKeterangan').value.trim();
    const rkud = toNum(document.getElementById('manRkud').value);
    const kasda = toNum(document.getElementById('manKasda').value);
    if (!date || !keterangan) {
      alert('Tanggal dan keterangan wajib diisi.');
      return;
    }
    const pKey = getPeriodKey();
    if (!state.manualSelisihMap[pKey]) state.manualSelisihMap[pKey] = [];
    state.manualSelisihMap[pKey].push({
      id: `M-${Date.now()}`,
      section,
      date,
      keterangan,
      rkud,
      kasda,
      source: 'manual'
    });
    saveManualMap();
    modal.style.display = 'none';
    renderBA();
  });

  // VIEW 2: Rekapitulasi Periode
  document.querySelectorAll('#rekapModeTabs .tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      state.rekapMode = btn.dataset.rekap;
      document.querySelectorAll('#rekapModeTabs .tab-btn').forEach(b => b.classList.toggle('active', b === btn));
      renderRekap();
    });
  });

  function renderRekap() {
    const list = getPeriodsList(state.rekapMode, state.dataset);
    const tbl = document.getElementById('rekapTable');
    const rowsHtml = list.map(p => {
      const r = computeReconciliation(state.dataset, p.startDate, p.endDate);
      const isOk = Math.abs(r.saldoAkhir.finalDiff) < 0.005;
      return `
        <tr>
          <td><strong>${escapeHtml(p.label)}</strong></td>
          <td>${formatDateShort(p.startDate)} - ${formatDateShort(p.endDate)}</td>
          <td class="num">${formatIDR(r.saldoAwal.kasdaTotal)}</td>
          <td class="num">${formatIDR(r.penerimaan.kasdaTotal)}</td>
          <td class="num">${formatIDR(r.pengeluaran.kasdaTotal)}</td>
          <td class="num">${formatIDR(r.saldoAkhir.kasdaTotal)}</td>
          <td class="num">${formatIDR(r.saldoAkhir.bankTotal)}</td>
          <td>${isOk ? '<span class="badge-ok">NIHIL</span>' : `<span class="badge-warn">${formatIDR(r.saldoAkhir.finalDiff)}</span>`}</td>
          <td class="no-print"><button type="button" class="btn btn-outline btn-sm btn-open-period" data-key="${escapeHtml(p.key)}">Buka BA</button></td>
        </tr>
      `;
    }).join('');

    tbl.innerHTML = `
      <thead>
        <tr>
          <th>Periode</th>
          <th>Rentang Tanggal</th>
          <th class="num">Saldo Awal</th>
          <th class="num">Penerimaan (Kasda)</th>
          <th class="num">Pengeluaran (Kasda)</th>
          <th class="num">Saldo Akhir (Kasda)</th>
          <th class="num">Saldo Akhir (5 Bank)</th>
          <th>Selisih Akhir</th>
          <th class="no-print">Aksi</th>
        </tr>
      </thead>
      <tbody>${rowsHtml}</tbody>
    `;

    tbl.querySelectorAll('.btn-open-period').forEach(btn => {
      btn.addEventListener('click', () => {
        state.periodMode = state.rekapMode;
        state.selectedPeriodKey = btn.dataset.key;
        switchView('ba');
      });
    });
  }

  document.getElementById('btnExportOktNovDes').addEventListener('click', () => {
    if (!state.dataset) return;
    const months = getPeriodsList('bulanan', state.dataset).filter(p =>
      ['Oktober', 'November', 'Desember'].includes(p.label)
    );
    if (!months.length) {
      alert('Data bulan Oktober, November, atau Desember belum ditemukan.');
      return;
    }
    const items = months.map(p => ({
      label: p.label,
      sheetName: p.sheetName,
      rekon: computeReconciliation(state.dataset, p.startDate, p.endDate, state.manualSelisihMap[`bulanan:${p.key}`] || [])
    }));
    exportBAWorkbook(items, `BA_Rekon_Kasda_Okt_Nov_Des_${state.dataset.year}.xlsx`, state.pejabat, true);
  });

  document.getElementById('btnExportAllBulan').addEventListener('click', () => {
    if (!state.dataset) return;
    const months = getPeriodsList('bulanan', state.dataset);
    const items = months.map(p => ({
      label: p.label,
      sheetName: p.sheetName,
      rekon: computeReconciliation(state.dataset, p.startDate, p.endDate, state.manualSelisihMap[`bulanan:${p.key}`] || [])
    }));
    exportBAWorkbook(items, `BA_Rekon_Kasda_Full_${state.dataset.year}.xlsx`, state.pejabat, true);
  });

  // VIEW 3: Analisa Selisih & Mutasi
  document.getElementById('mutasiFilterType').addEventListener('change', renderMutasi);
  document.getElementById('mutasiSearch').addEventListener('input', renderMutasi);

  function renderMutasi() {
    if (!state.currentRekon) {
      const r = resolveCurrentRange();
      state.currentRekon = computeReconciliation(state.dataset, r.startDate, r.endDate);
      state.currentLabel = r.label;
    }
    const r = state.currentRekon;
    document.getElementById('mutasiSubtitle').textContent = `Periode: ${state.currentLabel} (${formatDateShort(r.startDate)} s.d. ${formatDateShort(r.endDate)})`;

    // Build Catatan Rekomendasi Perbaikan
    const recBox = document.getElementById('mutasiRecommendations');
    const bankOnly = r.analysisItems.filter(it => it.type === 'bank_only');
    const kasdaOnly = r.analysisItems.filter(it => it.type === 'kasda_only');
    if (bankOnly.length > 0 || kasdaOnly.length > 0) {
      const bankListHtml = bankOnly.slice(0, 15).map(it => {
        const amt = it.penerimaan || it.pengeluaran;
        const jenis = it.penerimaan > 0 ? 'Penerimaan' : 'Pengeluaran';
        return `<li><strong>[${formatDateShort(it.date)}] ${escapeHtml(it.bankLabel)}</strong> (${jenis} Rp ${formatIDR(amt)}) — ${escapeHtml(it.keterangan)}</li>`;
      }).join('');
      const kasdaListHtml = kasdaOnly.slice(0, 15).map(it => {
        const amt = it.penerimaan || it.pengeluaran;
        const jenis = it.penerimaan > 0 ? 'Penerimaan' : 'Pengeluaran';
        return `<li><strong>[${formatDateShort(it.date)}]</strong> (${jenis} Rp ${formatIDR(amt)}) — ${escapeHtml(it.keterangan)}</li>`;
      }).join('');

      recBox.style.display = 'block';
      recBox.innerHTML = `
        <h3 style="margin:0 0 8px; font-size:15px; color:var(--primary);">Catatan Rekomendasi Perbaikan Pembukuan</h3>
        ${bankOnly.length ? `
          <div style="margin-bottom:10px;">
            <span class="badge-warn">Belum Tercatat di Buku Pembantu Kasda (${bankOnly.length} transaksi)</span>
            <p style="margin:4px 0 6px; font-size:12.5px; color:var(--text-muted);">Rekomendasi: Periksa dan input transaksi berikut ke aplikasi SIPD / Buku Pembantu Kasda apabila memang merupakan mutasi sah Kasda:</p>
            <ul style="margin:0; padding-left:18px; font-size:12px;">${bankListHtml}${bankOnly.length > 15 ? `<li><em>...dan ${bankOnly.length - 15} transaksi lainnya (lihat tabel di bawah).</em></li>` : ''}</ul>
          </div>
        ` : ''}
        ${kasdaOnly.length ? `
          <div>
            <span class="badge-err">Belum Cocok / Belum Cair di Rekening Koran (${kasdaOnly.length} transaksi)</span>
            <p style="margin:4px 0 6px; font-size:12.5px; color:var(--text-muted);">Rekomendasi: Periksa apakah SP2D/STS di bawah ini belum terdebet/terkredit penuh di Bank (cut-off tanggal, salah kode rekening, atau selisih potongan PPh/PPN pada SP2D Online):</p>
            <ul style="margin:0; padding-left:18px; font-size:12px;">${kasdaListHtml}${kasdaOnly.length > 15 ? `<li><em>...dan ${kasdaOnly.length - 15} transaksi lainnya (lihat tabel di bawah).</em></li>` : ''}</ul>
          </div>
        ` : ''}
      `;
    } else {
      recBox.style.display = 'none';
    }

    const filterType = document.getElementById('mutasiFilterType').value;
    const q = document.getElementById('mutasiSearch').value.trim().toLowerCase();

    const filtered = r.analysisItems.filter(it => {
      if (filterType !== 'all' && it.type !== filterType) return false;
      if (q) {
        const hay = `${it.keterangan} ${it.bankLabel} ${it.penerimaan} ${it.pengeluaran}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    const badgeMap = {
      internal: '<span class="badge-ok">P/B / Koreksi Internal</span>',
      bank_only: '<span class="badge-warn">Hanya di Bank</span>',
      kasda_only: '<span class="badge-err">Hanya di Kasda</span>'
    };

    const rowsHtml = filtered.slice(0, 500).map(it => `
      <tr>
        <td>${formatDateShort(it.date)}</td>
        <td>${badgeMap[it.type] || it.type}</td>
        <td>${escapeHtml(it.bankLabel)}</td>
        <td>${escapeHtml(it.keterangan)}</td>
        <td class="num">${it.penerimaan ? formatIDR(it.penerimaan) : '-'}</td>
        <td class="num">${it.pengeluaran ? formatIDR(it.pengeluaran) : '-'}</td>
      </tr>
    `).join('');

    document.getElementById('mutasiTable').innerHTML = `
      <thead>
        <tr>
          <th style="width:95px;">Tanggal</th>
          <th style="width:155px;">Kategori</th>
          <th style="width:190px;">Sumber</th>
          <th>Uraian / Keterangan</th>
          <th class="num" style="width:140px;">Penerimaan</th>
          <th class="num" style="width:140px;">Pengeluaran</th>
        </tr>
      </thead>
      <tbody>${rowsHtml || '<tr><td colspan="6" style="text-align:center; padding:24px;">Tidak ada item selisih pada filter ini.</td></tr>'}</tbody>
    `;
  }

  // VIEW 4: Rekap P/B & Histori BKU
  document.getElementById('pbModeFilter').addEventListener('change', () => { state.pbCheckedIds.clear(); renderPB(); });
  document.getElementById('pbBankFilter').addEventListener('change', () => { state.pbCheckedIds.clear(); renderPB(); });
  document.getElementById('pbExcludeJanSalur').addEventListener('change', () => { state.pbCheckedIds.clear(); renderPB(); });
  document.getElementById('pbSearch').addEventListener('input', renderPB);
  document.getElementById('btnExportPB').addEventListener('click', () => {
    if (!state.dataset) return;
    const mode = document.getElementById('pbModeFilter').value;
    const bankFilter = document.getElementById('pbBankFilter').value;
    const excludeJanSalur = document.getElementById('pbExcludeJanSalur').checked;
    const rep = computePBReport(state.dataset, mode, bankFilter, state.pbExcludedIds, excludeJanSalur);
    exportPBWorkbook(rep, state.dataset.year);
  });

  document.getElementById('btnPbDeleteSelected').addEventListener('click', () => {
    if (state.pbCheckedIds.size === 0) {
      alert('Pilih/ceklis terlebih dahulu baris yang ingin dihapus dari rekap P/B.');
      return;
    }
    const merged = new Set([...state.pbExcludedIds, ...state.pbCheckedIds]);
    state.pbExcludedIds = Array.from(merged);
    state.pbCheckedIds.clear();
    savePbExcluded();
    renderPB();
  });

  document.getElementById('btnPbRestoreAll').addEventListener('click', () => {
    state.pbExcludedIds = [];
    state.pbCheckedIds.clear();
    savePbExcluded();
    renderPB();
  });

  function updatePbSelectionUI() {
    document.getElementById('pbSelectedCount').textContent = state.pbCheckedIds.size;
    const restoreBtn = document.getElementById('btnPbRestoreAll');
    if (state.pbExcludedIds.length > 0) {
      restoreBtn.style.display = 'inline-flex';
      document.getElementById('pbExcludedCount').textContent = state.pbExcludedIds.length;
    } else {
      restoreBtn.style.display = 'none';
    }
  }

  function renderPB() {
    const mode = document.getElementById('pbModeFilter').value;
    const bankFilter = document.getElementById('pbBankFilter').value;
    const excludeJanSalur = document.getElementById('pbExcludeJanSalur').checked;
    const q = document.getElementById('pbSearch').value.trim().toLowerCase();
    const rep = computePBReport(state.dataset, mode, bankFilter, state.pbExcludedIds, excludeJanSalur);

    const isBal = Math.abs(rep.netDiff) < 0.005;
    document.getElementById('pbKpiStrip').innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Total Transaksi P/B</div>
        <div class="kpi-value">${rep.count.toLocaleString('id-ID')} Baris</div>
        <div class="kpi-sub">Januari s.d. ${formatDateShort(state.dataset.maxDate)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Total Penerimaan (Kredit)</div>
        <div class="kpi-value">Rp ${formatIDR(rep.totalTerima)}</div>
        <div class="kpi-sub">Masuk ke rekening tujuan</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Total Pengeluaran (Debet)</div>
        <div class="kpi-value">Rp ${formatIDR(rep.totalKeluar)}</div>
        <div class="kpi-sub">Keluar dari rekening asal</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Selisih (Kredit - Debet)</div>
        <div class="kpi-value">Rp ${formatIDR(rep.netDiff)}</div>
        <div class="kpi-sub">${isBal ? '<span class="badge-ok">BALANCE (Sesuai)</span>' : '<span class="badge-err">TIDAK BALANCE</span>'}</div>
      </div>
    `;

    // Account summary (pinjaman antar-rekening)
    const accRows = rep.accountSummary.map(a => {
      let posisi = '<span class="badge-ok">Imbang (0)</span>';
      if (a.neto > 0.005) posisi = '<span class="badge-warn">Net Terima / Meminjam</span>';
      else if (a.neto < -0.005) posisi = '<span class="badge-err">Net Keluar / Meminjamkan</span>';
      return `
        <tr>
          <td><strong>${escapeHtml(a.label)}</strong></td>
          <td class="num">${a.count}</td>
          <td class="num">${formatIDR(a.terima)}</td>
          <td class="num">${formatIDR(a.keluar)}</td>
          <td class="num"><strong>${formatIDR(a.neto)}</strong></td>
          <td>${posisi}</td>
        </tr>
      `;
    }).join('');
    const accTotals = rep.accountSummary.reduce(
      (s, a) => ({
        count: s.count + a.count,
        terima: round2(s.terima + a.terima),
        keluar: round2(s.keluar + a.keluar),
        neto: round2(s.neto + a.neto),
        penyaluranMasuk: round2(s.penyaluranMasuk + (a.key !== 'RKUD' ? a.penyaluranMasuk : 0)),
        pengembalianMasuk: round2(s.pengembalianMasuk + a.pengembalianMasuk),
        sisaPinjaman: round2(s.sisaPinjaman + (a.key !== 'RKUD' ? a.sisaPinjaman : 0))
      }),
      { count: 0, terima: 0, keluar: 0, neto: 0, penyaluranMasuk: 0, pengembalianMasuk: 0, sisaPinjaman: 0 }
    );

    document.getElementById('pbAccountTable').innerHTML = `
      <thead>
        <tr>
          <th>Rekening Kasda</th>
          <th class="num">Jml Tx</th>
          <th class="num">Masuk (Kredit)</th>
          <th class="num">Keluar (Debet)</th>
          <th class="num">Saldo Neto (Masuk - Keluar)</th>
          <th>Posisi Peminjaman</th>
        </tr>
      </thead>
      <tbody>
        ${accRows}
        <tr style="background:#f1f5f9; font-weight:700;">
          <td>JUMLAH</td>
          <td class="num">${accTotals.count}</td>
          <td class="num">${formatIDR(accTotals.terima)}</td>
          <td class="num">${formatIDR(accTotals.keluar)}</td>
          <td class="num">${formatIDR(accTotals.neto)}</td>
          <td>${Math.abs(accTotals.neto) < 0.005 ? '<span class="badge-ok">BALANCE</span>' : `<span class="badge-warn">Selisih ${formatIDR(accTotals.neto)}</span>`}</td>
        </tr>
      </tbody>
    `;

    // Loan vs Penyaluran tracking per Rekening (khususnya Otsus, DTI, DBH Migas)
    const loanRows = rep.accountSummary.map(a => {
      const isSpecial = a.key !== 'RKUD';
      let statusBadge = '<span class="badge-ok">KLOP / LUNAS</span>';
      if (isSpecial) {
        if (a.sisaPinjaman > 0.005) statusBadge = `<span class="badge-err">Belum Kembali: ${formatIDR(a.sisaPinjaman)}</span>`;
        else if (a.sisaPinjaman < -0.005) statusBadge = `<span class="badge-warn">Lebih Masuk / Pinjam: ${formatIDR(Math.abs(a.sisaPinjaman))}</span>`;
      } else {
        statusBadge = '<span class="badge-ok">Rekening Induk (RKUD)</span>';
      }
      return `
        <tr>
          <td><strong>${escapeHtml(a.label)}</strong></td>
          <td class="num">${isSpecial ? formatIDR(a.penyaluranMasuk) : '-'}</td>
          <td class="num">${formatIDR(a.keluar)}</td>
          <td class="num">${formatIDR(a.pengembalianMasuk)}</td>
          <td class="num"><strong>${isSpecial ? formatIDR(a.sisaPinjaman) : formatIDR(a.neto)}</strong></td>
          <td>${statusBadge}</td>
        </tr>
      `;
    }).join('');

    document.getElementById('pbLoanTable').innerHTML = `
      <thead>
        <tr>
          <th>Rekening</th>
          <th class="num">Penyaluran dr RKUD (Masuk)</th>
          <th class="num">P/B Keluar / Dipinjamkan (Debet)</th>
          <th class="num">Pengembalian Masuk (Kredit)</th>
          <th class="num">Sisa Belum Kembali (Keluar - Pengembalian)</th>
          <th>Status</th>
        </tr>
      </thead>
      <tbody>
        ${loanRows}
        <tr style="background:#f1f5f9; font-weight:700;">
          <td>JUMLAH</td>
          <td class="num">${formatIDR(accTotals.penyaluranMasuk)}</td>
          <td class="num">${formatIDR(accTotals.keluar)}</td>
          <td class="num">${formatIDR(accTotals.pengembalianMasuk)}</td>
          <td class="num">${formatIDR(accTotals.neto)}</td>
          <td>${Math.abs(accTotals.neto) < 0.005 ? '<span class="badge-ok">KLOP</span>' : `<span class="badge-warn">Selisih ${formatIDR(accTotals.neto)}</span>`}</td>
        </tr>
      </tbody>
    `;

    const monthRows = rep.monthly.map(m => {
      const mBal = Math.abs(m.diff) < 0.005;
      return `
        <tr>
          <td><strong>${escapeHtml(m.label)}</strong></td>
          <td class="num">${m.count}</td>
          <td class="num">${formatIDR(m.terima)}</td>
          <td class="num">${formatIDR(m.keluar)}</td>
          <td class="num">${formatIDR(m.diff)}</td>
          <td>${mBal ? '<span class="badge-ok">BALANCE</span>' : `<span class="badge-warn">Selisih ${formatIDR(m.diff)}</span>`}</td>
        </tr>
      `;
    }).join('');

    document.getElementById('pbMonthlyTable').innerHTML = `
      <thead>
        <tr>
          <th>Bulan</th>
          <th class="num">Jml Tx</th>
          <th class="num">Penerimaan / Kredit</th>
          <th class="num">Pengeluaran / Debet</th>
          <th class="num">Selisih</th>
          <th>Status</th>
        </tr>
      </thead>
      <tbody>
        ${monthRows}
        <tr style="background:#f1f5f9; font-weight:700;">
          <td>TOTAL</td>
          <td class="num">${rep.count}</td>
          <td class="num">${formatIDR(rep.totalTerima)}</td>
          <td class="num">${formatIDR(rep.totalKeluar)}</td>
          <td class="num">${formatIDR(rep.netDiff)}</td>
          <td>${isBal ? '<span class="badge-ok">BALANCE</span>' : `<span class="badge-err">Selisih ${formatIDR(rep.netDiff)}</span>`}</td>
        </tr>
      </tbody>
    `;

    const filteredBku = q
      ? rep.bkuRows.filter(r => `${formatDateShort(r.date)} ${r.bankLabel} ${r.arsip} ${r.keterangan} ${r.penerimaan} ${r.pengeluaran}`.toLowerCase().includes(q))
      : rep.bkuRows;

    const allFilteredChecked = filteredBku.length > 0 && filteredBku.every(r => state.pbCheckedIds.has(r.id));

    const bkuHtml = filteredBku.map(r => `
      <tr>
        <td class="center no-print"><input type="checkbox" class="pb-row-chk" data-id="${escapeHtml(r.id)}" ${state.pbCheckedIds.has(r.id) ? 'checked' : ''} /></td>
        <td>${r.no}</td>
        <td>${formatDateShort(r.date)}</td>
        <td>${escapeHtml(r.bankLabel)}</td>
        <td>${escapeHtml(r.arsip)}</td>
        <td>${escapeHtml(r.keterangan)}</td>
        <td class="num">${r.penerimaan ? formatIDR(r.penerimaan) : '-'}</td>
        <td class="num">${r.pengeluaran ? formatIDR(r.pengeluaran) : '-'}</td>
        <td class="num"><strong>${formatIDR(r.saldo)}</strong></td>
      </tr>
    `).join('');

    const bkuTotals = filteredBku.reduce(
      (s, r) => ({
        terima: round2(s.terima + r.penerimaan),
        keluar: round2(s.keluar + r.pengeluaran)
      }),
      { terima: 0, keluar: 0 }
    );
    const bkuNet = round2(bkuTotals.terima - bkuTotals.keluar);

    document.getElementById('pbBkuTable').innerHTML = `
      <thead>
        <tr>
          <th class="no-print" style="width:34px; text-align:center;"><input type="checkbox" id="pbCheckAll" ${allFilteredChecked ? 'checked' : ''} title="Pilih semua yang tampil" /></th>
          <th style="width:45px;">No</th>
          <th style="width:92px;">Tanggal</th>
          <th style="width:170px;">Rekening Koran</th>
          <th style="width:110px;">No. Arsip</th>
          <th>Uraian / Keterangan</th>
          <th class="num" style="width:135px;">Penerimaan (Kredit)</th>
          <th class="num" style="width:135px;">Pengeluaran (Debet)</th>
          <th class="num" style="width:140px;">Saldo</th>
        </tr>
      </thead>
      <tbody>
        ${bkuHtml || '<tr><td colspan="9" style="text-align:center; padding:24px;">Tidak ada data pemindahbukuan.</td></tr>'}
        ${filteredBku.length ? `
          <tr style="background:#f1f5f9; font-weight:700;">
            <td class="no-print"></td>
            <td colspan="5">JUMLAH (${filteredBku.length} Baris)</td>
            <td class="num">${formatIDR(bkuTotals.terima)}</td>
            <td class="num">${formatIDR(bkuTotals.keluar)}</td>
            <td class="num">${formatIDR(bkuNet)}</td>
          </tr>
        ` : ''}
      </tbody>
    `;

    const chkAll = document.getElementById('pbCheckAll');
    if (chkAll) {
      chkAll.addEventListener('change', e => {
        if (e.target.checked) {
          filteredBku.forEach(r => state.pbCheckedIds.add(r.id));
        } else {
          filteredBku.forEach(r => state.pbCheckedIds.delete(r.id));
        }
        renderPB();
      });
    }
    document.querySelectorAll('.pb-row-chk').forEach(chk => {
      chk.addEventListener('change', e => {
        const id = e.target.dataset.id;
        if (e.target.checked) state.pbCheckedIds.add(id);
        else state.pbCheckedIds.delete(id);
        updatePbSelectionUI();
      });
    });
    updatePbSelectionUI();
  }

  // VIEW 0: Dashboard & Charts
  function renderDashboard() {
    const ds = state.dataset;
    const yearRekon = computeReconciliation(ds, `${ds.year}-01-01`, ds.maxDate);
    document.getElementById('dashSubtitle').textContent = `Periode 1 Januari ${ds.year} s.d. ${formatDateID(ds.maxDate)} (Sumber: ${state.fileName || 'Excel'})`;

    const isOk = Math.abs(yearRekon.saldoAkhir.finalDiff) < 0.005;
    document.getElementById('dashKpiStrip').innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Saldo Awal Tahun (01/01/${ds.year})</div>
        <div class="kpi-value">Rp ${formatIDR(yearRekon.saldoAwal.kasdaTotal)}</div>
        <div class="kpi-sub"><span class="badge-ok">5 Rekening = Kasda</span></div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Total Penerimaan (Kasda)</div>
        <div class="kpi-value">Rp ${formatIDR(yearRekon.penerimaan.kasdaTotal)}</div>
        <div class="kpi-sub">Akumulasi s.d. ${formatDateShort(ds.maxDate)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Total Pengeluaran (Kasda)</div>
        <div class="kpi-value">Rp ${formatIDR(yearRekon.pengeluaran.kasdaTotal)}</div>
        <div class="kpi-sub">Akumulasi s.d. ${formatDateShort(ds.maxDate)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Saldo Akhir Terkini</div>
        <div class="kpi-value">Rp ${formatIDR(yearRekon.saldoAkhir.kasdaTotal)}</div>
        <div class="kpi-sub">${isOk ? '<span class="badge-ok">NIHIL (Sesuai)</span>' : `<span class="badge-warn">Selisih: ${formatIDR(yearRekon.saldoAkhir.finalDiff)}</span>`}</div>
      </div>
    `;

    // Bank summary table
    const bankTotals = yearRekon.banks.reduce(
      (s, b) => ({
        awal: round2(s.awal + b.awal),
        terima: round2(s.terima + b.terima),
        keluar: round2(s.keluar + b.keluar),
        akhir: round2(s.akhir + b.akhir)
      }),
      { awal: 0, terima: 0, keluar: 0, akhir: 0 }
    );
    document.getElementById('dashBankTable').innerHTML = `
      <thead>
        <tr>
          <th>Rekening Kasda</th>
          <th class="num">Saldo Awal</th>
          <th class="num">Penerimaan (Kredit)</th>
          <th class="num">Pengeluaran (Debet)</th>
          <th class="num">Saldo Akhir</th>
        </tr>
      </thead>
      <tbody>
        ${yearRekon.banks.map(b => `
          <tr>
            <td><strong>${escapeHtml(b.label)}</strong></td>
            <td class="num">${formatIDR(b.awal)}</td>
            <td class="num">${formatIDR(b.terima)}</td>
            <td class="num">${formatIDR(b.keluar)}</td>
            <td class="num"><strong>${formatIDR(b.akhir)}</strong></td>
          </tr>
        `).join('')}
        <tr style="background:#f1f5f9; font-weight:700;">
          <td>JUMLAH 5 REKENING KORAN</td>
          <td class="num">${formatIDR(bankTotals.awal)}</td>
          <td class="num">${formatIDR(bankTotals.terima)}</td>
          <td class="num">${formatIDR(bankTotals.keluar)}</td>
          <td class="num">${formatIDR(bankTotals.akhir)}</td>
        </tr>
      </tbody>
    `;

    if (typeof Chart === 'undefined') return;

    // 1. Monthly Chart (Penerimaan vs Pengeluaran Kasda)
    const months = getPeriodsList('bulanan', ds);
    const mLabels = months.map(m => m.label);
    const mTerima = [];
    const mKeluar = [];
    for (const m of months) {
      let tSum = 0;
      let kSum = 0;
      for (const tx of ds.kasda.transactions) {
        if (tx.date >= m.startDate && tx.date <= m.endDate) {
          tSum = round2(tSum + tx.penerimaan);
          kSum = round2(kSum + tx.pengeluaran);
        }
      }
      mTerima.push(tSum);
      mKeluar.push(kSum);
    }

    if (state.chartMonthlyInst) state.chartMonthlyInst.destroy();
    const ctxM = document.getElementById('chartMonthly').getContext('2d');
    state.chartMonthlyInst = new Chart(ctxM, {
      type: 'bar',
      data: {
        labels: mLabels,
        datasets: [
          { label: 'Penerimaan (Rp)', data: mTerima, backgroundColor: '#0284c7', borderRadius: 4 },
          { label: 'Pengeluaran (Rp)', data: mKeluar, backgroundColor: '#f59e0b', borderRadius: 4 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: 'top' },
          tooltip: {
            callbacks: {
              label: ctx => `${ctx.dataset.label}: Rp ${formatIDR(ctx.parsed.y)}`
            }
          }
        },
        scales: {
          y: {
            ticks: {
              callback: val => `${(val / 1e9).toFixed(0)} M`
            }
          }
        }
      }
    });

    // 2. Per-Bank Chart (Penerimaan vs Pengeluaran)
    const bLabels = yearRekon.banks.map(b => b.label.split(' - ')[1] || b.label);
    const bTerima = yearRekon.banks.map(b => b.terima);
    const bKeluar = yearRekon.banks.map(b => b.keluar);

    if (state.chartBankInst) state.chartBankInst.destroy();
    const ctxB = document.getElementById('chartBank').getContext('2d');
    state.chartBankInst = new Chart(ctxB, {
      type: 'bar',
      data: {
        labels: bLabels,
        datasets: [
          { label: 'Penerimaan / Kredit (Rp)', data: bTerima, backgroundColor: '#059669', borderRadius: 4 },
          { label: 'Pengeluaran / Debet (Rp)', data: bKeluar, backgroundColor: '#dc2626', borderRadius: 4 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: 'top' },
          tooltip: {
            callbacks: {
              label: ctx => `${ctx.dataset.label}: Rp ${formatIDR(ctx.parsed.y)}`
            }
          }
        },
        scales: {
          y: {
            ticks: {
              callback: val => `${(val / 1e9).toFixed(0)} M`
            }
          }
        }
      }
    });
  }

  // VIEW 5: Buku Pembantu Kasda & Rekening Koran
  document.querySelectorAll('#ledgerAccountTabs .tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      state.ledgerAccount = btn.dataset.acc;
      state.ledgerShowAll = false;
      document.querySelectorAll('#ledgerAccountTabs .tab-btn').forEach(b => b.classList.toggle('active', b === btn));
      renderLedger();
    });
  });
  document.getElementById('ledgerStart').addEventListener('change', () => { state.ledgerShowAll = false; renderLedger(); });
  document.getElementById('ledgerEnd').addEventListener('change', () => { state.ledgerShowAll = false; renderLedger(); });
  document.getElementById('ledgerSearch').addEventListener('input', () => { state.ledgerShowAll = false; renderLedger(); });
  document.getElementById('btnExportLedger').addEventListener('click', () => {
    if (!state.dataset) return;
    const { title, headers, aoaRows } = getLedgerData();
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([[title], [], headers, ...aoaRows]);
    XLSX.utils.book_append_sheet(wb, ws, title.slice(0, 31));
    XLSX.writeFile(wb, `${title.replace(/[^a-zA-Z0-9_-]+/g, '_')}.xlsx`);
  });

  function initLedgerDates() {
    const startEl = document.getElementById('ledgerStart');
    const endEl = document.getElementById('ledgerEnd');
    if (!startEl.value) startEl.value = state.dataset.minDate;
    if (!endEl.value) endEl.value = state.dataset.maxDate;
    startEl.min = state.dataset.minDate;
    startEl.max = state.dataset.maxDate;
    endEl.min = state.dataset.minDate;
    endEl.max = state.dataset.maxDate;
  }

  function getLedgerData() {
    const accKey = state.ledgerAccount;
    const start = document.getElementById('ledgerStart').value || state.dataset.minDate;
    const end = document.getElementById('ledgerEnd').value || state.dataset.maxDate;
    const q = document.getElementById('ledgerSearch').value.trim().toLowerCase();

    const isKasda = accKey === 'KASDA';
    const source = isKasda ? state.dataset.kasda : state.dataset.banks[accKey];
    const title = isKasda ? 'Buku Pembantu Kasda (1.1.01.01.01.0001)' : `Rekening Koran ${source.label}`;

    let saldoAwal = source.saldoAwalTahun;
    let totalTerima = 0;
    let totalKeluar = 0;
    const rows = [];

    for (const t of source.transactions) {
      if (t.date < start) {
        saldoAwal = round2(saldoAwal + t.penerimaan - t.pengeluaran);
      } else if (t.date <= end) {
        totalTerima = round2(totalTerima + t.penerimaan);
        totalKeluar = round2(totalKeluar + t.pengeluaran);
        rows.push(t);
      }
    }
    const saldoAkhir = round2(saldoAwal + totalTerima - totalKeluar);

    const filtered = q
      ? rows.filter(t => {
          const txt = isKasda
            ? `${formatDateShort(t.date)} ${t.uraian} ${t.bukti} ${t.skpd} ${t.penerimaan} ${t.pengeluaran}`
            : `${formatDateShort(t.date)} ${t.arsip} ${t.kodeTx} ${t.keterangan} ${t.penerimaan} ${t.pengeluaran}`;
          return txt.toLowerCase().includes(q);
        })
      : rows;

    const headers = isKasda
      ? ['No', 'Tanggal', 'Uraian', 'No. Bukti / SP2D', 'SKPD', 'Penerimaan (Debit)', 'Pengeluaran (Kredit)', 'Saldo']
      : ['No', 'Tanggal', 'No. Arsip', 'Kode TX', 'Keterangan', 'Mutasi Debet (Keluar)', 'Mutasi Kredit (Masuk)', 'Saldo'];

    const aoaRows = filtered.map((t, i) =>
      isKasda
        ? [i + 1, formatDateShort(t.date), t.uraian, t.bukti, t.skpd, t.penerimaan, t.pengeluaran, t.saldo]
        : [i + 1, formatDateShort(t.date), t.arsip, t.kodeTx, t.keterangan, t.pengeluaran, t.penerimaan, t.saldo]
    );

    return { isKasda, title, start, end, saldoAwal, totalTerima, totalKeluar, saldoAkhir, filtered, headers, aoaRows };
  }

  function renderLedger() {
    const d = getLedgerData();
    document.getElementById('ledgerSubtitle').textContent = `${d.title} — Periode ${formatDateShort(d.start)} s.d. ${formatDateShort(d.end)}`;

    document.getElementById('ledgerKpiStrip').innerHTML = `
      <div class="kpi-card"><div class="kpi-label">Saldo Awal (${formatDateShort(d.start)})</div><div class="kpi-value">Rp ${formatIDR(d.saldoAwal)}</div></div>
      <div class="kpi-card"><div class="kpi-label">${d.isKasda ? 'Total Penerimaan (Debit)' : 'Total Mutasi Kredit (Masuk)'}</div><div class="kpi-value">Rp ${formatIDR(d.totalTerima)}</div></div>
      <div class="kpi-card"><div class="kpi-label">${d.isKasda ? 'Total Pengeluaran (Kredit)' : 'Total Mutasi Debet (Keluar)'}</div><div class="kpi-value">Rp ${formatIDR(d.totalKeluar)}</div></div>
      <div class="kpi-card"><div class="kpi-label">Saldo Akhir (${formatDateShort(d.end)})</div><div class="kpi-value">Rp ${formatIDR(d.saldoAkhir)}</div></div>
    `;

    const limit = state.ledgerShowAll ? d.filtered.length : 300;
    const shown = d.filtered.slice(0, limit);

    const bodyHtml = shown.map((t, i) => d.isKasda ? `
      <tr>
        <td>${i + 1}</td>
        <td>${formatDateShort(t.date)}</td>
        <td>${escapeHtml(t.uraian)}</td>
        <td>${escapeHtml(t.bukti)}</td>
        <td>${escapeHtml(t.skpd)}</td>
        <td class="num">${t.penerimaan ? formatIDR(t.penerimaan) : '-'}</td>
        <td class="num">${t.pengeluaran ? formatIDR(t.pengeluaran) : '-'}</td>
        <td class="num"><strong>${formatIDR(t.saldo)}</strong></td>
      </tr>
    ` : `
      <tr>
        <td>${i + 1}</td>
        <td>${formatDateShort(t.date)}</td>
        <td>${escapeHtml(t.arsip)}</td>
        <td>${escapeHtml(t.kodeTx)}</td>
        <td>${escapeHtml(t.keterangan)}</td>
        <td class="num">${t.pengeluaran ? formatIDR(t.pengeluaran) : '-'}</td>
        <td class="num">${t.penerimaan ? formatIDR(t.penerimaan) : '-'}</td>
        <td class="num"><strong>${formatIDR(t.saldo)}</strong></td>
      </tr>
    `).join('');

    document.getElementById('ledgerTable').innerHTML = `
      <thead><tr>${d.headers.map((h, idx) => `<th class="${idx >= 5 ? 'num' : ''}">${escapeHtml(h)}</th>`).join('')}</tr></thead>
      <tbody>${bodyHtml || '<tr><td colspan="8" style="text-align:center;padding:24px;">Tidak ada transaksi pada rentang ini.</td></tr>'}</tbody>
    `;

    const noteEl = document.getElementById('ledgerFooterNote');
    if (d.filtered.length > limit) {
      noteEl.innerHTML = `<span>Menampilkan ${limit} dari ${d.filtered.length.toLocaleString('id-ID')} transaksi.</span><button type="button" class="btn btn-outline btn-sm" id="btnLedgerShowAll">Tampilkan Semua (${d.filtered.length.toLocaleString('id-ID')})</button>`;
      document.getElementById('btnLedgerShowAll').addEventListener('click', () => { state.ledgerShowAll = true; renderLedger(); });
    } else {
      noteEl.innerHTML = `<span>Total: ${d.filtered.length.toLocaleString('id-ID')} transaksi.</span>`;
    }
  }

  // VIEW 6: Impor PDF / Foto Rekening Koran via Gemini Vision
  const scanParsedRows = [];

  document.getElementById('scanGeminiKey').addEventListener('change', e => {
    localStorage.setItem(STORAGE_GEMINI_KEY, e.target.value.trim());
  });

  function mapAccountNumberToSheet(accNumStr) {
    const clean = String(accNumStr || '').replace(/\s+/g, '');
    if (clean.includes('3020106013783')) return { sheetName: 'RKUD', bankTag: 'RKUD' };
    if (clean.includes('3020106000052')) return { sheetName: 'OTSUS UMUM', bankTag: 'OTSUS_UMUM' };
    if (clean.includes('3020106000063')) return { sheetName: 'OTSUS KHUSUS', bankTag: 'OTSUS_KHUSUS' };
    if (clean.includes('3020106000122')) return { sheetName: 'DTI', bankTag: 'DTI' };
    if (clean.includes('3020106000096')) return { sheetName: 'DBH MIGAS OTSUS', bankTag: 'DBH_MIGAS' };
    return { sheetName: 'RKUD', bankTag: 'RKUD' };
  }

  async function callGeminiVisionOnImage(apiKey, base64Data, mimeType, progEl) {
    const prompt = `Ekstrak tabel transaksi REKENING KORAN GIRO BANK PAPUA pada gambar ini (jika gambar terbalik/180 derajat, tetap baca dengan benar).
Kembalikan JSON valid dengan format persis berikut:
{
  "no_rekening": "3020106013783",
  "rows": [
    {
      "no": 1,
      "tgl": "22/12/2026",
      "arsip": "SIPD853075",
      "kode": "199",
      "keterangan": "92.07/04.0/000546/LS/4.01.0.00.0.00.01.0000/PPR1/12/2026",
      "mutasi": 48000000.00,
      "dk": "D",
      "saldo": 9771100783.39,
      "userid": "SIPD1",
      "cab": "100"
    }
  ]
}
Aturan:
- Mutasi dan saldo harus berupa angka desimal (tanpa pemisah ribuan koma).
- dk adalah "D" (Debet/Keluar) atau "K" (Kredit/Masuk).
- Jangan masukkan baris SALDO AWAL atau ringkasan footer MUTASI DB/MUTASI KR.`;

    const models = ['gemini-3.5-flash-lite', 'gemini-2.5-flash-lite', 'gemini-2.0-flash'];
    const waitMs = ms => new Promise(r => setTimeout(r, ms));
    let lastErr = 'Gagal memanggil Gemini API';

    for (let attempt = 0; attempt < 5; attempt++) {
      const model = models[attempt % models.length];
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(apiKey)}`;
      try {
        const resp = await fetch(url, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            contents: [{
              parts: [
                { text: prompt },
                { inline_data: { mime_type: mimeType, data: base64Data } }
              ]
            }],
            generationConfig: { response_mime_type: 'application/json', temperature: 0 }
          })
        });
        const json = await resp.json();
        if (resp.ok) {
          const txt = json.candidates?.[0]?.content?.parts?.[0]?.text || '{}';
          return JSON.parse(txt);
        }
        lastErr = json.error?.message || `HTTP ${resp.status}`;
        const transient = resp.status === 429 || resp.status === 503 || /high demand|overloaded|try again/i.test(lastErr);
        if (!transient && attempt >= 2) break;
      } catch (e) {
        lastErr = e.message;
      }
      const delay = (attempt + 1) * 2500;
      if (progEl) progEl.textContent = `Server AI padat, mencoba ulang otomatis (${attempt + 1}/5)...`;
      await waitMs(delay);
    }
    throw new Error(lastErr);
  }

  document.getElementById('btnStartScan').addEventListener('click', async () => {
    const apiKey = document.getElementById('scanGeminiKey').value.trim();
    const files = Array.from(document.getElementById('scanFileInput').files || []);
    if (!apiKey) { alert('Masukkan Gemini API Key terlebih dahulu.'); return; }
    if (!files.length) { alert('Pilih minimal 1 file PDF atau Foto rekening koran.'); return; }
    localStorage.setItem(STORAGE_GEMINI_KEY, apiKey);

    scanParsedRows.length = 0;
    const prog = document.getElementById('scanProgressText');
    const btnScan = document.getElementById('btnStartScan');
    const btnSave = document.getElementById('btnSaveScanToSheet');
    btnScan.disabled = true;
    btnSave.disabled = true;

    try {
      const imageTasks = [];
      for (const file of files) {
        if (file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf')) {
          if (typeof pdfjsLib === 'undefined') throw new Error('Library pdf.js belum termuat.');
          pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
          const buf = await file.arrayBuffer();
          const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
          for (let p = 1; p <= pdf.numPages; p++) {
            prog.textContent = `Merender halaman PDF ${p}/${pdf.numPages}...`;
            const page = await pdf.getPage(p);
            const vp = page.getViewport({ scale: 1.8 });
            const canvas = document.createElement('canvas');
            canvas.width = vp.width;
            canvas.height = vp.height;
            await page.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
            const dataUrl = canvas.toDataURL('image/jpeg', 0.88);
            imageTasks.push({ label: `${file.name} (Hal ${p})`, mime: 'image/jpeg', base64: dataUrl.split(',')[1] });
          }
        } else {
          const base64 = await new Promise(resolve => {
            const r = new FileReader();
            r.onload = () => resolve(r.result.split(',')[1]);
            r.readAsDataURL(file);
          });
          imageTasks.push({ label: file.name, mime: file.type || 'image/jpeg', base64 });
        }
      }

      let lastAcc = '3020106013783';
      for (let i = 0; i < imageTasks.length; i++) {
        const task = imageTasks[i];
        prog.textContent = `Membaca ${task.label} (${i + 1}/${imageTasks.length})...`;
        const parsed = await callGeminiVisionOnImage(apiKey, task.base64, task.mime, prog);
        if (parsed.no_rekening) lastAcc = parsed.no_rekening;
        const target = mapAccountNumberToSheet(parsed.no_rekening || lastAcc);
        for (const r of (parsed.rows || [])) {
          const isD = String(r.dk || 'D').toUpperCase().startsWith('D');
          const amt = Number(r.mutasi) || 0;
          scanParsedRows.push({
            sheetName: target.sheetName,
            bankTag: target.bankTag,
            tgl: r.tgl || '',
            arsip: r.arsip || '',
            kode: r.kode || '',
            keterangan: r.keterangan || '',
            debet: isD ? amt : 0,
            kredit: !isD ? amt : 0,
            saldo: Number(r.saldo) || 0,
            userid: r.userid || '',
            cab: r.cab || ''
          });
        }
      }

      // Render summary & preview
      const bySheet = new Map();
      for (const r of scanParsedRows) {
        if (!bySheet.has(r.sheetName)) bySheet.set(r.sheetName, { count: 0, debet: 0, kredit: 0 });
        const acc = bySheet.get(r.sheetName);
        acc.count++;
        acc.debet = round2(acc.debet + r.debet);
        acc.kredit = round2(acc.kredit + r.kredit);
      }

      const sumCard = document.getElementById('scanSummaryCard');
      sumCard.style.display = 'block';
      sumCard.innerHTML = `
        <h3 style="margin:0 0 8px; font-size:15px;">Ringkasan Hasil Pembacaan per Rekening (${scanParsedRows.length} baris)</h3>
        <table class="data-table">
          <thead><tr><th>Sheet Tujuan</th><th class="num">Jml Baris</th><th class="num">Total Mutasi Debet</th><th class="num">Total Mutasi Kredit</th></tr></thead>
          <tbody>
            ${Array.from(bySheet.entries()).map(([s, v]) => `<tr><td><strong>${escapeHtml(s)}</strong></td><td class="num">${v.count}</td><td class="num">${formatIDR(v.debet)}</td><td class="num">${formatIDR(v.kredit)}</td></tr>`).join('')}
          </tbody>
        </table>
      `;

      document.getElementById('scanPreviewCard').style.display = 'block';
      document.getElementById('scanPreviewTable').innerHTML = `
        <thead><tr><th>Sheet Tujuan</th><th>Tanggal</th><th>No. Arsip</th><th>Keterangan</th><th class="num">Debet</th><th class="num">Kredit</th><th class="num">Saldo</th></tr></thead>
        <tbody>${scanParsedRows.map(r => `<tr><td><strong>${escapeHtml(r.sheetName)}</strong></td><td>${escapeHtml(r.tgl)}</td><td>${escapeHtml(r.arsip)}</td><td>${escapeHtml(r.keterangan)}</td><td class="num">${r.debet ? formatIDR(r.debet) : '-'}</td><td class="num">${r.kredit ? formatIDR(r.kredit) : '-'}</td><td class="num">${formatIDR(r.saldo)}</td></tr>`).join('')}</tbody>
      `;

      prog.textContent = `Selesai! ${scanParsedRows.length} transaksi siap disimpan.`;
      btnSave.disabled = scanParsedRows.length === 0;
    } catch (err) {
      alert('Gagal membaca dokumen: ' + err.message);
      prog.textContent = 'Error: ' + err.message;
    } finally {
      btnScan.disabled = false;
    }
  });

  document.getElementById('btnSaveScanToSheet').addEventListener('click', async () => {
    if (!scanParsedRows.length) return;
    const prog = document.getElementById('scanProgressText');
    const btnSave = document.getElementById('btnSaveScanToSheet');
    btnSave.disabled = true;

    try {
      const grouped = new Map();
      for (const r of scanParsedRows) {
        const key = `${r.sheetName}|${r.bankTag}`;
        if (!grouped.has(key)) grouped.set(key, []);
        grouped.get(key).push(r);
      }
      const msgs = [];
      for (const [key, rows] of grouped.entries()) {
        const [sheetName, bankTag] = key.split('|');
        prog.textContent = `Menyimpan ke sheet ${sheetName}...`;
        const resp = await fetch(DEFAULT_GAS_URL, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'appendBankScan', sheetName, bankTag, rows })
        });
        const res = await resp.json();
        if (!res.success) throw new Error(res.message || 'Gagal menyimpan');
        msgs.push(`${sheetName}: +${res.inserted} baru (${res.skipped} duplikat dilewati)`);
      }
      alert('Berhasil disimpan ke Google Sheets!\n\n' + msgs.join('\n'));
      prog.textContent = 'Tersimpan! Memuat ulang data...';
      await loadFromGasApi();
    } catch (err) {
      alert('Gagal menyimpan ke Google Sheets: ' + err.message);
      btnSave.disabled = false;
    }
  });

  // VIEW 7: Settings
  function fillSettingsForm() {
    const p = state.pejabat;
    document.getElementById('cfgBudNama').value = p.budNama || '';
    document.getElementById('cfgBudNip').value = p.budNip || '';
    document.getElementById('cfgBudAlamat').value = p.budAlamat || '';
    document.getElementById('cfgKuasaNama').value = p.kuasaNama || '';
    document.getElementById('cfgKuasaNip').value = p.kuasaNip || '';
    document.getElementById('cfgKuasaAlamat').value = p.kuasaAlamat || '';
    document.getElementById('cfgBankNama').value = p.bankNama || '';
    document.getElementById('cfgBankAlamat').value = p.bankAlamat || '';
    document.getElementById('cfgBankPejabat').value = p.bankPejabat || '';
    document.getElementById('cfgBankJabatan').value = p.bankJabatan || '';
    document.getElementById('cfgTempat').value = p.tempat || '';
    document.getElementById('cfgTglBa').value = p.tglBa || '';
    document.getElementById('cfgJamBa').value = p.jamBa || '';
  }

  document.getElementById('btnSaveSettings').addEventListener('click', () => {
    state.pejabat = {
      budNama: document.getElementById('cfgBudNama').value.trim(),
      budNip: document.getElementById('cfgBudNip').value.trim(),
      budAlamat: document.getElementById('cfgBudAlamat').value.trim(),
      kuasaNama: document.getElementById('cfgKuasaNama').value.trim(),
      kuasaNip: document.getElementById('cfgKuasaNip').value.trim(),
      kuasaAlamat: document.getElementById('cfgKuasaAlamat').value.trim(),
      bankNama: document.getElementById('cfgBankNama').value.trim(),
      bankAlamat: document.getElementById('cfgBankAlamat').value.trim(),
      bankPejabat: document.getElementById('cfgBankPejabat').value.trim(),
      bankJabatan: document.getElementById('cfgBankJabatan').value.trim(),
      tempat: document.getElementById('cfgTempat').value.trim(),
      tglBa: document.getElementById('cfgTglBa').value.trim(),
      jamBa: document.getElementById('cfgJamBa').value.trim()
    };
    savePejabat();
    alert('Pengaturan pejabat & format BA berhasil disimpan.');
  });

  document.getElementById('btnResetSettings').addEventListener('click', () => {
    state.pejabat = { ...DEFAULT_PEJABAT };
    savePejabat();
    fillSettingsForm();
  });

  async function loadFromGasApi() {
    const titleEl = document.getElementById('fileStatusTitle');
    const subEl = document.getElementById('fileStatusSub');
    titleEl.textContent = 'Memuat Google Sheets...';
    subEl.textContent = 'Mengambil data dari GAS...';
    try {
      const resp = await fetch(`${DEFAULT_GAS_URL}?action=dataset`, { method: 'GET', redirect: 'follow' });
      const res = await resp.json();
      if (!res || !res.success) {
        titleEl.textContent = 'Sheet Belum Siap';
        subEl.textContent = res ? res.message : 'Unggah file Excel atau cek GAS';
        return;
      }
      state.dataset = res.dataset;
      state.fileName = res.spreadsheetName || 'Google Sheets';
      state.customStart = `${res.dataset.year}-01-01`;
      state.customEnd = res.dataset.maxDate;
      if (res.pejabat && Object.keys(res.pejabat).length) {
        state.pejabat = { ...DEFAULT_PEJABAT, ...res.pejabat };
      }
      if (res.manualSelisihMap && Object.keys(res.manualSelisihMap).length) {
        state.manualSelisihMap = res.manualSelisihMap;
      }
      if (Array.isArray(res.pbExcludedIds) && res.pbExcludedIds.length) {
        state.pbExcludedIds = res.pbExcludedIds;
      }

      titleEl.textContent = 'Terhubung Google Sheets';
      subEl.textContent = state.fileName;
      const bankRows = BANK_ACCOUNTS.reduce((s, a) => s + res.dataset.banks[a.key].transactions.length, 0);
      document.getElementById('dataSummaryBox').style.display = 'flex';
      document.getElementById('sumDateRange').textContent = `${formatDateShort(res.dataset.minDate)} - ${formatDateShort(res.dataset.maxDate)}`;
      document.getElementById('sumKasdaCount').textContent = res.dataset.kasda.transactions.length.toLocaleString('id-ID');
      document.getElementById('sumBankCount').textContent = bankRows.toLocaleString('id-ID');

      emptyState.style.display = 'none';
      const periods = getPeriodsList('bulanan', res.dataset);
      const okt = periods.find(p => p.label === 'Oktober');
      state.periodMode = 'bulanan';
      state.selectedPeriodKey = okt ? okt.key : (periods[periods.length - 1]?.key || null);
      switchView('ba');
    } catch (err) {
      console.warn('GAS fetch gagal:', err);
      titleEl.textContent = 'Gagal Konek Google Sheets';
      subEl.textContent = 'Pastikan Deployment GAS disetel Akses: "Siapa saja" (Anyone), atau pilih file .xlsx.';
    }
  }

  // Auto-load from Google Sheets when opened
  loadFromGasApi();
})();
