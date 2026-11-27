(function () {
  'use strict';

  const csrfMeta = document.querySelector('meta[name="csrf-token"]');
  const maxMbMeta = document.querySelector('meta[name="max-upload-mb"]');
  const CSRF_TOKEN = csrfMeta ? csrfMeta.getAttribute('content') || '' : '';
  const MAX_UPLOAD_MB = maxMbMeta ? parseInt(maxMbMeta.getAttribute('content') || '100', 10) || 100 : 100;
  const MAX_UPLOAD_BYTES = MAX_UPLOAD_MB * 1024 * 1024;

  let selectedDirection = null;
  let pendingDirection = null;
  let ceisaFiles = [];
  let itFiles = [];
  let reconResult = null;
  let activeTab = 'needAdd';
  let currentPage = 1;
  let pageSize = 20;
  let discrepancyFilter = 'all';
  let bcFilter = 'all';
  let sortMode = 'default';
  let filteredList = [];

  const TAB_CONFIG = {
    needAdd: { tabId: 'tabNeedAdd', tableId: 'tblNeedAdd', sourceKey: 'perlu_ditambah_docs' },
    discrepancy: { tabId: 'tabDiscrepancy', tableId: 'tblDiscrepancy', sourceKey: 'perlu_diperbaiki_items' },
    waiting: { tabId: 'tabWaiting', tableId: 'tblWaiting', sourceKey: 'menunggu_ceisa_docs' },
    unmatchedIt: { tabId: 'tabUnmatchedIt', tableId: 'tblUnmatchedIt', sourceKey: 'unmatched_it_docs' },
  };

  /* Safe DOM Helper (zero innerHTML usage) */
  function el(tag, opts = {}, ...children) {
    const node = document.createElement(tag);
    if (opts.className) node.className = opts.className;
    if (opts.attrs) {
      Object.entries(opts.attrs).forEach(([k, v]) => {
        if (v !== null && v !== undefined) node.setAttribute(k, String(v));
      });
    }
    if (opts.on) {
      Object.entries(opts.on).forEach(([evt, fn]) => node.addEventListener(evt, fn));
    }
    children.flat().forEach(ch => {
      if (ch === null || ch === undefined || ch === false) return;
      node.appendChild(typeof ch === 'string' || typeof ch === 'number' ? document.createTextNode(String(ch)) : ch);
    });
    return node;
  }

  function formatNumber(num) {
    if (num === null || num === undefined) return '0';
    return Number(num).toLocaleString('id-ID', { maximumFractionDigits: 4 });
  }

  function formatCurrency(num) {
    if (num === null || num === undefined) return '0';
    return Number(num).toLocaleString('id-ID', { minimumFractionDigits: 0, maximumFractionDigits: 2 });
  }

  function formatBytes(bytes) {
    if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
    return `${(bytes / 1024).toFixed(1)} KB`;
  }

  function showBanner(msg, type = 'info') {
    const banner = document.getElementById('appBanner');
    banner.className = `banner visible banner-${type}`;
    document.getElementById('appBannerMsg').textContent = msg;
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function clearBanner() {
    const banner = document.getElementById('appBanner');
    banner.className = 'banner';
    document.getElementById('appBannerMsg').textContent = '';
  }

  function switchView(view) {
    if (view === 'results' && !reconResult) return;
    clearBanner();
    const isResults = (view === 'results');
    document.getElementById('uploadView').classList.toggle('is-hidden', isResults);
    document.getElementById('resultsView').classList.toggle('is-hidden', !isResults);
    document.getElementById('appMain').classList.toggle('is-wide', isResults);
    window.scrollTo({ top: 0 });
  }

  function requestDirectionSwitch(dir) {
    if (selectedDirection === dir) return;
    if (selectedDirection && (ceisaFiles.length > 0 || itFiles.length > 0)) {
      pendingDirection = dir;
      const label = dir === 'masuk' ? 'Masuk' : 'Keluar';
      document.getElementById('dirSwitchMsg').textContent =
        `Beralih ke mode ${label} akan mengosongkan file yang sudah dipilih.`;
      document.getElementById('dirSwitchBanner').classList.add('visible');
      return;
    }
    applyDirection(dir);
  }

  function confirmDirectionSwitch() {
    if (!pendingDirection) return;
    const target = pendingDirection;
    pendingDirection = null;
    document.getElementById('dirSwitchBanner').classList.remove('visible');
    clearFiles('ceisa');
    clearFiles('it');
    applyDirection(target);
  }

  function cancelDirectionSwitch() {
    pendingDirection = null;
    document.getElementById('dirSwitchBanner').classList.remove('visible');
  }

  function applyDirection(dir) {
    selectedDirection = dir;
    pendingDirection = null;
    document.getElementById('dirSwitchBanner').classList.remove('visible');

    const isMasuk = (dir === 'masuk');
    document.getElementById('dirMasuk').classList.toggle('active', isMasuk);
    document.getElementById('dirKeluar').classList.toggle('active', !isMasuk);
    document.getElementById('dirMasuk').setAttribute('aria-pressed', String(isMasuk));
    document.getElementById('dirKeluar').setAttribute('aria-pressed', String(!isMasuk));

    document.getElementById('dirScopeHint').textContent = isMasuk
      ? 'Mode Masuk aktif · CEISA: BC 4.0, BC 2.7, BC 2.3'
      : 'Mode Keluar aktif · CEISA: BC 4.1, BC 3.0, BC 2.7, BC 2.5';
    document.getElementById('itZoneTitle').textContent = isMasuk
      ? 'IT Inventory (Pemasukan)'
      : 'IT Inventory (Pengeluaran)';

    checkCanSubmit();
  }

  function resetFileInput(type) {
    const input = document.getElementById(type === 'ceisa' ? 'inputCeisa' : 'inputIt');
    if (input) input.value = '';
  }

  function mergeUniqueFiles(existing, incoming) {
    const seen = new Set(existing.map(f => `${f.name}::${f.size}`));
    const merged = [...existing];
    incoming.forEach(f => {
      const key = `${f.name}::${f.size}`;
      if (!seen.has(key)) {
        seen.add(key);
        merged.push(f);
      }
    });
    return merged;
  }

  function handleFileChange(type, fileList, inputEl) {
    const expectedExt = type === 'ceisa' ? '.xlsx' : '.xls';
    const label = type === 'ceisa' ? 'CEISA' : 'IT Inventory';
    const allFiles = Array.from(fileList);

    const lockFiles = allFiles.filter(f => f.name.startsWith('~$'));
    const nonLockFiles = allFiles.filter(f => !f.name.startsWith('~$'));
    const validFiles = nonLockFiles.filter(f => f.name.toLowerCase().endsWith(expectedExt));
    const invalidFiles = nonLockFiles.filter(f => !f.name.toLowerCase().endsWith(expectedExt));

    const warnings = [];
    if (lockFiles.length > 0) {
      warnings.push(`File kunci sementara Excel (~$) dilewati: ${lockFiles.map(f => f.name).join(', ')}`);
    }
    if (invalidFiles.length > 0) {
      warnings.push(`File ${label} harus berekstensi ${expectedExt}. Dilewati: ${invalidFiles.map(f => f.name).join(', ')}`);
    }
    if (warnings.length > 0) {
      showBanner(warnings.join(' | '), 'warning');
    } else {
      clearBanner();
    }

    if (validFiles.length > 0) {
      if (type === 'ceisa') {
        ceisaFiles = mergeUniqueFiles(ceisaFiles, validFiles);
        renderFiles('listCeisa', ceisaFiles, 'ceisa');
      } else {
        itFiles = mergeUniqueFiles(itFiles, validFiles);
        renderFiles('listIt', itFiles, 'it');
      }
    }
    if (inputEl) inputEl.value = '';
    checkCanSubmit();
  }

  function renderFiles(containerId, list, type) {
    const container = document.getElementById(containerId);
    container.replaceChildren();
    if (list.length === 0) {
      container.classList.add('is-hidden');
      return;
    }

    container.classList.remove('is-hidden');
    const totalSize = list.reduce((sum, f) => sum + f.size, 0);

    const head = el('div', { className: 'file-list-head' },
      el('span', { className: 'num' }, `${list.length} file (${formatBytes(totalSize)})`),
      el('button', {
        className: 'file-list-clear',
        attrs: { type: 'button' },
        on: { click: (e) => { e.stopPropagation(); clearFiles(type); } }
      }, 'Kosongkan')
    );

    const rowsBox = el('div', { className: 'file-list-rows' });
    list.forEach((f, idx) => {
      rowsBox.appendChild(el('div', { className: 'file-row' },
        el('span', { className: 'file-row-name', attrs: { title: f.name } }, f.name),
        el('span', { className: 'file-row-size num' }, formatBytes(f.size)),
        el('button', {
          className: 'file-row-del',
          attrs: { type: 'button', 'aria-label': `Hapus ${f.name}` },
          on: { click: (e) => { e.stopPropagation(); removeFile(type, idx); } }
        }, '\u00d7')
      ));
    });

    container.appendChild(head);
    container.appendChild(rowsBox);
  }

  function removeFile(type, idx) {
    if (type === 'ceisa') {
      ceisaFiles.splice(idx, 1);
      renderFiles('listCeisa', ceisaFiles, 'ceisa');
    } else {
      itFiles.splice(idx, 1);
      renderFiles('listIt', itFiles, 'it');
    }
    resetFileInput(type);
    checkCanSubmit();
  }

  function clearFiles(type) {
    if (type === 'ceisa') {
      ceisaFiles = [];
      renderFiles('listCeisa', ceisaFiles, 'ceisa');
    } else {
      itFiles = [];
      renderFiles('listIt', itFiles, 'it');
    }
    resetFileInput(type);
    checkCanSubmit();
  }

  function updateBatchMeter() {
    const all = [...ceisaFiles, ...itFiles];
    const totalBytes = all.reduce((sum, f) => sum + f.size, 0);
    const mb = (totalBytes / (1024 * 1024)).toFixed(2);
    const meter = document.getElementById('batchMeter');
    meter.textContent = `${all.length} file \u00b7 ${mb} MB / ${MAX_UPLOAD_MB} MB`;
    meter.classList.toggle('warn', totalBytes > MAX_UPLOAD_BYTES * 0.8 && totalBytes <= MAX_UPLOAD_BYTES);
    meter.classList.toggle('over', totalBytes > MAX_UPLOAD_BYTES);
    return totalBytes;
  }

  function checkCanSubmit() {
    const totalBytes = updateBatchMeter();
    const btn = document.getElementById('btnRun');
    btn.disabled = (!selectedDirection || ceisaFiles.length === 0 || itFiles.length === 0 || totalBytes > MAX_UPLOAD_BYTES);
    if (totalBytes > MAX_UPLOAD_BYTES) {
      showBanner(`Total ukuran file melebihi batas ${MAX_UPLOAD_MB} MB.`, 'error');
    }
  }

  async function submitReconciliation() {
    if (!selectedDirection) {
      showBanner('Pilih mode Masuk atau Keluar terlebih dahulu.', 'warning');
      return;
    }
    if (ceisaFiles.length === 0 || itFiles.length === 0) {
      showBanner('Unggah minimal 1 file CEISA (.xlsx) dan 1 file IT Inventory (.xls).', 'warning');
      return;
    }

    clearBanner();
    showLoading('Memproses rekonsiliasi...', `${ceisaFiles.length} file CEISA dan ${itFiles.length} file IT Inventory`);
    const fd = new FormData();
    fd.append('direction', selectedDirection);
    ceisaFiles.forEach(f => fd.append('ceisa_files', f));
    itFiles.forEach(f => fd.append('it_files', f));

    const stageTimer = setTimeout(() => {
      const sub = document.getElementById('loadingSub');
      if (sub) sub.textContent = 'Mencocokkan nomor daftar, barang, quantity, dan nilai...';
    }, 600);

    try {
      const res = await fetch('/api/upload-and-reconcile', {
        method: 'POST',
        headers: { 'X-CSRF-Token': CSRF_TOKEN },
        body: fd,
      });
      clearTimeout(stageTimer);
      if (res.status === 401) {
        window.location.href = '/login';
        return;
      }
      if (!res.ok) {
        let errMsg = 'Gagal memproses file';
        const errText = await res.text();
        try {
          const parsed = JSON.parse(errText);
          errMsg = parsed.error || errMsg;
        } catch (_) {
          errMsg = `HTTP ${res.status}`;
        }
        throw new Error(errMsg);
      }
      const data = await res.json();
      reconResult = data;
      if (data.job_id) {
        const btnDl = document.getElementById('btnDownloadExcel');
        if (btnDl) btnDl.href = `/api/export-excel?job_id=${encodeURIComponent(data.job_id)}`;
      }
      hideLoading();
      showResults(data);
    } catch (err) {
      clearTimeout(stageTimer);
      hideLoading();
      showBanner(`Gagal melakukan rekonsiliasi: ${err.message}`, 'error');
    }
  }

  function showResults(data) {
    switchView('results');

    const s = data.summary;
    const modeTag = document.getElementById('resModeTag');
    if (s.direction && s.direction !== 'AUTO') {
      modeTag.textContent = s.direction;
      modeTag.classList.add('visible');
    } else {
      modeTag.textContent = '';
      modeTag.classList.remove('visible');
    }

    const totalGroups = s.total_ceisa_item_groups !== undefined ? s.total_ceisa_item_groups : s.total_ceisa_items;
    const parts = [
      `${s.accuracy_rate}% selaras`,
      `${formatNumber(s.matched_docs_count)}/${formatNumber(s.total_ceisa_docs)} dok cocok`,
      `${formatNumber(s.matched_items_count)}/${formatNumber(totalGroups)} item cocok`,
    ];
    if (s.timestamp) parts.push(s.timestamp);
    document.getElementById('resSummaryLine').textContent = parts.join(' \u00b7 ');

    document.getElementById('valNeedAdd').textContent = formatNumber(s.perlu_ditambah_docs_count);
    document.getElementById('valDiscrepancy').textContent = formatNumber(s.perlu_diperbaiki_items_count);
    document.getElementById('valWaiting').textContent = formatNumber(s.menunggu_ceisa_docs_count);
    document.getElementById('valUnmatchedIt').textContent = formatNumber(s.unmatched_it_docs_count);

    setTab('needAdd');
  }

  function populateBcFilter(rawList) {
    const sel = document.getElementById('bcFilterSelect');
    sel.replaceChildren();
    sel.appendChild(el('option', { attrs: { value: 'all' } }, 'Semua BC'));
    const types = Array.from(new Set(rawList.map(x => x.doc_type).filter(Boolean))).sort();
    types.forEach(t => {
      sel.appendChild(el('option', { attrs: { value: t } }, t));
    });
    bcFilter = 'all';
    sel.value = 'all';
  }

  function setTab(tabName) {
    activeTab = tabName;
    currentPage = 1;
    discrepancyFilter = 'all';
    sortMode = 'default';
    document.getElementById('sortSelect').value = 'default';
    document.getElementById('discrepancyFilterSelect').value = 'all';
    document.getElementById('discrepancyFilterSelect').classList.toggle('is-hidden', tabName !== 'discrepancy');

    document.querySelectorAll('#resultTabs .tab-btn').forEach(btn => {
      const isTarget = btn.dataset.tab === tabName;
      btn.classList.toggle('active', isTarget);
      btn.setAttribute('aria-selected', String(isTarget));
    });
    Object.values(TAB_CONFIG).forEach(cfg => {
      document.getElementById(cfg.tableId).classList.add('is-hidden');
    });
    document.querySelectorAll('.sort-discrepancy-only').forEach(opt => {
      const hideOpt = (tabName !== 'discrepancy');
      opt.hidden = hideOpt;
      opt.disabled = hideOpt;
    });

    const cfg = TAB_CONFIG[tabName];
    if (cfg) {
      document.getElementById(cfg.tableId).classList.remove('is-hidden');
    }

    document.getElementById('tableSearch').value = '';
    populateBcFilter(getSourceList());
    applyFilterAndRender();
  }

  function resetTableFilters() {
    document.getElementById('tableSearch').value = '';
    bcFilter = 'all';
    document.getElementById('bcFilterSelect').value = 'all';
    sortMode = 'default';
    document.getElementById('sortSelect').value = 'default';
    discrepancyFilter = 'all';
    document.getElementById('discrepancyFilterSelect').value = 'all';
    currentPage = 1;
    applyFilterAndRender();
  }

  function getSourceList() {
    if (!reconResult) return [];
    const cfg = TAB_CONFIG[activeTab];
    return cfg ? (reconResult[cfg.sourceKey] || []) : [];
  }

  function getDiffFields(itm) {
    if (Array.isArray(itm.diff_fields) && itm.diff_fields.length > 0) {
      return itm.diff_fields;
    }
    const fields = [];
    if (Math.abs(Number(itm.delta_qty || 0)) > 0.0001) fields.push('qty');
    const cVal = String(itm.valuta || 'IDR').toUpperCase();
    const iVal = String(itm.valuta_it || cVal).toUpperCase();
    const tol = (cVal === 'IDR' && iVal === 'IDR') ? 100 : 1;
    if (Math.abs(Number(itm.delta_nilai || 0)) > tol || cVal !== iVal) fields.push('nilai');
    if (itm.satuan_ceisa && itm.satuan_it && itm.satuan_ceisa !== itm.satuan_it) fields.push('satuan');
    return fields.length > 0 ? fields : ['qty', 'nilai', 'satuan'];
  }

  function getSearchableText(item) {
    const parts = [
      item.doc_type,
      item.nomor_daftar,
      item.tanggal_daftar,
      item.nomor_aju,
      item.entitas,
      item.kode_barang,
      item.nama_barang,
      item.status_badge,
      item.rekomendasi,
      item.bpb_no,
      item.direction,
      item.flag,
      item.valuta,
      item.valuta_it,
    ];
    if (Array.isArray(item.items)) {
      item.items.forEach(sub => {
        parts.push(sub.kode_barang, sub.item_code, sub.nama_barang, sub.item_name);
      });
    }
    return parts.filter(Boolean).join(' ').toLowerCase();
  }

  function applyFilterAndRender() {
    const q = document.getElementById('tableSearch').value.toLowerCase().trim();
    let list = [...getSourceList()];

    if (bcFilter !== 'all') {
      list = list.filter(item => item.doc_type === bcFilter);
    }

    if (activeTab === 'discrepancy' && discrepancyFilter !== 'all') {
      list = list.filter(item => {
        if (discrepancyFilter === 'ITEM_PERLU_DITAMBAH' || discrepancyFilter === 'ITEM_TIDAK_ADA_DI_CEISA') {
          return item.kategori === discrepancyFilter;
        }
        return item.kategori === 'SELISIH_QTY_NILAI' && getDiffFields(item).includes(discrepancyFilter);
      });
    }

    if (q) {
      list = list.filter(item => getSearchableText(item).includes(q));
    }

    if (sortMode === 'doc_asc') {
      list.sort((a, b) => String(a.nomor_daftar || '').localeCompare(String(b.nomor_daftar || '')));
    } else if (sortMode === 'date_desc') {
      list.sort((a, b) => String(b.tanggal_daftar || '').localeCompare(String(a.tanggal_daftar || '')));
    } else if (sortMode === 'date_asc') {
      list.sort((a, b) => String(a.tanggal_daftar || '').localeCompare(String(b.tanggal_daftar || '')));
    } else if (sortMode === 'delta_nilai_desc') {
      list.sort((a, b) => Math.abs(Number(b.delta_nilai || 0)) - Math.abs(Number(a.delta_nilai || 0)));
    } else if (sortMode === 'delta_qty_desc') {
      list.sort((a, b) => Math.abs(Number(b.delta_qty || 0)) - Math.abs(Number(a.delta_qty || 0)));
    }

    filteredList = list;
    renderCurrentTablePage();
  }

  function renderCurrentTablePage() {
    const total = filteredList.length;
    const effectiveSize = pageSize > 0 ? pageSize : Math.max(total, 1);
    const totalPages = Math.ceil(total / effectiveSize) || 1;
    if (currentPage > totalPages) currentPage = totalPages;
    if (currentPage < 1) currentPage = 1;

    const startIdx = (currentPage - 1) * effectiveSize;
    const endIdx = Math.min(startIdx + effectiveSize, total);
    const pageData = filteredList.slice(startIdx, endIdx);

    document.getElementById('pageInfo').textContent = total === 0
      ? '0 data'
      : `${startIdx + 1}\u2013${endIdx} dari ${total} data`;
    document.getElementById('pageCurrent').textContent = `Hal ${currentPage} / ${totalPages}`;
    document.getElementById('btnPrev').disabled = (currentPage <= 1);
    document.getElementById('btnNext').disabled = (currentPage >= totalPages);

    if (activeTab === 'needAdd') {
      renderNeedAddRows(pageData, startIdx);
    } else if (activeTab === 'discrepancy') {
      renderDiscrepancyRows(pageData, startIdx);
    } else if (activeTab === 'waiting') {
      renderWaitingRows(pageData, startIdx);
    } else if (activeTab === 'unmatchedIt') {
      renderUnmatchedItRows(pageData, startIdx);
    }
  }

  function changePage(delta) {
    currentPage += delta;
    renderCurrentTablePage();
    const frame = document.getElementById('tableFrame');
    if (frame) frame.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function renderEmptyRow(tbody, colspan, defaultMsg) {
    const hasActiveFilter = (
      document.getElementById('tableSearch').value.trim() !== '' ||
      bcFilter !== 'all' ||
      (activeTab === 'discrepancy' && discrepancyFilter !== 'all')
    );
    const td = el('td', { className: 'empty-cell', attrs: { colspan } });
    if (hasActiveFilter) {
      td.appendChild(el('div', {}, 'Tidak ada baris yang cocok dengan filter atau pencarian.'));
      td.appendChild(el('div', { className: 'empty-actions' },
        el('button', {
          className: 'btn-link',
          attrs: { type: 'button' },
          on: { click: resetTableFilters }
        }, 'Reset filter')
      ));
    } else {
      td.textContent = defaultMsg;
    }
    tbody.appendChild(el('tr', {}, td));
  }

  function makeDocCell(docType, nomorDaftar, tanggalDaftar) {
    return el('td', {},
      el('span', { className: 'bc-tag' }, docType || '-'),
      el('div', { className: 'mono cell-main' }, nomorDaftar || '-'),
      el('div', { className: 'cell-sub num' }, tanggalDaftar || '-')
    );
  }

  function bindClickableRow(tr, globalIdx) {
    tr.className = 'clickable-row';
    tr.setAttribute('tabindex', '0');
    tr.addEventListener('click', () => openDrawer(globalIdx));
    tr.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        openDrawer(globalIdx);
      }
    });
  }

  function renderNeedAddRows(rows, startIdx) {
    const tbody = document.querySelector('#tblNeedAdd tbody');
    tbody.replaceChildren();
    if (rows.length === 0) {
      renderEmptyRow(tbody, 6, 'Semua dokumen CEISA sudah dicatat.');
      return;
    }
    rows.forEach((d, i) => {
      const globalIdx = startIdx + i;
      const tr = el('tr', {},
        el('td', { className: 'num' }, globalIdx + 1),
        makeDocCell(d.doc_type, d.nomor_daftar, d.tanggal_daftar),
        el('td', {},
          el('div', { className: 'cell-main' }, d.entitas || '-'),
          el('div', { className: 'cell-sub mono' }, d.nomor_aju || '-')
        ),
        el('td', { className: 'num' },
          el('div', { className: 'cell-main' }, formatNumber(d.total_qty)),
          el('div', { className: 'cell-sub' }, `${d.total_items} item`)
        ),
        el('td', { className: 'num' }, `${d.valuta || 'IDR'} ${formatCurrency(d.total_nilai)}`),
        el('td', { className: 'row-chevron', attrs: { 'aria-hidden': 'true' } }, '\u203a')
      );
      bindClickableRow(tr, globalIdx);
      tbody.appendChild(tr);
    });
  }

  function buildSideRow(label, value) {
    return el('div', { className: 'side-row' },
      el('span', { className: 'side-label' }, `${label}: `),
      el('strong', {}, value)
    );
  }

  function renderComparisonCells(itm) {
    const valuta = itm.valuta || 'IDR';
    const valutaIt = itm.valuta_it || valuta;
    const ceisaTd = el('td', { className: 'num' });
    const itTd = el('td', { className: 'num' });

    if (itm.kategori === 'ITEM_PERLU_DITAMBAH') {
      ceisaTd.appendChild(buildSideRow('Qty', formatNumber(itm.qty_ceisa)));
      ceisaTd.appendChild(buildSideRow('Satuan', itm.satuan_ceisa || '-'));
      ceisaTd.appendChild(buildSideRow('Nilai', `${valuta} ${formatCurrency(itm.nilai_ceisa)}`));
      itTd.appendChild(el('span', { className: 'side-missing' }, 'Tidak tercatat'));
      return { ceisaTd, itTd };
    }

    if (itm.kategori === 'ITEM_TIDAK_ADA_DI_CEISA') {
      ceisaTd.appendChild(el('span', { className: 'side-missing' }, 'Tidak tercatat'));
      itTd.appendChild(buildSideRow('Qty', formatNumber(itm.qty_it)));
      itTd.appendChild(buildSideRow('Satuan', itm.satuan_it || '-'));
      itTd.appendChild(buildSideRow('Nilai', `${valutaIt} ${formatCurrency(itm.nilai_it)}`));
      return { ceisaTd, itTd };
    }

    const fields = getDiffFields(itm);
    if (fields.includes('qty')) {
      ceisaTd.appendChild(buildSideRow('Qty', formatNumber(itm.qty_ceisa)));
      itTd.appendChild(buildSideRow('Qty', formatNumber(itm.qty_it)));
    }
    if (fields.includes('nilai')) {
      ceisaTd.appendChild(buildSideRow('Nilai', `${valuta} ${formatCurrency(itm.nilai_ceisa)}`));
      itTd.appendChild(buildSideRow('Nilai', `${valutaIt} ${formatCurrency(itm.nilai_it)}`));
    }
    if (fields.includes('satuan')) {
      ceisaTd.appendChild(buildSideRow('Satuan', itm.satuan_ceisa || '-'));
      itTd.appendChild(buildSideRow('Satuan', itm.satuan_it || '-'));
    }
    return { ceisaTd, itTd };
  }

  function buildRecommendationCell(itm) {
    const td = el('td');

    if (itm.kategori === 'ITEM_PERLU_DITAMBAH') {
      td.appendChild(el('div', { className: 'rec-row' },
        el('span', { className: 'rec-delta rec-delta-plus' }, '+ Tambah'),
        el('span', { className: 'rec-action' },
          'Input ',
          el('span', { className: 'mono rec-code-strong' }, itm.kode_barang || '-'),
          ' ke dok ',
          el('span', { className: 'mono' }, itm.nomor_daftar || '-')
        )
      ));
      return td;
    }

    if (itm.kategori === 'ITEM_TIDAK_ADA_DI_CEISA') {
      td.appendChild(el('div', { className: 'rec-row' },
        el('span', { className: 'rec-delta rec-delta-minus' }, 'Periksa'),
        el('span', { className: 'rec-action' },
          el('span', { className: 'mono rec-code-strong' }, itm.kode_barang || '-'),
          ' tidak ada di CEISA'
        )
      ));
      return td;
    }

    if (itm.kategori !== 'SELISIH_QTY_NILAI') {
      td.appendChild(el('div', { className: 'cell-sub' }, itm.rekomendasi || '-'));
      return td;
    }

    const fields = getDiffFields(itm);
    const valuta = itm.valuta || 'IDR';
    const valutaIt = itm.valuta_it || valuta;
    let rendered = 0;

    if (fields.includes('qty')) {
      const delta = Number(itm.delta_qty || 0);
      const absVal = Math.abs(delta);
      const deltaClass = delta < 0 ? 'rec-delta-minus' : 'rec-delta-plus';
      const sign = delta < 0 ? '-' : '+';
      const action = delta < 0 ? `Tambah ${formatNumber(absVal)} di IT` : `Kurangi ${formatNumber(absVal)} di IT`;
      td.appendChild(el('div', { className: 'rec-row' },
        el('span', { className: 'rec-label' }, 'Qty:'),
        el('span', { className: `rec-delta ${deltaClass}` }, `${sign}${formatNumber(absVal)}`),
        el('span', { className: 'rec-action' }, `(${action})`)
      ));
      rendered++;
    }

    if (fields.includes('nilai')) {
      if (valutaIt !== valuta) {
        td.appendChild(el('div', { className: 'rec-row' },
          el('span', { className: 'rec-label' }, 'Valuta:'),
          el('span', { className: 'mono rec-satuan-strong' }, `${valutaIt} \u2192 ${valuta}`)
        ));
      }
      const delta = Number(itm.delta_nilai || 0);
      const absVal = Math.abs(delta);
      const deltaClass = delta < 0 ? 'rec-delta-minus' : 'rec-delta-plus';
      const sign = delta < 0 ? '-' : '+';
      const action = delta < 0 ? 'Tambah di IT' : 'Kurangi di IT';
      td.appendChild(el('div', { className: 'rec-row' },
        el('span', { className: 'rec-label' }, 'Nilai:'),
        el('span', { className: `rec-delta ${deltaClass}` }, `${sign}${valuta} ${formatCurrency(absVal)}`),
        el('span', { className: 'rec-action' }, `(${action})`)
      ));
      rendered++;
    }

    if (fields.includes('satuan')) {
      td.appendChild(el('div', { className: 'rec-row' },
        el('span', { className: 'rec-label' }, 'Satuan:'),
        el('span', { className: 'mono rec-satuan-strong' }, `${itm.satuan_it || '-'} \u2192 ${itm.satuan_ceisa || '-'}`)
      ));
      rendered++;
    }

    if (rendered === 0) {
      td.appendChild(el('div', { className: 'cell-sub' }, itm.rekomendasi || '-'));
    }
    return td;
  }

  function renderDiscrepancyRows(rows, startIdx) {
    const tbody = document.querySelector('#tblDiscrepancy tbody');
    tbody.replaceChildren();
    if (rows.length === 0) {
      renderEmptyRow(tbody, 7, 'Tidak ada selisih item.');
      return;
    }
    rows.forEach((itm, i) => {
      const globalIdx = startIdx + i;
      const dotClass = itm.kategori === 'SELISIH_QTY_NILAI' ? 'dot-amber' : 'dot-red';
      const { ceisaTd, itTd } = renderComparisonCells(itm);

      const tr = el('tr', {},
        el('td', { className: 'num' }, globalIdx + 1),
        makeDocCell(itm.doc_type, itm.nomor_daftar, itm.tanggal_daftar),
        el('td', {},
          el('div', { className: 'mono cell-main' }, itm.kode_barang || '-'),
          el('div', { className: 'cell-sub' }, itm.nama_barang || '-')
        ),
        el('td', {},
          el('span', { className: 'status-inline' },
            el('span', { className: `dot ${dotClass}` }),
            el('span', {}, itm.status_badge || '-')
          )
        ),
        ceisaTd,
        itTd,
        buildRecommendationCell(itm)
      );
      tbody.appendChild(tr);
    });
  }

  function renderWaitingRows(rows, startIdx) {
    const tbody = document.querySelector('#tblWaiting tbody');
    tbody.replaceChildren();
    if (rows.length === 0) {
      renderEmptyRow(tbody, 7, 'Tidak ada dokumen yang menunggu file CEISA.');
      return;
    }
    rows.forEach((d, i) => {
      const globalIdx = startIdx + i;
      const tr = el('tr', {},
        el('td', { className: 'num' }, globalIdx + 1),
        makeDocCell(d.doc_type, d.nomor_daftar, d.tanggal_daftar),
        el('td', {}, d.entitas || '-'),
        el('td', {},
          el('div', { className: 'mono' }, d.bpb_no || '-'),
          el('div', { className: 'cell-sub' }, d.direction || '')
        ),
        el('td', { className: 'num' },
          el('div', { className: 'cell-main' }, formatNumber(d.total_qty)),
          el('div', { className: 'cell-sub' }, `${d.total_items} item`)
        ),
        el('td', {},
          el('span', { className: 'status-inline' },
            el('span', { className: 'dot dot-purple' }),
            el('span', {}, d.flag || 'Menunggu CEISA')
          ),
          el('div', { className: 'cell-sub' }, d.rekomendasi || '')
        ),
        el('td', { className: 'row-chevron', attrs: { 'aria-hidden': 'true' } }, '\u203a')
      );
      bindClickableRow(tr, globalIdx);
      tbody.appendChild(tr);
    });
  }

  function renderUnmatchedItRows(rows, startIdx) {
    const tbody = document.querySelector('#tblUnmatchedIt tbody');
    tbody.replaceChildren();
    if (rows.length === 0) {
      renderEmptyRow(tbody, 7, 'Semua dokumen IT Inventory ditemukan di CEISA.');
      return;
    }
    rows.forEach((d, i) => {
      const globalIdx = startIdx + i;
      const badgeLabel = d.status === 'ARAH_DOKUMEN_TIDAK_SESUAI' ? 'Jenis / Arah Tidak Sesuai' : 'Tidak Ada di CEISA';
      const tr = el('tr', {},
        el('td', { className: 'num' }, globalIdx + 1),
        makeDocCell(d.doc_type, d.nomor_daftar, d.tanggal_daftar),
        el('td', {}, d.entitas || '-'),
        el('td', {},
          el('div', { className: 'mono' }, d.bpb_no || '-'),
          el('div', { className: 'cell-sub' }, d.direction || '')
        ),
        el('td', { className: 'num' },
          el('div', { className: 'cell-main' }, `${formatNumber(d.total_qty)} (${d.total_items} item)`),
          el('div', { className: 'cell-sub' }, `${d.valuta || 'IDR'} ${formatCurrency(d.total_nilai)}`)
        ),
        el('td', {},
          el('span', { className: 'status-inline' },
            el('span', { className: 'dot dot-orange' }),
            el('span', {}, badgeLabel)
          ),
          el('div', { className: 'cell-sub' }, d.rekomendasi || '-')
        ),
        el('td', { className: 'row-chevron', attrs: { 'aria-hidden': 'true' } }, '\u203a')
      );
      bindClickableRow(tr, globalIdx);
      tbody.appendChild(tr);
    });
  }

  function openDrawer(globalIdx) {
    const doc = filteredList[globalIdx];
    if (!doc || !doc.items) return;

    document.getElementById('drawerTitle').textContent = `${doc.doc_type} \u00b7 No. Daftar ${doc.nomor_daftar || '-'}`;
    const subPrefix = doc.nomor_aju ? `No. Aju: ${doc.nomor_aju}` : `No. Bukti/BPB: ${doc.bpb_no || '-'}`;
    document.getElementById('drawerSub').textContent = `${subPrefix} \u00b7 ${doc.entitas || '-'}`;

    const metaStrip = document.getElementById('drawerMeta');
    metaStrip.replaceChildren(
      el('span', {}, 'Tanggal: ', el('strong', {}, doc.tanggal_daftar || '-')),
      el('span', {}, 'Total Item: ', el('strong', {}, formatNumber(doc.total_items))),
      el('span', {}, 'Total Qty: ', el('strong', {}, formatNumber(doc.total_qty))),
      el('span', {}, 'Total Nilai: ', el('strong', {}, `${doc.valuta || 'IDR'} ${formatCurrency(doc.total_nilai)}`))
    );

    const tbody = document.querySelector('#tblDrawer tbody');
    tbody.replaceChildren();
    doc.items.forEach(itm => {
      const seriOrRow = itm.seri_barang || (itm.row ? `Baris ${itm.row}` : '-');
      const kode = itm.kode_barang || itm.item_code || '-';
      const nama = itm.nama_barang || itm.item_name || '-';
      const satuan = itm.satuan || itm.unit || '-';
      const valuta = itm.valuta || doc.valuta || 'IDR';
      tbody.appendChild(el('tr', {},
        el('td', { className: 'num' }, seriOrRow),
        el('td', { className: 'mono' }, el('strong', {}, kode)),
        el('td', {}, nama),
        el('td', {}, satuan),
        el('td', { className: 'num' }, el('strong', {}, formatNumber(itm.qty))),
        el('td', { className: 'num' }, `${valuta} ${formatCurrency(itm.nilai)}`)
      ));
    });

    document.getElementById('detailDrawer').classList.add('open');
  }

  function openGuideDrawer() {
    document.getElementById('guideDrawer').classList.add('open');
  }

  function closeDrawer(id) {
    document.getElementById(id).classList.remove('open');
  }

  function showLoading(msg, sub = '') {
    document.getElementById('loadingMsg').textContent = msg;
    document.getElementById('loadingSub').textContent = sub;
    document.getElementById('loadingOverlay').classList.add('open');
  }

  function hideLoading() {
    document.getElementById('loadingOverlay').classList.remove('open');
  }

  function setupDrag(id, type) {
    const zone = document.getElementById(id);
    const promptEl = document.getElementById(type === 'ceisa' ? 'dzCeisaPrompt' : 'dzItPrompt');
    const defaultPrompt = promptEl.textContent;
    let dragDepth = 0;

    zone.addEventListener('dragenter', (e) => {
      e.preventDefault();
      dragDepth++;
      zone.classList.add('dragover');
      promptEl.textContent = 'Lepas file untuk menambahkan';
    });
    zone.addEventListener('dragover', (e) => {
      e.preventDefault();
    });
    zone.addEventListener('dragleave', () => {
      dragDepth = Math.max(0, dragDepth - 1);
      if (dragDepth === 0) {
        zone.classList.remove('dragover');
        promptEl.textContent = defaultPrompt;
      }
    });
    zone.addEventListener('drop', (e) => {
      e.preventDefault();
      dragDepth = 0;
      zone.classList.remove('dragover');
      promptEl.textContent = defaultPrompt;
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        handleFileChange(type, e.dataTransfer.files);
      }
    });
  }

  function bindDropzoneTrigger(triggerId, inputId) {
    const trigger = document.getElementById(triggerId);
    const input = document.getElementById(inputId);
    trigger.addEventListener('click', () => input.click());
    trigger.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        input.click();
      }
    });
  }

  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      closeDrawer('detailDrawer');
      closeDrawer('guideDrawer');
    }
  });

  window.addEventListener('DOMContentLoaded', () => {
    setupDrag('dzCeisa', 'ceisa');
    setupDrag('dzIt', 'it');
    bindDropzoneTrigger('dzCeisaTrigger', 'inputCeisa');
    bindDropzoneTrigger('dzItTrigger', 'inputIt');

    document.getElementById('btnGuide').addEventListener('click', openGuideDrawer);
    document.getElementById('btnBannerClose').addEventListener('click', clearBanner);
    document.getElementById('dirMasuk').addEventListener('click', () => requestDirectionSwitch('masuk'));
    document.getElementById('dirKeluar').addEventListener('click', () => requestDirectionSwitch('keluar'));
    document.getElementById('btnDirCancel').addEventListener('click', cancelDirectionSwitch);
    document.getElementById('btnDirConfirm').addEventListener('click', confirmDirectionSwitch);

    document.getElementById('inputCeisa').addEventListener('change', (e) => handleFileChange('ceisa', e.target.files, e.target));
    document.getElementById('inputIt').addEventListener('change', (e) => handleFileChange('it', e.target.files, e.target));
    document.getElementById('btnRun').addEventListener('click', submitReconciliation);
    document.getElementById('btnChangeFiles').addEventListener('click', () => switchView('upload'));

    document.querySelectorAll('#resultTabs .tab-btn').forEach(btn => {
      btn.addEventListener('click', () => setTab(btn.dataset.tab));
    });

    document.getElementById('tableSearch').addEventListener('input', () => {
      currentPage = 1;
      applyFilterAndRender();
    });
    document.getElementById('bcFilterSelect').addEventListener('change', (e) => {
      bcFilter = e.target.value;
      currentPage = 1;
      applyFilterAndRender();
    });
    document.getElementById('discrepancyFilterSelect').addEventListener('change', (e) => {
      discrepancyFilter = e.target.value;
      currentPage = 1;
      applyFilterAndRender();
    });
    document.getElementById('sortSelect').addEventListener('change', (e) => {
      sortMode = e.target.value;
      currentPage = 1;
      applyFilterAndRender();
    });
    document.getElementById('pageSizeSelect').addEventListener('change', (e) => {
      pageSize = parseInt(e.target.value, 10) || 0;
      currentPage = 1;
      renderCurrentTablePage();
    });
    document.getElementById('btnPrev').addEventListener('click', () => changePage(-1));
    document.getElementById('btnNext').addEventListener('click', () => changePage(1));

    const detailOverlay = document.getElementById('detailDrawer');
    detailOverlay.addEventListener('click', (e) => {
      if (e.target === detailOverlay) closeDrawer('detailDrawer');
    });
    document.getElementById('btnCloseDetailDrawer').addEventListener('click', () => closeDrawer('detailDrawer'));

    const guideOverlay = document.getElementById('guideDrawer');
    guideOverlay.addEventListener('click', (e) => {
      if (e.target === guideOverlay) closeDrawer('guideDrawer');
    });
    document.getElementById('btnCloseGuideDrawer').addEventListener('click', () => closeDrawer('guideDrawer'));

    const logoutForm = document.getElementById('logoutForm');
    if (logoutForm) {
      logoutForm.addEventListener('submit', () => {
        reconResult = null;
        ceisaFiles = [];
        itFiles = [];
      });
    }

    switchView('upload');
  });
})();
