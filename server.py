#!/usr/bin/env python3
"""
server.py
Web Application Server untuk Rekonsiliasi CEISA vs IT Inventory.
Bersih, tanpa icon berlebih, tanpa nested scroll box, dan tanpa file bawaan (user upload).
Zero External Dependencies (Standard Python 3).
"""

import os
import sys
import json
import urllib.parse
import http.server
import socketserver
import cgi
import io
import shutil
import tempfile
import datetime
from reconcile_engine import (
    run_reconciliation,
    export_reconciliation_xlsx,
)

PORT = 5000
WORKSPACE_DIR = os.path.dirname(os.path.abspath(__file__))
LATEST_RESULTS = None
EXPORT_FILE_PATH = os.path.join(WORKSPACE_DIR, "Hasil_Rekonsiliasi.xlsx")

HTML_PAGE = """<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Rekonsiliasi CEISA vs IT Inventory</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap" rel="stylesheet">
  <style>
    :root {
      --bg: #f8fafc;
      --surface: #ffffff;
      --border: #e2e8f0;
      --border-dark: #cbd5e1;
      --text: #0f172a;
      --text-muted: #64748b;
      --primary: #1e293b;
      --primary-hover: #0f172a;
      --accent: #2563eb;
      --accent-hover: #1d4ed8;
      --success: #059669;
      --warning: #b45309;
      --danger: #b91c1c;
      --purple: #6d28d9;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      background-color: var(--bg);
      color: var(--text);
      min-height: 100vh;
      display: flex;
      flex-direction: column;
      font-size: 14px;
      line-height: 1.5;
    }
    .mono { font-family: 'JetBrains Mono', monospace; }

    /* Header */
    header {
      background: var(--surface);
      border-bottom: 1px solid var(--border);
      padding: 1.125rem 2rem;
      display: flex;
      justify-content: space-between;
      align-items: center;
    }
    .header-title h1 {
      font-size: 1.125rem;
      font-weight: 700;
      letter-spacing: -0.01em;
      color: #0f172a;
    }
    .header-title p {
      font-size: 0.8125rem;
      color: var(--text-muted);
    }
    .header-tag {
      font-size: 0.75rem;
      font-weight: 600;
      color: #475569;
      background: #f1f5f9;
      border: 1px solid var(--border);
      padding: 0.25rem 0.625rem;
      border-radius: 4px;
    }

    main {
      flex: 1;
      max-width: 1200px;
      margin: 0 auto;
      padding: 2rem;
      width: 100%;
    }

    /* Buttons */
    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      padding: 0.5rem 1rem;
      border-radius: 6px;
      font-weight: 600;
      font-size: 0.8125rem;
      cursor: pointer;
      border: 1px solid transparent;
      text-decoration: none;
      transition: background-color 0.15s ease, border-color 0.15s ease;
      white-space: nowrap;
    }
    .btn-primary {
      background: var(--accent);
      color: white;
    }
    .btn-primary:hover { background: var(--accent-hover); }
    .btn-primary:disabled {
      background: #94a3b8;
      cursor: not-allowed;
    }
    .btn-secondary {
      background: white;
      color: #334155;
      border-color: var(--border-dark);
    }
    .btn-secondary:hover {
      background: #f8fafc;
      border-color: #94a3b8;
    }
    .btn-success {
      background: var(--success);
      color: white;
    }
    .btn-success:hover { background: #047857; }
    .btn-sm {
      padding: 0.25rem 0.5rem;
      font-size: 0.75rem;
      font-weight: 500;
    }

    /* ========================================================
       VIEW 1: UPLOAD SCREEN
       ======================================================== */
    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 1.75rem;
    }
    .card-title {
      font-size: 1.125rem;
      font-weight: 700;
      margin-bottom: 0.25rem;
      color: #0f172a;
    }
    .card-subtitle {
      font-size: 0.8125rem;
      color: var(--text-muted);
      margin-bottom: 1.5rem;
    }

    .upload-container {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 1.5rem;
      margin-bottom: 1.75rem;
    }
    @media (max-width: 800px) {
      .upload-container { grid-template-columns: 1fr; }
    }

    .dropzone {
      border: 1px solid var(--border-dark);
      border-radius: 8px;
      padding: 1.5rem;
      background: #ffffff;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      min-height: 250px;
    }
    .dropzone.dragover {
      border-color: var(--accent);
      background: #f0f7ff;
    }
    .dropzone-header {
      margin-bottom: 1rem;
    }
    .dropzone-title {
      font-size: 0.9375rem;
      font-weight: 700;
      color: #0f172a;
      margin-bottom: 0.25rem;
    }
    .dropzone-desc {
      font-size: 0.75rem;
      color: var(--text-muted);
      line-height: 1.4;
    }

    .spec-box {
      background: #f8fafc;
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 0.75rem;
      margin-top: 0.75rem;
      font-size: 0.75rem;
      color: #334155;
    }
    .spec-box ul {
      margin-left: 1.25rem;
      margin-top: 0.25rem;
    }
    .spec-box li {
      margin-bottom: 0.2rem;
    }

    .file-input-hidden {
      display: none;
    }
    .file-select-btn {
      width: 100%;
      margin-top: 0.75rem;
    }

    .file-list {
      margin-top: 0.75rem;
      border-top: 1px solid var(--border);
      padding-top: 0.5rem;
      max-height: 110px;
      overflow-y: auto;
    }
    .file-item {
      display: flex;
      justify-content: space-between;
      align-items: center;
      padding: 0.35rem 0.5rem;
      font-size: 0.75rem;
      background: #f8fafc;
      border-radius: 4px;
      margin-bottom: 0.25rem;
      border: 1px solid var(--border);
    }
    .file-name {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      max-width: 80%;
      font-weight: 500;
    }
    .file-remove {
      color: var(--danger);
      cursor: pointer;
      font-weight: 600;
      background: none;
      border: none;
      font-size: 0.75rem;
    }

    .upload-footer {
      display: flex;
      justify-content: flex-end;
      padding-top: 1.25rem;
      border-top: 1px solid var(--border);
    }

    /* ========================================================
       VIEW 2: RESULTS SCREEN (CLEAN, NO CAPPED BOX)
       ======================================================== */
    #resultsView {
      display: none;
    }

    .results-top {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 1.5rem;
      flex-wrap: wrap;
      gap: 1rem;
    }
    .results-title h2 {
      font-size: 1.25rem;
      font-weight: 700;
      color: #0f172a;
    }
    .results-meta {
      font-size: 0.8125rem;
      color: var(--text-muted);
      margin-top: 0.25rem;
    }

    /* Summary Metric Cards */
    .metric-grid {
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 1rem;
      margin-bottom: 2rem;
    }
    @media (max-width: 768px) {
      .metric-grid { grid-template-columns: 1fr; }
    }

    .metric-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 1.25rem;
      cursor: pointer;
      transition: all 0.15s ease;
      position: relative;
    }
    .metric-card:hover {
      border-color: #94a3b8;
    }
    .metric-card.active {
      border-color: #0f172a;
      box-shadow: 0 0 0 1px #0f172a;
      background: #fafafa;
    }
    .metric-card-top {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 0.5rem;
    }
    .metric-label {
      font-size: 0.75rem;
      font-weight: 600;
      text-transform: uppercase;
      letter-spacing: 0.04em;
      color: var(--text-muted);
    }
    .metric-badge {
      font-size: 0.6875rem;
      font-weight: 600;
      padding: 0.15rem 0.4rem;
      border-radius: 4px;
    }
    .badge-need-add { background: #fef3c7; color: #92400e; }
    .badge-discrepancy { background: #fee2e2; color: #991b1b; }
    .badge-waiting { background: #ede9fe; color: #5b21b6; }
    .badge-matched { background: #d1fae5; color: #065f46; }

    .metric-val {
      font-size: 2rem;
      font-weight: 700;
      line-height: 1.1;
      margin-bottom: 0.35rem;
      color: #0f172a;
    }
    .metric-card.active .metric-val {
      color: #000000;
    }
    .metric-desc {
      font-size: 0.75rem;
      color: var(--text-muted);
      line-height: 1.4;
    }

    /* Table Wrapper (Full width, Natural height, No capped box) */
    .table-section {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 8px;
      overflow: hidden;
    }
    .table-controls {
      padding: 1rem 1.25rem;
      border-bottom: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 1rem;
      flex-wrap: wrap;
      background: #ffffff;
    }
    .table-current-title {
      font-size: 0.9375rem;
      font-weight: 700;
      color: #0f172a;
    }
    .search-input {
      padding: 0.4rem 0.75rem;
      border: 1px solid var(--border-dark);
      border-radius: 6px;
      font-size: 0.8125rem;
      width: 280px;
      outline: none;
    }
    .search-input:focus {
      border-color: var(--accent);
    }

    /* Table element - Clean & Responsive, No Horizontal Scroll */
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.8125rem;
      text-align: left;
      table-layout: fixed;
    }
    th {
      background: #f8fafc;
      color: #475569;
      font-weight: 600;
      padding: 0.625rem 0.75rem;
      border-bottom: 1px solid var(--border);
      font-size: 0.6875rem;
      text-transform: uppercase;
      letter-spacing: 0.03em;
    }
    td {
      padding: 0.75rem;
      border-bottom: 1px solid var(--border);
      color: #1e293b;
      vertical-align: top;
      word-wrap: break-word;
      overflow-wrap: break-word;
    }
    tr:last-child td {
      border-bottom: none;
    }
    tr:hover td {
      background: #fafafa;
    }

    .doc-type-badge {
      display: inline-block;
      font-size: 0.6875rem;
      font-weight: 600;
      padding: 0.1rem 0.35rem;
      border-radius: 3px;
      background: #e2e8f0;
      color: #334155;
      margin-bottom: 0.2rem;
    }
    .delta-plus { color: #047857; font-weight: 600; }
    .delta-minus { color: #b91c1c; font-weight: 600; }
    .cell-subtext {
      font-size: 0.75rem;
      color: var(--text-muted);
      margin-top: 0.15rem;
    }

    /* Pagination controls */
    .pagination-bar {
      padding: 0.75rem 1.25rem;
      border-top: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
      align-items: center;
      background: #f8fafc;
      font-size: 0.75rem;
      color: #64748b;
    }
    .pagination-actions {
      display: flex;
      gap: 0.5rem;
      align-items: center;
    }

    /* Modal */
    .modal-overlay {
      position: fixed;
      top: 0; left: 0; right: 0; bottom: 0;
      background: rgba(15, 23, 42, 0.5);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 100;
    }
    .modal-box {
      background: white;
      border-radius: 8px;
      width: 90%;
      max-width: 750px;
      max-height: 80vh;
      display: flex;
      flex-direction: column;
      box-shadow: 0 10px 25px rgba(0,0,0,0.15);
      overflow: hidden;
    }
    .modal-header {
      padding: 1rem 1.25rem;
      border-bottom: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
      align-items: center;
    }
    .modal-body {
      padding: 1.25rem;
      overflow-y: auto;
    }
    .modal-close {
      background: none;
      border: none;
      font-size: 1.25rem;
      cursor: pointer;
      color: #64748b;
      line-height: 1;
    }

    /* Loading screen */
    .loading-overlay {
      position: fixed;
      top: 0; left: 0; right: 0; bottom: 0;
      background: rgba(255, 255, 255, 0.9);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 200;
      flex-direction: column;
      gap: 0.75rem;
    }
    .spinner {
      width: 32px;
      height: 32px;
      border: 3px solid #e2e8f0;
      border-top-color: var(--accent);
      border-radius: 50%;
      animation: spin 0.7s linear infinite;
    }
    @keyframes spin { to { transform: rotate(360deg); } }

    footer {
      text-align: center;
      padding: 1.25rem;
      font-size: 0.75rem;
      color: var(--text-muted);
      border-top: 1px solid var(--border);
      background: var(--surface);
    }
  </style>
</head>
<body>

  <!-- Header -->
  <header>
    <div class="header-title">
      <h1>Rekonsiliasi CEISA vs IT Inventory</h1>
      <p>Pemeriksaan Keselarasan Dokumen Pabean Bea Cukai PT. Daijo Industrial</p>
    </div>
    <div class="header-tag">Data Acuan: Dokumen Resmi CEISA</div>
  </header>

  <main>
    <!-- ========================================================
         VIEW 1: UPLOAD SCREEN
         ======================================================== -->
    <div id="uploadView" class="card">
      <div class="card-title">Unggah File untuk Rekonsiliasi</div>
      <div class="card-subtitle">
        Pilih file CEISA sebagai data acuan resmi, dan file IT Inventory sebagai data internal yang akan diperiksa.
      </div>

      <div class="upload-container">
        <!-- Zone 1: CEISA -->
        <div class="dropzone" id="dzCeisa">
          <div>
            <div class="dropzone-header">
              <div class="dropzone-title">1. File CEISA Bea Cukai</div>
              <div class="dropzone-desc">Format file Excel (.xlsx) resmi unduhan CEISA 4.0.</div>
            </div>
            <div class="spec-box">
              <strong>Jenis dokumen yang didukung:</strong>
              <ul>
                <li>BC 4.0 (Pemasukan dari Lokal / TLDDP)</li>
                <li>BC 4.1 (Pengeluaran ke Lokal / TLDDP)</li>
                <li>BC 2.7 (Mutasi Antar Kawasan Berikat)</li>
                <li><em>Dapat memilih beberapa file sekaligus</em></li>
              </ul>
            </div>
          </div>
          <div>
            <input type="file" id="inputCeisa" multiple accept=".xlsx" class="file-input-hidden" onchange="handleFileChange('ceisa', this.files)">
            <button type="button" class="btn btn-secondary file-select-btn" onclick="document.getElementById('inputCeisa').click()">
              Pilih File CEISA (.xlsx)
            </button>
            <div class="file-list" id="listCeisa" style="display: none;"></div>
          </div>
        </div>

        <!-- Zone 2: IT Inventory -->
        <div class="dropzone" id="dzIt">
          <div>
            <div class="dropzone-header">
              <div class="dropzone-title">2. File IT Inventory Internal</div>
              <div class="dropzone-desc">Buku catatan mutasi barang internal perusahaan.</div>
            </div>
            <div class="spec-box">
              <strong>File laporan yang dibutuhkan:</strong>
              <ul>
                <li>Laporan Pemasukan Barang (file <code>masuk...xls</code>)</li>
                <li>Laporan Pengeluaran Barang (file <code>keluar...xls</code>)</li>
                <li><em>Format Excel .xls atau .xlsx</em></li>
              </ul>
            </div>
          </div>
          <div>
            <input type="file" id="inputIt" multiple accept=".xls,.xlsx" class="file-input-hidden" onchange="handleFileChange('it', this.files)">
            <button type="button" class="btn btn-secondary file-select-btn" onclick="document.getElementById('inputIt').click()">
              Pilih File IT Inventory (.xls / .xlsx)
            </button>
            <div class="file-list" id="listIt" style="display: none;"></div>
          </div>
        </div>
      </div>

      <div class="upload-footer">
        <button type="button" class="btn btn-primary" id="btnRun" disabled onclick="submitReconciliation()">
          Jalankan Rekonsiliasi &rarr;
        </button>
      </div>
    </div>

    <!-- ========================================================
         VIEW 2: RESULTS SCREEN
         ======================================================== -->
    <div id="resultsView">
      <div class="results-top">
        <div class="results-title">
          <h2>Ringkasan Hasil Pemeriksaan</h2>
          <div class="results-meta" id="resMetaInfo">Memuat ringkasan...</div>
        </div>
        <div style="display: flex; gap: 0.5rem;">
          <button type="button" class="btn btn-secondary" onclick="backToUpload()">
            &larr; Ganti File
          </button>
          <a href="/api/export-excel" class="btn btn-success" id="btnDownloadExcel">
            Unduh Laporan Excel (.xlsx)
          </a>
        </div>
      </div>

      <!-- 3 Key Action Metrics -->
      <div class="metric-grid">
        <!-- Card 1: Perlu Ditambah -->
        <div class="metric-card active" id="cardNeedAdd" onclick="setTab('needAdd')">
          <div class="metric-card-top">
            <span class="metric-label">Harus Diinput ke IT Inv</span>
            <span class="metric-badge badge-need-add">Belum Dicatat</span>
          </div>
          <div class="metric-val" id="valNeedAdd">0</div>
          <div class="metric-desc">
            Dokumen resmi di CEISA yang belum dicatat di Laporan Pemasukan / Pengeluaran internal.
          </div>
        </div>

        <!-- Card 2: Perlu Diperbaiki -->
        <div class="metric-card" id="cardDiscrepancy" onclick="setTab('discrepancy')">
          <div class="metric-card-top">
            <span class="metric-label">Perlu Diperbaiki</span>
            <span class="metric-badge badge-discrepancy">Selisih Item</span>
          </div>
          <div class="metric-val" id="valDiscrepancy">0</div>
          <div class="metric-desc">
            Item barang yang jumlah Quantity, Nilai Rupiah, atau Satuannya berbeda dengan CEISA.
          </div>
        </div>

        <!-- Card 3: Menunggu CEISA -->
        <div class="metric-card" id="cardWaiting" onclick="setTab('waiting')">
          <div class="metric-card-top">
            <span class="metric-label">Menunggu File CEISA</span>
            <span class="metric-badge badge-waiting">Non-CEISA Batch</span>
          </div>
          <div class="metric-val" id="valWaiting">0</div>
          <div class="metric-desc">
            Dokumen internal yang jenisnya belum diunggah file CEISA pembandingnya (misal BC 2.3 impor).
          </div>
        </div>
      </div>

      <!-- Focused Table Section (Full Width, No Nested Height Limit) -->
      <div class="table-section">
        <div class="table-controls">
          <div class="table-current-title" id="tableHeading">Dokumen yang Harus Diinput ke IT Inventory</div>
          <div>
            <input type="text" class="search-input" id="tableSearch" placeholder="Cari nomor daftar, kode barang, entitas..." onkeyup="onSearchInput()">
          </div>
        </div>

        <!-- Table 1: Dokumen Belum Diinput -->
        <table id="tblNeedAdd">
          <colgroup>
            <col style="width: 5%;">
            <col style="width: 18%;">
            <col style="width: 27%;">
            <col style="width: 20%;">
            <col style="width: 18%;">
            <col style="width: 12%;">
          </colgroup>
          <thead>
            <tr>
              <th>No</th>
              <th>Dokumen Pabean</th>
              <th>Nomor Aju & Pemasok / Penerima</th>
              <th>Kuantitas</th>
              <th>Total Nilai</th>
              <th style="text-align: right;">Detail</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>

        <!-- Table 2: Selisih Qty & Nilai -->
        <table id="tblDiscrepancy" style="display: none;">
          <colgroup>
            <col style="width: 5%;">
            <col style="width: 18%;">
            <col style="width: 25%;">
            <col style="width: 17%;">
            <col style="width: 17%;">
            <col style="width: 18%;">
          </colgroup>
          <thead>
            <tr>
              <th>No</th>
              <th>Dokumen</th>
              <th>Kode & Nama Barang</th>
              <th>Quantity (CEISA vs IT)</th>
              <th>Nilai (CEISA vs IT)</th>
              <th>Keterangan Selisih</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>

        <!-- Table 3: Menunggu CEISA -->
        <table id="tblWaiting" style="display: none;">
          <colgroup>
            <col style="width: 5%;">
            <col style="width: 20%;">
            <col style="width: 25%;">
            <col style="width: 15%;">
            <col style="width: 15%;">
            <col style="width: 20%;">
          </colgroup>
          <thead>
            <tr>
              <th>No</th>
              <th>Dokumen Pabean</th>
              <th>Pemasok / Penerima</th>
              <th>No. Bukti / BPB</th>
              <th>Kuantitas</th>
              <th>Status Flag</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>

        <!-- Pagination Bar -->
        <div class="pagination-bar">
          <div id="pageInfo">Menampilkan 0 data</div>
          <div class="pagination-actions">
            <button type="button" class="btn btn-secondary btn-sm" id="btnPrev" onclick="changePage(-1)">Sebelumnya</button>
            <span id="pageCurrent" style="font-weight: 600; padding: 0 0.5rem;">Halaman 1</span>
            <button type="button" class="btn btn-secondary btn-sm" id="btnNext" onclick="changePage(1)">Selanjutnya</button>
          </div>
        </div>
      </div>
    </div>
  </main>

  <!-- Modal Detail Item -->
  <div class="modal-overlay" id="itemModal">
    <div class="modal-box">
      <div class="modal-header">
        <div>
          <h3 id="modalTitle" style="font-size: 1rem; font-weight: 700;">Detail Item Barang</h3>
          <p id="modalSub" style="font-size: 0.75rem; color: #64748b; margin-top: 2px;">Dokumen Pabean CEISA</p>
        </div>
        <button type="button" class="modal-close" onclick="closeModal()">&times;</button>
      </div>
      <div class="modal-body">
        <table id="tblModal">
          <colgroup>
            <col style="width: 8%;">
            <col style="width: 25%;">
            <col style="width: 35%;">
            <col style="width: 14%;">
            <col style="width: 18%;">
          </colgroup>
          <thead>
            <tr>
              <th>Seri</th>
              <th>Kode Barang</th>
              <th>Uraian Barang</th>
              <th>Satuan</th>
              <th>Quantity</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>
    </div>
  </div>

  <!-- Loading Overlay -->
  <div class="loading-overlay" id="loadingOverlay">
    <div class="spinner"></div>
    <div style="font-size: 0.875rem; font-weight: 600; color: #0f172a;" id="loadingMsg">Memproses Rekonsiliasi...</div>
  </div>

  <footer>
    Rekonsiliasi Dokumen Pabean &bull; PT. Daijo Industrial &bull; Format CEISA 4.0 Bea Cukai
  </footer>

  <script>
    let ceisaFiles = [];
    let itFiles = [];
    let reconResult = null;

    let activeTab = 'needAdd';
    let currentPage = 1;
    const pageSize = 20;
    let filteredList = [];

    function formatNumber(num) {
      if (num === null || num === undefined) return '0';
      return Number(num).toLocaleString('id-ID', { maximumFractionDigits: 4 });
    }

    function formatCurrency(num) {
      if (num === null || num === undefined) return '0';
      return Number(num).toLocaleString('id-ID', { minimumFractionDigits: 0, maximumFractionDigits: 2 });
    }

    function handleFileChange(type, fileList) {
      const files = Array.from(fileList);
      if (type === 'ceisa') {
        ceisaFiles = files;
        renderFiles('listCeisa', ceisaFiles, 'ceisa');
      } else {
        itFiles = files;
        renderFiles('listIt', itFiles, 'it');
      }
      checkCanSubmit();
    }

    function renderFiles(containerId, list, type) {
      const el = document.getElementById(containerId);
      el.innerHTML = '';
      if (list.length > 0) {
        el.style.display = 'block';
        list.forEach((f, idx) => {
          const div = document.createElement('div');
          div.className = 'file-item';
          div.innerHTML = `
            <span class="file-name" title="${f.name}">${f.name} <span style="color:#64748b; font-weight:normal;">(${(f.size/1024).toFixed(1)} KB)</span></span>
            <button type="button" class="file-remove" onclick="removeFile('${type}', ${idx})">Hapus</button>
          `;
          el.appendChild(div);
        });
      } else {
        el.style.display = 'none';
      }
    }

    function removeFile(type, idx) {
      if (type === 'ceisa') {
        ceisaFiles.splice(idx, 1);
        renderFiles('listCeisa', ceisaFiles, 'ceisa');
      } else {
        itFiles.splice(idx, 1);
        renderFiles('listIt', itFiles, 'it');
      }
      checkCanSubmit();
    }

    function checkCanSubmit() {
      const btn = document.getElementById('btnRun');
      btn.disabled = (ceisaFiles.length === 0 || itFiles.length === 0);
    }

    async function submitReconciliation() {
      if (ceisaFiles.length === 0 || itFiles.length === 0) {
        alert("Harap pilih minimal 1 file CEISA dan 1 file IT Inventory.");
        return;
      }

      showLoading("Sedang menganalisis dokumen pabean...");
      const fd = new FormData();
      ceisaFiles.forEach(f => fd.append('ceisa_files', f));
      itFiles.forEach(f => fd.append('it_files', f));

      try {
        const res = await fetch('/api/upload-and-reconcile', {
          method: 'POST',
          body: fd
        });
        if (!res.ok) {
          const errText = await res.text();
          throw new Error(errText || "Gagal memproses file");
        }
        const data = await res.json();
        reconResult = data;
        hideLoading();
        showResults(data);
      } catch (err) {
        hideLoading();
        alert("Gagal melakukan rekonsiliasi: " + err.message);
      }
    }

    function showResults(data) {
      document.getElementById('uploadView').style.display = 'none';
      document.getElementById('resultsView').style.display = 'block';

      const s = data.summary;
      document.getElementById('resMetaInfo').innerText = 
        `${s.total_ceisa_docs} Dokumen CEISA diperiksa &bull; Keselarasan: ${s.accuracy_rate}% Cocok (${s.matched_docs_count} Dokumen)`;

      document.getElementById('valNeedAdd').innerText = formatNumber(s.perlu_ditambah_docs_count);
      document.getElementById('valDiscrepancy').innerText = formatNumber(s.perlu_diperbaiki_items_count);
      document.getElementById('valWaiting').innerText = formatNumber(s.menunggu_ceisa_docs_count);

      setTab('needAdd');
    }

    function backToUpload() {
      document.getElementById('resultsView').style.display = 'none';
      document.getElementById('uploadView').style.display = 'block';
    }

    function setTab(tabName) {
      activeTab = tabName;
      currentPage = 1;

      document.querySelectorAll('.metric-card').forEach(c => c.classList.remove('active'));
      document.getElementById('tblNeedAdd').style.display = 'none';
      document.getElementById('tblDiscrepancy').style.display = 'none';
      document.getElementById('tblWaiting').style.display = 'none';

      if (tabName === 'needAdd') {
        document.getElementById('cardNeedAdd').classList.add('active');
        document.getElementById('tblNeedAdd').style.display = 'table';
        document.getElementById('tableHeading').innerText = 'Dokumen CEISA yang Harus Diinput ke IT Inventory';
      } else if (tabName === 'discrepancy') {
        document.getElementById('cardDiscrepancy').classList.add('active');
        document.getElementById('tblDiscrepancy').style.display = 'table';
        document.getElementById('tableHeading').innerText = 'Item Barang yang Mengalami Selisih (Qty, Nilai, atau Satuan)';
      } else if (tabName === 'waiting') {
        document.getElementById('cardWaiting').classList.add('active');
        document.getElementById('tblWaiting').style.display = 'table';
        document.getElementById('tableHeading').innerText = 'Dokumen IT Inventory yang Menunggu File CEISA';
      }

      document.getElementById('tableSearch').value = '';
      applyFilterAndRender();
    }

    function onSearchInput() {
      currentPage = 1;
      applyFilterAndRender();
    }

    function getSourceList() {
      if (!reconResult) return [];
      if (activeTab === 'needAdd') return reconResult.perlu_ditambah_docs || [];
      if (activeTab === 'discrepancy') return reconResult.perlu_diperbaiki_items || [];
      if (activeTab === 'waiting') return reconResult.menunggu_ceisa_docs || [];
      return [];
    }

    function applyFilterAndRender() {
      const q = document.getElementById('tableSearch').value.toLowerCase().trim();
      const rawList = getSourceList();

      if (!q) {
        filteredList = rawList;
      } else {
        filteredList = rawList.filter(item => {
          const str = JSON.stringify(item).toLowerCase();
          return str.includes(q);
        });
      }

      renderCurrentTablePage();
    }

    function renderCurrentTablePage() {
      const total = filteredList.length;
      const totalPages = Math.ceil(total / pageSize) || 1;
      if (currentPage > totalPages) currentPage = totalPages;
      if (currentPage < 1) currentPage = 1;

      const startIdx = (currentPage - 1) * pageSize;
      const endIdx = Math.min(startIdx + pageSize, total);
      const pageData = filteredList.slice(startIdx, endIdx);

      // Update Pagination Bar
      if (total === 0) {
        document.getElementById('pageInfo').innerText = 'Tidak ada data ditemukan';
      } else {
        document.getElementById('pageInfo').innerText = `Menampilkan ${startIdx + 1} - ${endIdx} dari ${total} data`;
      }
      document.getElementById('pageCurrent').innerText = `Halaman ${currentPage} dari ${totalPages}`;
      document.getElementById('btnPrev').disabled = (currentPage <= 1);
      document.getElementById('btnNext').disabled = (currentPage >= totalPages);

      // Render Table Rows
      if (activeTab === 'needAdd') {
        renderNeedAddRows(pageData, startIdx);
      } else if (activeTab === 'discrepancy') {
        renderDiscrepancyRows(pageData, startIdx);
      } else if (activeTab === 'waiting') {
        renderWaitingRows(pageData, startIdx);
      }
    }

    function changePage(delta) {
      currentPage += delta;
      renderCurrentTablePage();
    }

    function renderNeedAddRows(rows, startIdx) {
      const tbody = document.querySelector('#tblNeedAdd tbody');
      tbody.innerHTML = '';
      if (rows.length === 0) {
        tbody.innerHTML = `<tr><td colspan="6" style="text-align:center; padding:2.5rem; color:#64748b;">Tidak ada dokumen yang perlu ditambah.</td></tr>`;
        return;
      }
      rows.forEach((d, i) => {
        const globalIdx = startIdx + i;
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td>${globalIdx + 1}</td>
          <td>
            <span class="doc-type-badge">${d.doc_type}</span>
            <div class="mono" style="font-weight:600;">No. ${d.nomor_daftar || '-'}</div>
            <div class="cell-subtext">${d.tanggal_daftar || '-'}</div>
          </td>
          <td>
            <div style="font-weight:500;">${d.entitas || '-'}</div>
            <div class="cell-subtext mono">${d.nomor_aju}</div>
          </td>
          <td>
            <div><strong>${formatNumber(d.total_qty)}</strong></div>
            <div class="cell-subtext">${d.total_items} jenis barang</div>
          </td>
          <td>
            <div>${d.valuta || 'IDR'} ${formatCurrency(d.total_nilai)}</div>
          </td>
          <td style="text-align: right;">
            <button type="button" class="btn btn-secondary btn-sm" onclick="showItemDetail(${globalIdx})">
              Lihat Item
            </button>
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    function renderDiscrepancyRows(rows, startIdx) {
      const tbody = document.querySelector('#tblDiscrepancy tbody');
      tbody.innerHTML = '';
      if (rows.length === 0) {
        tbody.innerHTML = `<tr><td colspan="6" style="text-align:center; padding:2.5rem; color:#64748b;">Tidak ada selisih item yang ditemukan.</td></tr>`;
        return;
      }
      rows.forEach((itm, i) => {
        const globalIdx = startIdx + i;
        const deltaQtyClass = itm.delta_qty > 0 ? 'delta-plus' : (itm.delta_qty < 0 ? 'delta-minus' : '');
        const deltaNilaiClass = itm.delta_nilai > 0 ? 'delta-plus' : (itm.delta_nilai < 0 ? 'delta-minus' : '');
        const qtyPrefix = itm.delta_qty > 0 ? '+' : '';
        const nilaiPrefix = itm.delta_nilai > 0 ? '+' : '';

        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td>${globalIdx + 1}</td>
          <td>
            <span class="doc-type-badge">${itm.doc_type}</span>
            <div class="mono" style="font-weight:600;">No. ${itm.nomor_daftar}</div>
            <div class="cell-subtext">${itm.tanggal_daftar || '-'}</div>
          </td>
          <td>
            <div class="mono" style="font-weight:600;">${itm.kode_barang}</div>
            <div class="cell-subtext">${itm.nama_barang || '-'}</div>
          </td>
          <td>
            <div>CEISA: ${formatNumber(itm.qty_ceisa)}</div>
            <div>IT Inv: ${formatNumber(itm.qty_it)}</div>
            <div class="${deltaQtyClass}">Selisih: ${qtyPrefix}${formatNumber(itm.delta_qty)}</div>
          </td>
          <td>
            <div>CEISA: ${formatCurrency(itm.nilai_ceisa)}</div>
            <div>IT Inv: ${formatCurrency(itm.nilai_it)}</div>
            <div class="${deltaNilaiClass}">Selisih: ${nilaiPrefix}${formatCurrency(itm.delta_nilai)}</div>
          </td>
          <td>
            <div style="font-weight:600; font-size:0.75rem; color:#b45309;">${itm.status_badge}</div>
            <div class="cell-subtext">${itm.rekomendasi}</div>
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    function renderWaitingRows(rows, startIdx) {
      const tbody = document.querySelector('#tblWaiting tbody');
      tbody.innerHTML = '';
      if (rows.length === 0) {
        tbody.innerHTML = `<tr><td colspan="6" style="text-align:center; padding:2.5rem; color:#64748b;">Tidak ada dokumen yang menunggu file CEISA.</td></tr>`;
        return;
      }
      rows.forEach((d, i) => {
        const globalIdx = startIdx + i;
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td>${globalIdx + 1}</td>
          <td>
            <span class="doc-type-badge">${d.doc_type}</span>
            <div class="mono" style="font-weight:600;">No. ${d.nomor_daftar}</div>
            <div class="cell-subtext">${d.tanggal_daftar || '-'}</div>
          </td>
          <td>
            <div>${d.entitas || '-'}</div>
          </td>
          <td>
            <div class="mono">${d.bpb_no || '-'}</div>
            <div class="cell-subtext">${d.direction}</div>
          </td>
          <td>
            <div><strong>${formatNumber(d.total_qty)}</strong></div>
            <div class="cell-subtext">${d.total_items} item</div>
          </td>
          <td>
            <div style="font-weight:600; font-size:0.75rem; color:#6d28d9;">${d.flag}</div>
            <div class="cell-subtext">${d.rekomendasi}</div>
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    function showItemDetail(globalIdx) {
      const doc = filteredList[globalIdx];
      if (!doc || !doc.items) return;

      document.getElementById('modalTitle').innerText = `${doc.doc_type} No. Daftar ${doc.nomor_daftar}`;
      document.getElementById('modalSub').innerText = `Nomor Aju: ${doc.nomor_aju} &bull; Pemasok/Penerima: ${doc.entitas || '-'}`;

      const tbody = document.querySelector('#tblModal tbody');
      tbody.innerHTML = '';

      doc.items.forEach(itm => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td>${itm.seri_barang || '-'}</td>
          <td class="mono"><strong>${itm.kode_barang}</strong></td>
          <td>${itm.nama_barang || '-'}</td>
          <td>${itm.satuan}</td>
          <td><strong>${formatNumber(itm.qty)}</strong></td>
        `;
        tbody.appendChild(tr);
      });

      document.getElementById('itemModal').style.display = 'flex';
    }

    function closeModal() {
      document.getElementById('itemModal').style.display = 'none';
    }

    function showLoading(msg) {
      document.getElementById('loadingMsg').innerText = msg;
      document.getElementById('loadingOverlay').style.display = 'flex';
    }
    function hideLoading() {
      document.getElementById('loadingOverlay').style.display = 'none';
    }

    // Drag and Drop listeners
    function setupDrag(id, type) {
      const el = document.getElementById(id);
      el.addEventListener('dragover', (e) => { e.preventDefault(); el.classList.add('dragover'); });
      el.addEventListener('dragleave', () => { el.classList.remove('dragover'); });
      el.addEventListener('drop', (e) => {
        e.preventDefault();
        el.classList.remove('dragover');
        if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
          handleFileChange(type, e.dataTransfer.files);
        }
      });
    }

    window.addEventListener('DOMContentLoaded', () => {
      setupDrag('dzCeisa', 'ceisa');
      setupDrag('dzIt', 'it');
    });
  </script>
</body>
</html>
"""

class ReconcileHttpHandler(http.server.BaseHTTPRequestHandler):
    def do_GET(self):
        global LATEST_RESULTS
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path in ["/", "/index.html"]:
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(HTML_PAGE.encode("utf-8"))
            return

        elif path == "/api/export-excel":
            if not LATEST_RESULTS:
                self.send_error(400, "Belum ada rekonsiliasi yang dijalankan.")
                return

            export_reconciliation_xlsx(LATEST_RESULTS, EXPORT_FILE_PATH)
            
            with open(EXPORT_FILE_PATH, "rb") as f:
                content = f.read()

            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", 'attachment; filename="Hasil_Rekonsiliasi_CEISA_vs_IT_Inventory.xlsx"')
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return

        else:
            self.send_error(404, "Not Found")

    def do_POST(self):
        global LATEST_RESULTS
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/api/upload-and-reconcile":
            content_type = self.headers.get("content-type", "")
            if not content_type.startswith("multipart/form-data"):
                self.send_error(400, "Bad Request: Expected multipart/form-data")
                return

            temp_dir = tempfile.mkdtemp(prefix="reconcile_upload_")
            try:
                fs = cgi.FieldStorage(
                    fp=self.rfile,
                    headers=self.headers,
                    environ={"REQUEST_METHOD": "POST"}
                )

                saved_ceisa = []
                saved_it = []

                if "ceisa_files" in fs:
                    c_items = fs["ceisa_files"]
                    if not isinstance(c_items, list):
                        c_items = [c_items]
                    for item in c_items:
                        if getattr(item, "filename", None):
                            target = os.path.join(temp_dir, os.path.basename(item.filename))
                            with open(target, "wb") as f_out:
                                shutil.copyfileobj(item.file, f_out)
                            saved_ceisa.append(target)

                if "it_files" in fs:
                    i_items = fs["it_files"]
                    if not isinstance(i_items, list):
                        i_items = [i_items]
                    for item in i_items:
                        if getattr(item, "filename", None):
                            target = os.path.join(temp_dir, os.path.basename(item.filename))
                            with open(target, "wb") as f_out:
                                shutil.copyfileobj(item.file, f_out)
                            saved_it.append(target)

                if not saved_ceisa or not saved_it:
                    self.send_error(400, "Harap unggah minimal 1 file CEISA dan 1 file IT Inventory.")
                    return

                LATEST_RESULTS = run_reconciliation(saved_ceisa, saved_it)
                resp = json.dumps(LATEST_RESULTS)
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(resp.encode("utf-8"))

            except Exception as e:
                self.send_error(500, f"Error processing upload: {e}")
            finally:
                shutil.rmtree(temp_dir, ignore_errors=True)
            return

        else:
            self.send_error(404, "Not Found")

    def log_message(self, format, *args):
        sys.stderr.write(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] {args[0]} {args[1]}\n")

def run_server(port=PORT):
    socketserver.TCPServer.allow_reuse_address = True
    active_port = port
    for test_port in [port, 8080, 5000, 8081, 8888, 3000]:
        try:
            httpd = socketserver.TCPServer(("0.0.0.0", test_port), ReconcileHttpHandler)
            active_port = test_port
            break
        except OSError:
            continue
    else:
        print("Error: Tidak ada port yang tersedia!")
        return

    print(f"================================================================")
    print(f" Web Server Rekonsiliasi CEISA vs IT Inventory Aktif!")
    print(f" Akses via Browser: http://localhost:{active_port}")
    print(f"================================================================")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nServer dihentikan.")

if __name__ == "__main__":
    p = int(sys.argv[1]) if len(sys.argv) > 1 else PORT
    run_server(p)
