<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>KlaimPintar RS — Demo Verifikasi & Telaah Pending BPJS</title>
  <script src="https://cdn.tailwindcss.com/3.4.17"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
  <script src="https://unpkg.com/lucide@0.460.0/dist/umd/lucide.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet" />
  <style>
    body { font-family: 'Inter', system-ui, -apple-system, sans-serif; }
    .scrollbar-thin::-webkit-scrollbar { width: 6px; height: 6px; }
    .scrollbar-thin::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 9999px; }
    .scrollbar-thin::-webkit-scrollbar-track { background: transparent; }
  </style>
</head>
<body class="bg-slate-50 text-slate-900 min-h-screen flex flex-col">

  <!-- Toast Notification -->
  <div id="toast" class="fixed bottom-4 right-4 z-50 hidden max-w-sm rounded-xl bg-slate-900 text-white px-4 py-3 text-sm shadow-lg transition-all flex items-center gap-2.5">
    <i data-lucide="check-circle-2" class="w-4 h-4 text-emerald-400 shrink-0"></i>
    <span id="toast-msg">Berhasil</span>
  </div>

  <!-- Top Navbar -->
  <header class="bg-white border-b border-slate-200 sticky top-0 z-30">
    <div class="max-w-7xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-4">
      <div class="flex items-center gap-3 min-w-0">
        <div class="w-9 h-9 rounded-xl bg-teal-600 text-white flex items-center justify-center shrink-0">
          <i data-lucide="shield-check" class="w-5 h-5"></i>
        </div>
        <div class="min-w-0">
          <h1 class="text-sm sm:text-base font-bold text-slate-900 truncate">KlaimPintar RS</h1>
          <p class="text-[11px] text-slate-500 truncate">Demo Verifikasi &amp; Telaah Pending BPJS (Data Simulasi)</p>
        </div>
      </div>

      <!-- Navigation Tabs -->
      <nav class="flex items-center gap-1 bg-slate-100 p-1 rounded-xl">
        <button data-tab="ingest" class="tab-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-medium transition-all flex items-center gap-1.5 bg-white text-teal-700 shadow-sm">
          <i data-lucide="upload-cloud" class="w-4 h-4"></i>
          <span class="hidden sm:inline">Upload &amp; Drive</span>
        </button>
        <button data-tab="review" class="tab-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-medium transition-all flex items-center gap-1.5 text-slate-600 hover:text-slate-900">
          <i data-lucide="git-compare" class="w-4 h-4"></i>
          <span class="hidden sm:inline">Review SEP</span>
          <span id="badge-pending-count" class="ml-0.5 px-1.5 py-0.5 text-[10px] rounded-full bg-amber-100 text-amber-800 font-semibold">6</span>
        </button>
        <button data-tab="dashboard" class="tab-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-medium transition-all flex items-center gap-1.5 text-slate-600 hover:text-slate-900">
          <i data-lucide="bar-chart-3" class="w-4 h-4"></i>
          <span class="hidden sm:inline">Ringkasan</span>
        </button>
      </nav>
    </div>
  </header>

  <main class="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 py-5 sm:py-6">

    <!-- Notice Banner -->
    <div class="mb-5 rounded-xl bg-teal-50 border border-teal-200 px-4 py-3 flex items-start gap-3 text-xs sm:text-sm text-teal-900">
      <i data-lucide="info" class="w-4 h-4 text-teal-600 shrink-0 mt-0.5"></i>
      <div>
        <span class="font-semibold">Mode Simulasi Interaktif:</span> Pratinjau ini berjalan di browser menggunakan data contoh fiktif (tanpa koneksi ke server RS atau Google Drive asli). Kamu bisa menguji alur unggah arsip besar 1–2 GB, pencocokan otomatis nomor SEP, pemilahan skenario sanggahan vs perbaikan, hingga ekspor draf.
      </div>
    </div>

    <!-- ================= TAB 1: INGEST / UPLOAD & DRIVE ================= -->
    <section id="tab-ingest" class="tab-panel space-y-5">
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-5">
        <!-- Left Card: Sumber Rekam Medis Massal (1-2 GB) -->
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col">
          <div class="flex items-center justify-between mb-4">
            <div>
              <h2 class="text-base font-semibold text-slate-900">1. Sumber Rekam Medis (1–2 GB / Bulan)</h2>
              <p class="text-xs text-slate-500 mt-0.5">Pilih unggah arsip WinRAR (.rar/.zip) atau sinkronisasi Google Drive</p>
            </div>
            <span class="px-2.5 py-1 rounded-full text-[11px] font-medium bg-slate-100 text-slate-600">Chunked 5 MB</span>
          </div>

          <!-- Source Switch -->
          <div class="grid grid-cols-2 gap-2 p-1 bg-slate-100 rounded-xl mb-4">
            <button id="src-rar-btn" class="src-btn py-2 px-3 rounded-lg text-xs font-semibold bg-white text-teal-700 shadow-sm flex items-center justify-center gap-1.5">
              <i data-lucide="file-archive" class="w-4 h-4"></i> Arsip WinRAR (.rar)
            </button>
            <button id="src-gdrive-btn" class="src-btn py-2 px-3 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 flex items-center justify-center gap-1.5">
              <i data-lucide="hard-drive" class="w-4 h-4"></i> Google Drive RS
            </button>
          </div>

          <!-- RAR Panel -->
          <div id="panel-rar" class="space-y-4 flex-1">
            <div class="border-2 border-dashed border-slate-300 rounded-xl p-5 text-center hover:border-teal-400 transition-colors bg-slate-50/70">
              <i data-lucide="folder-archive" class="w-8 h-8 text-teal-600 mx-auto mb-2"></i>
              <p class="text-sm font-medium text-slate-800">RM_RawatInap_Desember_2026.rar</p>
              <p class="text-xs text-slate-500 mt-1">Ukuran contoh: 1,48 GB &middot; 312 berkas PDF terkompresi</p>
              <button id="btn-sim-upload-rar" class="mt-3 px-4 py-2 rounded-lg bg-teal-600 hover:bg-teal-700 text-white text-xs font-semibold transition-colors inline-flex items-center gap-1.5">
                <i data-lucide="play" class="w-3.5 h-3.5"></i> Simulasikan Upload &amp; Ekstraksi
              </button>
            </div>
            <div class="grid grid-cols-3 gap-2 text-[11px] text-slate-600">
              <div class="bg-slate-50 border border-slate-200 rounded-lg p-2.5">
                <div class="font-semibold text-slate-800">Resumable</div>
                <div class="text-slate-500">TUS / Multipart</div>
              </div>
              <div class="bg-slate-50 border border-slate-200 rounded-lg p-2.5">
                <div class="font-semibold text-slate-800">Anti Zip-Slip</div>
                <div class="text-slate-500">Sanitasi path aktif</div>
              </div>
              <div class="bg-slate-50 border border-slate-200 rounded-lg p-2.5">
                <div class="font-semibold text-slate-800">Auto-Clean</div>
                <div class="text-slate-500">Hapus temp worker</div>
              </div>
            </div>
          </div>

          <!-- Google Drive Panel -->
          <div id="panel-gdrive" class="space-y-4 flex-1 hidden">
            <div class="border border-slate-200 rounded-xl p-4 bg-slate-50/70 space-y-3">
              <div class="flex items-center justify-between">
                <div class="flex items-center gap-2.5">
                  <div class="w-8 h-8 rounded-lg bg-blue-100 text-blue-700 flex items-center justify-center">
                    <i data-lucide="cloud" class="w-4 h-4"></i>
                  </div>
                  <div>
                    <div class="text-xs font-semibold text-slate-800">Shared Drive: /RM_BPJS/2026-12/</div>
                    <div class="text-[11px] text-slate-500">OAuth 2.0 / Service Account (Read-Only + Output)</div>
                  </div>
                </div>
                <span class="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-emerald-100 text-emerald-700">Terhubung</span>
              </div>
              <div class="text-xs text-slate-600 bg-white rounded-lg border border-slate-200 p-3 space-y-1">
                <div class="flex justify-between"><span>Folder terdeteksi:</span><span class="font-semibold">312 folder SEP</span></div>
                <div class="flex justify-between"><span>Perubahan baru (Changes Feed):</span><span class="font-semibold text-teal-700">6 berkas diperbarui</span></div>
                <div class="flex justify-between"><span>Total kapasitas terpakai:</span><span class="font-semibold">1,48 GB</span></div>
              </div>
              <button id="btn-sim-sync-drive" class="w-full py-2 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold transition-colors inline-flex items-center justify-center gap-1.5">
                <i data-lucide="refresh-cw" class="w-3.5 h-3.5"></i> Simulasikan Sinkronisasi Inkremental
              </button>
            </div>
          </div>

          <!-- Progress Area -->
          <div id="upload-progress-wrap" class="mt-4 hidden">
            <div class="flex items-center justify-between text-xs mb-1.5">
              <span id="upload-status-text" class="font-medium text-slate-700">Mengunggah chunk...</span>
              <span id="upload-pct" class="font-bold text-teal-700">0%</span>
            </div>
            <div class="w-full h-2.5 bg-slate-200 rounded-full overflow-hidden">
              <div id="upload-bar" class="h-full bg-teal-600 rounded-full transition-all duration-150" style="width: 0%"></div>
            </div>
          </div>
        </div>

        <!-- Right Card: Dokumen Telaah Pending BPJS (VPK/AAK) -->
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col">
          <div class="flex items-center justify-between mb-4">
            <div>
              <h2 class="text-base font-semibold text-slate-900">2. Daftar Telaah Pending BPJS (VPK/AAK)</h2>
              <p class="text-xs text-slate-500 mt-0.5">Kunci pencocokan otomatis menggunakan <span class="font-semibold text-slate-700">Nomor SEP</span></p>
            </div>
            <span id="ingest-pending-badge" class="px-2.5 py-1 rounded-full text-[11px] font-medium bg-amber-100 text-amber-800">6 Pending</span>
          </div>

          <!-- Kolom Upload Excel BPJS -->
          <div id="excel-dropzone" class="mb-3 border-2 border-dashed border-emerald-300 hover:border-emerald-500 bg-emerald-50/50 rounded-xl p-4 text-center transition-colors cursor-pointer">
            <input id="excel-file-input" type="file" accept=".xlsx,.xls,.csv" class="hidden" />
            <div class="flex flex-col sm:flex-row items-center justify-between gap-3 text-left">
              <div class="flex items-center gap-3 min-w-0">
                <div class="w-10 h-10 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center shrink-0">
                  <i data-lucide="file-spreadsheet" class="w-5 h-5"></i>
                </div>
                <div class="min-w-0">
                  <div class="text-xs font-semibold text-slate-900">Upload File Excel Pending BPJS (.xlsx / .xls / .csv)</div>
                  <div id="excel-upload-hint" class="text-[11px] text-slate-500 mt-0.5 truncate">Klik atau tarik file Excel dari BPJS ke sini untuk dicocokkan via SEP &amp; OCR</div>
                </div>
              </div>
              <div class="flex items-center gap-1.5 shrink-0">
                <button id="btn-pick-excel" type="button" class="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-semibold transition-colors inline-flex items-center gap-1">
                  <i data-lucide="upload" class="w-3.5 h-3.5"></i> Pilih Excel
                </button>
                <button id="btn-download-template" type="button" title="Unduh contoh format Excel BPJS" class="px-2.5 py-1.5 rounded-lg bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-[11px] font-medium transition-colors inline-flex items-center gap-1">
                  <i data-lucide="download" class="w-3.5 h-3.5"></i> Template
                </button>
              </div>
            </div>
          </div>

          <div class="border border-slate-200 rounded-xl overflow-hidden flex-1 flex flex-col">
            <div class="bg-slate-50 px-3 py-2 border-b border-slate-200 flex items-center justify-between gap-2 text-[11px] font-semibold text-slate-600">
              <span id="excel-active-filename" class="truncate">Berkas: Telaah_Pending_Desember_2026.xlsx (Simulasi)</span>
              <div class="flex items-center gap-2 shrink-0">
                <button id="btn-reset-demo-data" type="button" class="hidden text-[10px] font-semibold text-slate-500 hover:text-slate-800 underline">Reset Contoh</button>
                <span id="excel-parse-status" class="text-emerald-700">Siap Dicocokkan</span>
              </div>
            </div>
            <div class="divide-y divide-slate-100 text-xs max-h-48 overflow-y-auto scrollbar-thin">
              <div id="ingest-preview-list"></div>
            </div>
          </div>

          <!-- Status OCR Matching Bar -->
          <div id="ocr-match-wrap" class="mt-3 hidden">
            <div class="flex items-center justify-between text-[11px] mb-1">
              <span id="ocr-match-text" class="font-medium text-teal-800">Menjalankan OCR &amp; mencocokkan Nomor SEP...</span>
              <span id="ocr-match-pct" class="font-bold text-teal-700">0%</span>
            </div>
            <div class="w-full h-2 bg-teal-100 rounded-full overflow-hidden">
              <div id="ocr-match-bar" class="h-full bg-teal-600 rounded-full transition-all duration-150" style="width: 0%"></div>
            </div>
          </div>

          <div class="mt-4 pt-4 border-t border-slate-100 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-3">
            <div class="text-[11px] text-slate-500">
              Sistem membaca kolom <span class="font-semibold text-slate-700">Nomor SEP</span> di Excel lalu mencocokkan dengan indeks <span class="font-semibold text-slate-700">OCR Rekam Medis</span>.
            </div>
            <button id="btn-run-match" class="px-4 py-2.5 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold transition-colors inline-flex items-center justify-center gap-2 shrink-0">
              <i data-lucide="sparkles" class="w-4 h-4 text-teal-400"></i> Cocokkan Excel &amp; OCR
            </button>
          </div>
        </div>
      </div>

      <!-- Architecture Pipeline Visual -->
      <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">
        <h3 class="text-sm font-semibold text-slate-900 mb-3">Alur Pemrosesan Otomatis</h3>
        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 text-xs">
          <div class="rounded-xl bg-slate-50 border border-slate-200 p-3">
            <div class="text-[10px] font-bold uppercase tracking-wider text-teal-700 mb-1">Langkah 1</div>
            <div class="font-semibold text-slate-800">Upload / Sync Massal</div>
            <p class="text-slate-500 mt-1">Arsip .rar 1–2 GB (chunked) atau sinkronisasi Google Drive API.</p>
          </div>
          <div class="rounded-xl bg-slate-50 border border-slate-200 p-3">
            <div class="text-[10px] font-bold uppercase tracking-wider text-teal-700 mb-1">Langkah 2</div>
            <div class="font-semibold text-slate-800">Ekstraksi &amp; Indeks SEP</div>
            <p class="text-slate-500 mt-1">Regex nama file &amp; OCR ringan untuk mengelompokkan PDF per SEP.</p>
          </div>
          <div class="rounded-xl bg-slate-50 border border-slate-200 p-3">
            <div class="text-[10px] font-bold uppercase tracking-wider text-teal-700 mb-1">Langkah 3</div>
            <div class="font-semibold text-slate-800">Matching VPK/AAK</div>
            <p class="text-slate-500 mt-1">Cocokkan setiap catatan pending BPJS dengan berkas RM berdasarkan SEP.</p>
          </div>
          <div class="rounded-xl bg-slate-50 border border-slate-200 p-3">
            <div class="text-[10px] font-bold uppercase tracking-wider text-teal-700 mb-1">Langkah 4</div>
            <div class="font-semibold text-slate-800">Pilah 2 Skenario</div>
            <p class="text-slate-500 mt-1"><strong>Sanggahan</strong> (ada dasar PNPK/RM) atau <strong>Perbaikan</strong> (berkas kurang).</p>
          </div>
          <div class="rounded-xl bg-slate-50 border border-slate-200 p-3">
            <div class="text-[10px] font-bold uppercase tracking-wider text-teal-700 mb-1">Langkah 5</div>
            <div class="font-semibold text-slate-800">Review &amp; Ekspor</div>
            <p class="text-slate-500 mt-1">Verifikator cek draf &amp; bukti, setujui, lalu ekspor ke paket balikan.</p>
          </div>
        </div>
      </div>
    </section>

    <!-- ================= TAB 2: REVIEW PER SEP (SPLIT SCREEN) ================= -->
    <section id="tab-review" class="tab-panel hidden space-y-4">
      <!-- Filter Bar -->
      <div class="bg-white rounded-2xl border border-slate-200 p-3.5 shadow-sm flex flex-col md:flex-row md:items-center justify-between gap-3">
        <div class="flex flex-wrap items-center gap-1.5">
          <button data-filter="all" id="filter-btn-all" class="filter-btn px-3 py-1.5 rounded-lg text-xs font-semibold bg-slate-900 text-white">Semua (6)</button>
          <button data-filter="sanggahan" class="filter-btn px-3 py-1.5 rounded-lg text-xs font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200 hover:bg-emerald-100">Skenario A: Sanggahan</button>
          <button data-filter="perbaikan" class="filter-btn px-3 py-1.5 rounded-lg text-xs font-semibold bg-amber-50 text-amber-800 border border-amber-200 hover:bg-amber-100">Skenario B: Perbaikan RM</button>
          <button data-filter="selesai" class="filter-btn px-3 py-1.5 rounded-lg text-xs font-semibold bg-slate-100 text-slate-700 hover:bg-slate-200">Siap Ekspor</button>
        </div>
        <div class="relative w-full md:w-72">
          <i data-lucide="search" class="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2"></i>
          <input id="search-sep" type="text" placeholder="Cari Nomor SEP, pasien, atau ICD-10..." class="w-full pl-9 pr-3 py-1.5 rounded-lg border border-slate-300 text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 focus:border-teal-500" />
        </div>
      </div>

      <!-- Split Screen Workspace -->
      <div class="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
        <!-- Left List: Daftar SEP -->
        <div class="lg:col-span-4 bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
          <div class="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
            <span class="text-xs font-semibold text-slate-700">Antrean Klaim per Nomor SEP</span>
            <span id="list-count" class="text-[11px] text-slate-500">6 item</span>
          </div>
          <div id="sep-list" class="divide-y divide-slate-100 max-h-[620px] overflow-y-auto scrollbar-thin"></div>
        </div>

        <!-- Right Detail: Panel Telaah & Editor -->
        <div id="sep-detail" class="lg:col-span-8 bg-white rounded-2xl border border-slate-200 shadow-sm p-5 space-y-5">
          <!-- Populated dynamically -->
        </div>
      </div>
    </section>

    <!-- ================= TAB 3: DASHBOARD RINGKASAN ================= -->
    <section id="tab-dashboard" class="tab-panel hidden space-y-5">
      <!-- KPI Cards -->
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4" id="kpi-grid"></div>

      <!-- Charts -->
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-5">
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">
          <h3 class="text-sm font-semibold text-slate-900 mb-1">Distribusi Keputusan per Skenario</h3>
          <p class="text-xs text-slate-500 mb-4">Hasil pemilahan otomatis berdasarkan pencocokan RM &amp; PNPK</p>
          <div class="relative h-64">
            <canvas id="chart-skenario"></canvas>
          </div>
        </div>
        <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm">
          <h3 class="text-sm font-semibold text-slate-900 mb-1">Potensi Nilai Klaim (Rp) per Kategori</h3>
          <p class="text-xs text-slate-500 mb-4">Nominal simulasi klaim INA-CBG yang sedang ditelaah</p>
          <div class="relative h-64">
            <canvas id="chart-nilai"></canvas>
          </div>
        </div>
      </div>

      <!-- Export Summary Card -->
      <div class="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <h3 class="text-sm font-semibold text-slate-900">Ekspor Laporan Balikan Pending BPJS</h3>
          <p class="text-xs text-slate-500 mt-1">Unduh ringkasan JSON/CSV berisi Nomor SEP, keputusan (Sanggahan / Perbaikan), status review, dan draf jawaban yang sudah kamu sunting.</p>
        </div>
        <button id="btn-export-csv" class="px-4 py-2.5 rounded-xl bg-teal-600 hover:bg-teal-700 text-white text-xs font-semibold transition-colors inline-flex items-center justify-center gap-2 shrink-0">
          <i data-lucide="download" class="w-4 h-4"></i> Unduh Rekap CSV
        </button>
      </div>
    </section>

  </main>

  <script>
    // ---------- SIMULATED DATA (Fiktif untuk Demo) ----------
    const initialClaims = [
      {
        id: 'sep-1',
        sep: '0123R0011226V000101',
        pasien: 'Tn. B*** S*** (54 th)',
        poli: 'Rawat Inap — Kelas 2',
        tglMasuk: '02 Des 2026',
        tglKeluar: '06 Des 2026',
        icd10: 'J18.9 — Pneumonia, unspecified',
        inacbg: 'J-4-16-II (Moderate)',
        tarif: 6450000,
        alasanPending: 'Konfirmasi indikasi rawat inap pneumonia sedang. Lampirkan bukti penunjang foto toraks & saturasi oksigen saat masuk.',
        skenario: 'sanggahan',
        statusReview: 'draft', // 'draft' | 'selesai'
        dokumenRM: [
          { nama: 'SEP_0123R0011226V000101.pdf', status: 'lengkap' },
          { nama: 'Resume_Medis_000101.pdf', status: 'lengkap' },
          { nama: 'Radiologi_Toraks_02Des.pdf', status: 'lengkap' },
          { nama: 'Lab_Darah_Lengkap_CRP.pdf', status: 'lengkap' },
          { nama: 'Billing_Rincian_Biaya.pdf', status: 'lengkap' }
        ],
        temuanValidasi: 'Ditemukan infiltrat paru bilateral pada Radiologi Toraks (02 Des), leukosit 15.800/µL, CRP 84 mg/L, serta SpO2 awal 91% (room air) di Resume Medis. Memenuhi kriteria rawat inap berdasarkan PNPK Pneumonia Komunitas.',
        drafBalikan: `Yth. Tim Verifikator BPJS Kesehatan,\n\nMenanggapi catatan telaah pending untuk Nomor SEP 0123R0011226V000101 (diagnosis J18.9 — Pneumonia), bersama ini kami sampaikan dasar klinis indikasi rawat inap:\n1. Evaluasi awal IGD mencatat SpO2 91% udara ruangan dan takipnea (RR 26x/menit) yang memerlukan terapi oksigen dan observasi ketat.\n2. Hasil foto toraks tanggal 02 Des 2026 menunjukkan infiltrat lobus inferior bilateral.\n3. Pemeriksaan laboratorium mendukung infeksi akut (Leukosit 15.800/µL, CRP 84 mg/L).\n\nSeluruh dokumen penunjang telah terlampir lengkap dalam folder SEP terkait. Mohon dapat dilakukan verifikasi ulang sesuai ketentuan INA-CBG. Terima kasih.`,
        checklistPerbaikan: []
      },
      {
        id: 'sep-2',
        sep: '0123R0011226V000114',
        pasien: 'Ny. S*** R*** (41 th)',
        poli: 'Rawat Inap — Kelas 1',
        tglMasuk: '04 Des 2026',
        tglKeluar: '07 Des 2026',
        icd10: 'A91 — Dengue haemorrhagic fever',
        inacbg: 'A-4-13-I (Mild)',
        tarif: 3820000,
        alasanPending: 'Konfirmasi kenaikan hematokrit ≥20% atau tanda kebocoran plasma untuk penegakan kode A91 (DBD).',
        skenario: 'perbaikan',
        statusReview: 'draft',
        dokumenRM: [
          { nama: 'SEP_0123R0011226V000114.pdf', status: 'lengkap' },
          { nama: 'Resume_Medis_000114.pdf', status: 'kurang' },
          { nama: 'Lab_Trombosit_Serial.pdf', status: 'lengkap' },
          { nama: 'Billing_Rincian_Biaya.pdf', status: 'lengkap' }
        ],
        temuanValidasi: 'Lab serial menunjukkan penurunan trombosit hingga 72.000/µL dan hematokrit naik 18% (36% → 42,5%), namun bukti USG/foto toraks efusi pleura belum terunggah dan tanda tangan DPJP pada Resume Medis halaman 2 belum lengkap.',
        drafBalikan: `Catatan Internal: Jangan kirim sanggahan sebelum kekurangan dokumen dilengkapi. Jika bukti kebocoran plasma tidak ditemukan setelah evaluasi DPJP, sesuaikan kode diagnosis utama ke A90 (Dengue fever).`,
        checklistPerbaikan: [
          { id: 'c1', teks: 'Lengkapi tanda tangan & nama terang DPJP pada Resume Medis halaman 2.', done: false },
          { id: 'c2', teks: 'Periksa & unggah hasil USG abdomen / foto toraks jika ada bukti efusi pleura atau asites.', done: false },
          { id: 'c3', teks: 'Konfirmasi ke coder: jika tidak ada kebocoran plasma, revisi kode utama menjadi A90.', done: false }
        ]
      },
      {
        id: 'sep-3',
        sep: '0123R0011226V000129',
        pasien: 'Tn. A*** H*** (63 th)',
        poli: 'Rawat Inap — Kelas 3',
        tglMasuk: '08 Des 2026',
        tglKeluar: '12 Des 2026',
        icd10: 'I50.0 — Congestive heart failure',
        inacbg: 'I-4-12-II (Moderate)',
        tarif: 5980000,
        alasanPending: 'Diminta penjelasan penggunaan kode sekunder N18.4 (CKD Stage 4) dan bukti penunjang laju filtrasi glomerulus (eGFR).',
        skenario: 'sanggahan',
        statusReview: 'draft',
        dokumenRM: [
          { nama: 'SEP_0123R0011226V000129.pdf', status: 'lengkap' },
          { nama: 'Resume_Medis_000129.pdf', status: 'lengkap' },
          { nama: 'Lab_Ureum_Kreatinin.pdf', status: 'lengkap' },
          { nama: 'Ekokardiografi_09Des.pdf', status: 'lengkap' }
        ],
        temuanValidasi: 'Hasil kreatinin serum 3,8 mg/dL (riwayat konsisten pada kunjungan poli Oktober & November 2026) dengan eGFR 19 mL/min/1.73m² serta terapi furosemid IV dan penyesuaian dosis. Valid sebagai komorbiditas sekunder N18.4.',
        drafBalikan: `Yth. Tim Verifikator BPJS Kesehatan,\n\nTerkait konfirmasi kode sekunder N18.4 pada SEP 0123R0011226V000129, berikut bukti klinis yang mendukung:\n1. Nilai kreatinin serum 3,8 mg/dL dengan estimasi eGFR 19 mL/min/1.73m² (terlampir pada Lab_Ureum_Kreatinin.pdf).\n2. Kondisi ini memengaruhi tatalaksana rawat inap melalui penyesuaian dosis diuretik dan pemantauan keseimbangan cairan harian.\n\nDengan demikian pengkodean diagnosis sekunder N18.4 telah sesuai dengan kaidah koding dan tatalaksana klinis. Terima kasih.`,
        checklistPerbaikan: []
      },
      {
        id: 'sep-4',
        sep: '0123R0011226V000142',
        pasien: 'An. R*** P*** (7 th)',
        poli: 'Rawat Inap — Kelas 2',
        tglMasuk: '10 Des 2026',
        tglKeluar: '12 Des 2026',
        icd10: 'A09.0 — Infectious gastroenteritis',
        inacbg: 'K-4-17-I (Mild)',
        tarif: 2450000,
        alasanPending: 'Berkas lembar observasi tanda vital & balance cairan tidak ditemukan dalam arsip klaim.',
        skenario: 'perbaikan',
        statusReview: 'draft',
        dokumenRM: [
          { nama: 'SEP_0123R0011226V000142.pdf', status: 'lengkap' },
          { nama: 'Resume_Medis_000142.pdf', status: 'lengkap' },
          { nama: 'Lembar_Observasi_TTV.pdf', status: 'hilang' },
          { nama: 'Billing_Rincian_Biaya.pdf', status: 'lengkap' }
        ],
        temuanValidasi: 'Pada arsip hasil ekstraksi WinRAR untuk SEP ini, file Lembar Observasi TTV & Balance Cairan belum ada. Perlu scan ulang dari unit Rekam Medis sebelum diajukan kembali.',
        drafBalikan: `Catatan Internal: Berkas fisik tidak lengkap di dalam arsip bulan Desember. Segera lengkapi scan Lembar Observasi TTV sebelum submit ulang klaim.`,
        checklistPerbaikan: [
          { id: 'c4', teks: 'Scan & unggah Lembar Observasi Tanda Vital dan Balance Cairan (10–12 Des 2026).', done: false },
          { id: 'c5', teks: 'Pastikan nama file menyertakan nomor SEP 0123R0011226V000142 agar terindeks otomatis.', done: false }
        ]
      },
      {
        id: 'sep-5',
        sep: '0123R0011226V000158',
        pasien: 'Ny. D*** M*** (32 th)',
        poli: 'Rawat Inap — Kelas 2',
        tglMasuk: '14 Des 2026',
        tglKeluar: '17 Des 2026',
        icd10: 'O82.0 — Delivery by elective caesarean',
        inacbg: 'O-6-10-II (Moderate)',
        tarif: 7100000,
        alasanPending: 'Konfirmasi indikasi medis tindakan seksio sesarea (SC) dibandingkan persalinan normal.',
        skenario: 'sanggahan',
        statusReview: 'draft',
        dokumenRM: [
          { nama: 'SEP_0123R0011226V000158.pdf', status: 'lengkap' },
          { nama: 'Resume_Medis_000158.pdf', status: 'lengkap' },
          { nama: 'Laporan_Operasi_SC.pdf', status: 'lengkap' },
          { nama: 'Partograf_KTG.pdf', status: 'lengkap' }
        ],
        temuanValidasi: 'Resume Medis & Laporan Operasi mencatat indikasi riwayat SC sebelumnya (bekas SC < 2 tahun) disertai malpresentasi bokong pada USG trimester III. Indikasi medis SC terdokumentasi jelas.',
        drafBalikan: `Yth. Tim Verifikator BPJS Kesehatan,\n\nMenjawab permintaan konfirmasi indikasi tindakan seksio sesarea untuk SEP 0123R0011226V000158:\n1. Pasien memiliki riwayat seksio sesarea sebelumnya (< 2 tahun) dengan risiko ruptur uteri.\n2. Hasil USG terakhir dan pemeriksaan fisik menunjukkan presentasi bokong.\n\nBukti lengkap tercantum pada Resume_Medis_000158.pdf dan Laporan_Operasi_SC.pdf. Mohon dapat diproses lebih lanjut. Terima kasih.`,
        checklistPerbaikan: []
      },
      {
        id: 'sep-6',
        sep: '0123R0011226V000171',
        pasien: 'Tn. H*** W*** (49 th)',
        poli: 'Rawat Jalan — Poli Bedah',
        tglMasuk: '18 Des 2026',
        tglKeluar: '18 Des 2026',
        icd10: 'K80.2 — Calculus of gallbladder',
        inacbg: 'Q-5-44-0 (Rawat Jalan)',
        tarif: 495000,
        alasanPending: 'Tidak ditemukan lampiran hasil USG abdomen yang disebutkan di resume medis.',
        skenario: 'perbaikan',
        statusReview: 'draft',
        dokumenRM: [
          { nama: 'SEP_0123R0011226V000171.pdf', status: 'lengkap' },
          { nama: 'Resume_Rajal_000171.pdf', status: 'lengkap' },
          { nama: 'USG_Abdomen.pdf', status: 'hilang' }
        ],
        temuanValidasi: 'Resume rawat jalan menyebutkan kolelitiasis multipel berdasarkan USG Abdomen, namun lampiran PDF hasil USG tidak ikut tergabung dalam arsip Google Drive.',
        drafBalikan: `Catatan Internal: Ambil file USG Abdomen dari PACS/Radiologi dan tambahkan ke folder SEP 0123R0011226V000171.`,
        checklistPerbaikan: [
          { id: 'c6', teks: 'Unduh hasil USG Abdomen dari sistem Radiologi (tanggal 18 Des 2026).', done: false },
          { id: 'c7', teks: 'Gabungkan ke berkas klaim SEP 0123R0011226V000171 lalu ubah status ke Siap Ekspor.', done: false }
        ]
      }
    ];

    let claims = JSON.parse(JSON.stringify(initialClaims));
    let selectedId = claims[0].id;
    let activeFilter = 'all';
    let searchQuery = '';
    let chartSkenario = null;
    let chartNilai = null;

    // ---------- HELPERS ----------
    function formatRupiah(num) {
      return 'Rp ' + Number(num || 0).toLocaleString('id-ID');
    }

    function escapeHtml(str) {
      return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
    }

    let toastTimer = null;
    function showToast(message) {
      const toast = document.getElementById('toast');
      document.getElementById('toast-msg').textContent = message;
      toast.classList.remove('hidden');
      if (toastTimer) clearTimeout(toastTimer);
      toastTimer = setTimeout(() => toast.classList.add('hidden'), 2800);
    }

    function refreshIcons() {
      if (window.lucide && typeof window.lucide.createIcons === 'function') {
        window.lucide.createIcons();
      }
    }

    // ---------- TABS ----------
    function switchTab(tabName) {
      document.querySelectorAll('.tab-panel').forEach(p => p.classList.add('hidden'));
      document.getElementById('tab-' + tabName).classList.remove('hidden');

      document.querySelectorAll('.tab-btn').forEach(btn => {
        const isActive = btn.dataset.tab === tabName;
        btn.classList.toggle('bg-white', isActive);
        btn.classList.toggle('text-teal-700', isActive);
        btn.classList.toggle('shadow-sm', isActive);
        btn.classList.toggle('text-slate-600', !isActive);
      });

      if (tabName === 'dashboard') {
        renderDashboard();
      } else if (tabName === 'review') {
        renderSepList();
        renderSepDetail();
      }
      refreshIcons();
    }

    document.querySelectorAll('.tab-btn').forEach(btn => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    // ---------- TAB 1: UPLOAD & DRIVE LOGIC ----------
    const srcRarBtn = document.getElementById('src-rar-btn');
    const srcGdriveBtn = document.getElementById('src-gdrive-btn');
    const panelRar = document.getElementById('panel-rar');
    const panelGdrive = document.getElementById('panel-gdrive');

    srcRarBtn.addEventListener('click', () => {
      panelRar.classList.remove('hidden');
      panelGdrive.classList.add('hidden');
      srcRarBtn.className = 'src-btn py-2 px-3 rounded-lg text-xs font-semibold bg-white text-teal-700 shadow-sm flex items-center justify-center gap-1.5';
      srcGdriveBtn.className = 'src-btn py-2 px-3 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 flex items-center justify-center gap-1.5';
    });

    srcGdriveBtn.addEventListener('click', () => {
      panelGdrive.classList.remove('hidden');
      panelRar.classList.add('hidden');
      srcGdriveBtn.className = 'src-btn py-2 px-3 rounded-lg text-xs font-semibold bg-white text-blue-700 shadow-sm flex items-center justify-center gap-1.5';
      srcRarBtn.className = 'src-btn py-2 px-3 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 flex items-center justify-center gap-1.5';
    });

    let progressInterval = null;
    function simulateProgress(steps, doneMsg) {
      const wrap = document.getElementById('upload-progress-wrap');
      const bar = document.getElementById('upload-bar');
      const pctEl = document.getElementById('upload-pct');
      const txtEl = document.getElementById('upload-status-text');
      wrap.classList.remove('hidden');
      if (progressInterval) clearInterval(progressInterval);
      let pct = 0;
      bar.style.width = '0%';
      pctEl.textContent = '0%';
      progressInterval = setInterval(() => {
        pct = Math.min(100, pct + 8);
        bar.style.width = pct + '%';
        pctEl.textContent = pct + '%';
        const stepIdx = Math.min(steps.length - 1, Math.floor((pct / 100) * steps.length));
        txtEl.textContent = steps[stepIdx];
        if (pct >= 100) {
          clearInterval(progressInterval);
          progressInterval = null;
          showToast(doneMsg);
        }
      }, 90);
    }

    document.getElementById('btn-sim-upload-rar').addEventListener('click', () => {
      simulateProgress(
        [
          'Mengunggah chunk 5 MB ke Object Storage...',
          'Verifikasi checksum & sanitasi path (anti Zip-Slip)...',
          'Mengekstrak 312 PDF dari arsip WinRAR...',
          'Mengindeks nomor SEP (Regex + OCR ringan)...'
        ],
        'Arsip 1,48 GB berhasil diekstrak & terindeks per Nomor SEP!'
      );
    });

    document.getElementById('btn-sim-sync-drive').addEventListener('click', () => {
      simulateProgress(
        [
          'Membaca Google Drive Changes Feed...',
          'Streaming 6 berkas terbaru dari Shared Drive...',
          'Memperbarui indeks Nomor SEP di database...'
        ],
        'Sinkronisasi Google Drive selesai (6 pembaruan terdeteksi)!'
      );
    });

    // ---------- EXCEL BPJS UPLOAD, PARSE & OCR MATCH ----------
    const excelDropzone = document.getElementById('excel-dropzone');
    const excelFileInput = document.getElementById('excel-file-input');
    const btnPickExcel = document.getElementById('btn-pick-excel');
    const btnDownloadTemplate = document.getElementById('btn-download-template');
    const btnResetDemo = document.getElementById('btn-reset-demo-data');

    function pickColumnValue(row, patterns) {
      const keys = Object.keys(row);
      for (const pat of patterns) {
        const hit = keys.find(k => pat.test(k.toLowerCase()));
        if (hit && row[hit] !== undefined && String(row[hit]).trim() !== '') {
          return String(row[hit]).trim();
        }
      }
      return '';
    }

    function parseRupiahNumber(val) {
      if (!val) return 0;
      const digits = String(val).replace(/[^0-9]/g, '');
      return digits ? parseInt(digits, 10) : 0;
    }

    function inferScenarioFromReason(reason) {
      const lower = String(reason || '').toLowerCase();
      const missingKeywords = ['tidak ada', 'tidak ditemukan', 'belum', 'hilang', 'tanda tangan', 'lampirkan', 'kurang', 'scan', 'resume', 'lembar observasi'];
      if (missingKeywords.some(k => lower.includes(k))) return 'perbaikan';
      return 'sanggahan';
    }

    function handleExcelFile(file) {
      if (!file) return;
      if (typeof XLSX === 'undefined') {
        showToast('Library pembaca Excel belum termuat. Coba muat ulang halaman.');
        return;
      }
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheetName = workbook.SheetNames[0];
          const sheet = workbook.Sheets[firstSheetName];
          const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });

          if (!rows.length) {
            showToast('File Excel kosong atau tidak memiliki baris data.');
            return;
          }

          const parsedClaims = [];
          rows.forEach((row, idx) => {
            const sep = pickColumnValue(row, [/no\.?\s*sep/, /nomor\s*sep/, /sep/]) || Object.values(row)[0];
            if (!sep || String(sep).trim() === '') return;

            const sepStr = String(sep).trim();
            const pasien = pickColumnValue(row, [/pasien/, /nama/]) || `Pasien Demo #${idx + 1}`;
            const icd10 = pickColumnValue(row, [/icd/, /diagnos/, /kode/]) || 'Belum terpetakan (cek OCR Resume)';
            const inacbg = pickColumnValue(row, [/ina.?cbg/, /cbg/, /grup/]) || 'Menunggu verifikasi';
            const tarifRaw = pickColumnValue(row, [/tarif/, /biaya/, /nominal/, /klaim/, /tagihan/]);
            const tarif = parseRupiahNumber(tarifRaw) || 0;
            const alasan = pickColumnValue(row, [/alasan/, /pending/, /keterangan/, /catatan/, /telaah/, /uraian/]) || 'Konfirmasi kesesuaian dokumen klaim & penunjang medis.';
            const skenario = inferScenarioFromReason(alasan);

            parsedClaims.push({
              id: 'xl-' + (idx + 1) + '-' + Date.now(),
              sep: sepStr,
              pasien: pasien,
              poli: pickColumnValue(row, [/poli/, /pelayanan/, /rawat/, /kelas/]) || 'Rawat Inap / Jalan',
              tglMasuk: pickColumnValue(row, [/masuk/, /tgl/, /tanggal/]) || '-',
              tglKeluar: pickColumnValue(row, [/keluar/, /pulang/]) || '-',
              icd10: icd10,
              inacbg: inacbg,
              tarif: tarif,
              alasanPending: alasan,
              skenario: skenario,
              statusReview: 'draft',
              dokumenRM: [
                { nama: `SEP_${sepStr}.pdf`, status: 'lengkap' },
                { nama: `Resume_Medis_${sepStr.slice(-6)}.pdf`, status: skenario === 'sanggahan' ? 'lengkap' : 'kurang' },
                { nama: `Penunjang_OCR_${sepStr.slice(-6)}.pdf`, status: skenario === 'sanggahan' ? 'lengkap' : 'hilang' }
              ],
              temuanValidasi: skenario === 'sanggahan'
                ? `Hasil OCR menemukan Nomor SEP ${sepStr} pada berkas arsip RM. Bukti klinis awal tersedia untuk menyusun draf sanggahan (mohon verifikasi ulang di panel kanan).`
                : `Catatan pending mengindikasikan kekurangan dokumen/kelengkapan RM untuk SEP ${sepStr}. Sistem menandai item ini ke daftar perbaikan internal.`,
              drafBalikan: skenario === 'sanggahan'
                ? `Yth. Tim Verifikator BPJS Kesehatan,

Menanggapi catatan telaah pending untuk Nomor SEP ${sepStr} (${icd10}):
"${alasan}"

Berdasarkan hasil penelaahan rekam medis dan bukti penunjang terindeks pada folder SEP terkait, tindakan dan pengkodean telah sesuai dengan indikasi klinis pasien. Mohon dapat dilakukan verifikasi ulang. Terima kasih.`
                : `Catatan Internal: Segera lengkapi kekurangan berkas yang diminta BPJS untuk SEP ${sepStr} sebelum dikirim ulang:
- ${alasan}`,
              checklistPerbaikan: skenario === 'perbaikan'
                ? [
                    { id: `chk-xl-${idx}-1`, teks: `Periksa kelengkapan dokumen sesuai catatan BPJS: "${alasan}"`, done: false },
                    { id: `chk-xl-${idx}-2`, teks: `Pastikan file PDF hasil scan menyertakan Nomor SEP ${sepStr} agar terbaca OCR.`, done: false }
                  ]
                : []
            });
          });

          if (!parsedClaims.length) {
            showToast('Tidak ditemukan baris dengan Nomor SEP yang valid di file tersebut.');
            return;
          }

          claims = parsedClaims;
          selectedId = claims[0].id;
          activeFilter = 'all';
          searchQuery = '';
          document.getElementById('search-sep').value = '';
          document.getElementById('excel-active-filename').textContent = `Berkas: ${file.name} (${claims.length} baris)`;
          document.getElementById('excel-upload-hint').textContent = `Berhasil memuat ${claims.length} Nomor SEP dari ${file.name}`;
          document.getElementById('excel-parse-status').textContent = `${claims.length} SEP Terbaca`;
          document.getElementById('ingest-pending-badge').textContent = `${claims.length} Pending`;
          btnResetDemo.classList.remove('hidden');

          renderIngestPreview();
          updateBadgeCounts();
          refreshIcons();
          showToast(`Excel terbaca: ${claims.length} Nomor SEP siap dicocokkan dengan OCR!`);
        } catch (err) {
          showToast('Gagal membaca file Excel. Pastikan formatnya .xlsx, .xls, atau .csv.');
        }
      };
      reader.readAsArrayBuffer(file);
    }

    btnPickExcel.addEventListener('click', (e) => {
      e.stopPropagation();
      excelFileInput.click();
    });

    excelDropzone.addEventListener('click', (e) => {
      if (e.target.closest('#btn-download-template')) return;
      excelFileInput.click();
    });

    excelFileInput.addEventListener('change', (e) => {
      if (e.target.files && e.target.files[0]) {
        handleExcelFile(e.target.files[0]);
      }
      excelFileInput.value = '';
    });

    excelDropzone.addEventListener('dragover', (e) => {
      e.preventDefault();
      excelDropzone.classList.add('border-emerald-600', 'bg-emerald-100/70');
    });

    excelDropzone.addEventListener('dragleave', () => {
      excelDropzone.classList.remove('border-emerald-600', 'bg-emerald-100/70');
    });

    excelDropzone.addEventListener('drop', (e) => {
      e.preventDefault();
      excelDropzone.classList.remove('border-emerald-600', 'bg-emerald-100/70');
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleExcelFile(e.dataTransfer.files[0]);
      }
    });

    btnDownloadTemplate.addEventListener('click', (e) => {
      e.stopPropagation();
      const sampleRows = claims.map(c => ({
        'Nomor SEP': c.sep,
        'Nama Pasien': c.pasien,
        'ICD-10': c.icd10,
        'INA-CBG': c.inacbg,
        'Tarif Klaim': c.tarif,
        'Alasan Pending BPJS': c.alasanPending
      }));
      if (typeof XLSX !== 'undefined') {
        const ws = XLSX.utils.json_to_sheet(sampleRows);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Pending_BPJS');
        XLSX.writeFile(wb, 'Template_Pending_BPJS_Demo.xlsx');
        showToast('Template Excel BPJS berhasil diunduh!');
      } else {
        showToast('Library Excel belum termuat.');
      }
    });

    btnResetDemo.addEventListener('click', () => {
      claims = JSON.parse(JSON.stringify(initialClaims));
      selectedId = claims[0].id;
      activeFilter = 'all';
      document.getElementById('excel-active-filename').textContent = 'Berkas: Telaah_Pending_Desember_2026.xlsx (Simulasi)';
      document.getElementById('excel-upload-hint').textContent = 'Klik atau tarik file Excel dari BPJS ke sini untuk dicocokkan via SEP & OCR';
      document.getElementById('excel-parse-status').textContent = 'Siap Dicocokkan';
      document.getElementById('ingest-pending-badge').textContent = `${claims.length} Pending`;
      btnResetDemo.classList.add('hidden');
      renderIngestPreview();
      updateBadgeCounts();
      showToast('Kembali menggunakan 6 data contoh demo.');
    });

    let ocrInterval = null;
    document.getElementById('btn-run-match').addEventListener('click', () => {
      const wrap = document.getElementById('ocr-match-wrap');
      const bar = document.getElementById('ocr-match-bar');
      const pctEl = document.getElementById('ocr-match-pct');
      const txtEl = document.getElementById('ocr-match-text');
      wrap.classList.remove('hidden');
      if (ocrInterval) clearInterval(ocrInterval);

      const steps = [
        'Membaca daftar Nomor SEP dari Excel BPJS...',
        'Mencocokkan dengan hasil indeks OCR Rekam Medis...',
        'Memilah Skenario A (Sanggahan) vs Skenario B (Perbaikan RM)...',
        'Menyusun draf jawaban otomatis...'
      ];
      let pct = 0;
      bar.style.width = '0%';
      pctEl.textContent = '0%';
      ocrInterval = setInterval(() => {
        pct = Math.min(100, pct + 15);
        bar.style.width = pct + '%';
        pctEl.textContent = pct + '%';
        const idx = Math.min(steps.length - 1, Math.floor((pct / 100) * steps.length));
        txtEl.textContent = steps[idx];
        if (pct >= 100) {
          clearInterval(ocrInterval);
          ocrInterval = null;
          const nSanggah = claims.filter(c => c.skenario === 'sanggahan').length;
          const nPerbaikan = claims.filter(c => c.skenario === 'perbaikan').length;
          showToast(`Pencocokan selesai: ${nSanggah} Sanggahan, ${nPerbaikan} Perbaikan RM.`);
          setTimeout(() => switchTab('review'), 250);
        }
      }, 90);
    });

    function renderIngestPreview() {
      const container = document.getElementById('ingest-preview-list');
      container.innerHTML = claims.map(c => `
        <div class="px-3 py-2.5 flex items-center justify-between gap-2 hover:bg-slate-50">
          <div class="min-w-0">
            <div class="font-mono font-semibold text-slate-800 truncate">${escapeHtml(c.sep)}</div>
            <div class="text-[11px] text-slate-500 truncate">${escapeHtml(c.icd10)}</div>
          </div>
          <span class="px-2 py-0.5 rounded-full text-[10px] font-semibold shrink-0 ${
            c.skenario === 'sanggahan' ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-800'
          }">${c.skenario === 'sanggahan' ? 'Cocok • Sanggah' : 'Cocok • Perbaiki'}</span>
        </div>
      `).join('');
    }

    // ---------- TAB 2: REVIEW PER SEP ----------
    function getFilteredClaims() {
      return claims.filter(c => {
        if (activeFilter === 'sanggahan' && c.skenario !== 'sanggahan') return false;
        if (activeFilter === 'perbaikan' && c.skenario !== 'perbaikan') return false;
        if (activeFilter === 'selesai' && c.statusReview !== 'selesai') return false;
        if (searchQuery) {
          const q = searchQuery.toLowerCase();
          const hit = c.sep.toLowerCase().includes(q) ||
                      c.pasien.toLowerCase().includes(q) ||
                      c.icd10.toLowerCase().includes(q) ||
                      c.alasanPending.toLowerCase().includes(q);
          if (!hit) return false;
        }
        return true;
      });
    }

    function updateBadgeCounts() {
      const pendingCount = claims.filter(c => c.statusReview !== 'selesai').length;
      document.getElementById('badge-pending-count').textContent = pendingCount;
      const allBtn = document.getElementById('filter-btn-all');
      if (allBtn) allBtn.textContent = `Semua (${claims.length})`;
    }

    function renderSepList() {
      const filtered = getFilteredClaims();
      document.getElementById('list-count').textContent = filtered.length + ' item';
      const listEl = document.getElementById('sep-list');

      if (filtered.length === 0) {
        listEl.innerHTML = `<div class="p-6 text-center text-xs text-slate-500">Tidak ada klaim SEP yang cocok dengan filter.</div>`;
        return;
      }

      if (!filtered.some(c => c.id === selectedId)) {
        selectedId = filtered[0].id;
      }

      listEl.innerHTML = filtered.map(c => {
        const isSelected = c.id === selectedId;
        const badgeCls = c.skenario === 'sanggahan'
          ? 'bg-emerald-100 text-emerald-700'
          : 'bg-amber-100 text-amber-800';
        const badgeLabel = c.skenario === 'sanggahan' ? 'Sanggahan' : 'Perbaikan RM';
        return `
          <button data-select-id="${c.id}" class="sep-row w-full text-left px-4 py-3.5 transition-colors border-l-4 ${
            isSelected ? 'bg-teal-50/70 border-teal-600' : 'border-transparent hover:bg-slate-50'
          }">
            <div class="flex items-center justify-between gap-2 mb-1">
              <span class="font-mono text-xs font-bold text-slate-900 truncate">${escapeHtml(c.sep)}</span>
              <span class="px-2 py-0.5 rounded-full text-[10px] font-semibold shrink-0 ${badgeCls}">${badgeLabel}</span>
            </div>
            <div class="text-xs text-slate-700 font-medium truncate">${escapeHtml(c.pasien)}</div>
            <div class="text-[11px] text-slate-500 truncate mt-0.5">${escapeHtml(c.icd10)}</div>
            <div class="flex items-center justify-between mt-2 text-[11px]">
              <span class="font-semibold text-slate-700">${formatRupiah(c.tarif)}</span>
              <span class="${c.statusReview === 'selesai' ? 'text-emerald-700 font-semibold' : 'text-slate-400'}">
                ${c.statusReview === 'selesai' ? '✓ Siap Ekspor' : 'Menunggu Review'}
              </span>
            </div>
          </button>
        `;
      }).join('');

      listEl.querySelectorAll('.sep-row').forEach(btn => {
        btn.addEventListener('click', () => {
          selectedId = btn.dataset.selectId;
          renderSepList();
          renderSepDetail();
        });
      });
    }

    function renderSepDetail() {
      const detailEl = document.getElementById('sep-detail');
      const c = claims.find(x => x.id === selectedId);
      if (!c) {
        detailEl.innerHTML = `<div class="p-8 text-center text-sm text-slate-500">Pilih nomor SEP di sebelah kiri untuk meninjau hasil pencocokan.</div>`;
        return;
      }

      const isSanggah = c.skenario === 'sanggahan';
      const headerBadge = isSanggah
        ? `<span class="px-2.5 py-1 rounded-full text-xs font-semibold bg-emerald-100 text-emerald-800 inline-flex items-center gap-1"><i data-lucide="shield-check" class="w-3.5 h-3.5"></i> Skenario A: Ada Dasar Kuat (Buat Sanggahan)</span>`
        : `<span class="px-2.5 py-1 rounded-full text-xs font-semibold bg-amber-100 text-amber-800 inline-flex items-center gap-1"><i data-lucide="wrench" class="w-3.5 h-3.5"></i> Skenario B: Kekurangan Internal (Perbaiki RM)</span>`;

      const checklistHtml = !isSanggah ? `
        <div class="rounded-xl border border-amber-200 bg-amber-50/60 p-4 space-y-2.5">
          <div class="text-xs font-semibold text-amber-900 flex items-center gap-1.5">
            <i data-lucide="list-checks" class="w-4 h-4"></i> Checklist Perbaikan Rekam Medis Internal
          </div>
          <div class="space-y-2">
            ${c.checklistPerbaikan.map(item => `
              <label class="flex items-start gap-2.5 text-xs text-slate-800 cursor-pointer bg-white border border-amber-200/70 rounded-lg p-2.5">
                <input type="checkbox" data-check-id="${item.id}" class="chk-fix mt-0.5 rounded text-teal-600 focus:ring-teal-500" ${item.done ? 'checked' : ''} />
                <span class="${item.done ? 'line-through text-slate-400' : ''}">${escapeHtml(item.teks)}</span>
              </label>
            `).join('')}
          </div>
        </div>
      ` : '';

      detailEl.innerHTML = `
        <!-- Header -->
        <div class="flex flex-col sm:flex-row sm:items-start justify-between gap-3 pb-4 border-b border-slate-200">
          <div>
            <div class="flex flex-wrap items-center gap-2 mb-1.5">
              <span class="font-mono text-sm sm:text-base font-bold text-slate-900">${escapeHtml(c.sep)}</span>
              ${c.statusReview === 'selesai' ? '<span class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-teal-100 text-teal-800">SIAP EKSPOR</span>' : ''}
            </div>
            <p class="text-xs text-slate-600">${escapeHtml(c.pasien)} &middot; ${escapeHtml(c.poli)} &middot; ${escapeHtml(c.tglMasuk)} – ${escapeHtml(c.tglKeluar)}</p>
          </div>
          <div class="text-left sm:text-right shrink-0">
            <div class="text-[11px] text-slate-500">Tarif INA-CBG (${escapeHtml(c.inacbg)})</div>
            <div class="text-base font-bold text-slate-900">${formatRupiah(c.tarif)}</div>
          </div>
        </div>

        <!-- Scenario Banner & Toggle -->
        <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          ${headerBadge}
          <button id="btn-switch-scenario" class="text-xs font-medium text-slate-600 hover:text-teal-700 underline underline-offset-2 self-start sm:self-auto">
            Ubah ke ${isSanggah ? 'Skenario B (Perbaikan)' : 'Skenario A (Sanggahan)'}
          </button>
        </div>

        <!-- Pending vs Evidence Grid -->
        <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
          <div class="rounded-xl bg-rose-50/70 border border-rose-200 p-3.5">
            <div class="text-[11px] font-bold uppercase tracking-wider text-rose-700 mb-1">Catatan Pending BPJS (VPK/AAK)</div>
            <p class="text-xs text-slate-800 leading-relaxed">${escapeHtml(c.alasanPending)}</p>
            <div class="mt-2 pt-2 border-t border-rose-200/70 text-[11px] text-slate-600">
              Kode utama: <span class="font-semibold text-slate-800">${escapeHtml(c.icd10)}</span>
            </div>
          </div>

          <div class="rounded-xl bg-slate-50 border border-slate-200 p-3.5">
            <div class="text-[11px] font-bold uppercase tracking-wider text-slate-600 mb-1">Hasil Validasi RM &amp; PNPK</div>
            <p class="text-xs text-slate-800 leading-relaxed">${escapeHtml(c.temuanValidasi)}</p>
          </div>
        </div>

        <!-- Indexed Files -->
        <div>
          <div class="text-xs font-semibold text-slate-700 mb-2">Berkas RM Terindeks untuk Nomor SEP Ini</div>
          <div class="flex flex-wrap gap-2">
            ${c.dokumenRM.map(d => {
              const cls = d.status === 'lengkap'
                ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                : d.status === 'kurang'
                  ? 'bg-amber-50 border-amber-200 text-amber-800'
                  : 'bg-rose-50 border-rose-200 text-rose-800';
              const lbl = d.status === 'lengkap' ? 'Lengkap' : d.status === 'kurang' ? 'Perlu Dilengkapi' : 'Belum Ada';
              return `
                <div class="px-2.5 py-1.5 rounded-lg border text-[11px] font-medium inline-flex items-center gap-1.5 ${cls}">
                  <i data-lucide="${d.status === 'lengkap' ? 'file-check-2' : 'file-warning'}" class="w-3.5 h-3.5"></i>
                  <span>${escapeHtml(d.nama)}</span>
                  <span class="opacity-75">(${lbl})</span>
                </div>
              `;
            }).join('')}
          </div>
        </div>

        ${checklistHtml}

        <!-- Draft Editor -->
        <div>
          <div class="flex items-center justify-between mb-1.5">
            <label for="draft-textarea" class="text-xs font-semibold text-slate-700">
              ${isSanggah ? 'Draf Jawaban Telaah / Sanggahan (Otomatis, dapat disunting)' : 'Catatan Tindak Lanjut Internal'}
            </label>
            <button id="btn-copy-draft" class="text-[11px] font-semibold text-teal-700 hover:text-teal-800 inline-flex items-center gap-1">
              <i data-lucide="copy" class="w-3.5 h-3.5"></i> Salin Teks
            </button>
          </div>
          <textarea id="draft-textarea" rows="6" class="w-full rounded-xl border border-slate-300 p-3 text-xs leading-relaxed text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-500 focus:border-teal-500">${escapeHtml(c.drafBalikan)}</textarea>
        </div>

        <!-- Action Footer -->
        <div class="pt-3 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div class="text-[11px] text-slate-500">Perubahan draf disimpan otomatis di sesi pratinjau ini.</div>
          <div class="flex items-center gap-2">
            <button id="btn-toggle-approve" class="px-4 py-2 rounded-xl text-xs font-semibold transition-colors inline-flex items-center gap-1.5 ${
              c.statusReview === 'selesai'
                ? 'bg-slate-200 hover:bg-slate-300 text-slate-800'
                : 'bg-teal-600 hover:bg-teal-700 text-white'
            }">
              <i data-lucide="${c.statusReview === 'selesai' ? 'rotate-ccw' : 'check'}" class="w-4 h-4"></i>
              ${c.statusReview === 'selesai' ? 'Kembalikan ke Draft' : 'Setujui & Tandai Siap Ekspor'}
            </button>
          </div>
        </div>
      `;

      // Bind dynamic listeners
      document.getElementById('draft-textarea').addEventListener('input', (e) => {
        c.drafBalikan = e.target.value;
      });

      document.getElementById('btn-copy-draft').addEventListener('click', () => {
        const text = c.drafBalikan;
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(text).then(() => showToast('Draf disalin ke clipboard!')).catch(() => fallbackCopy(text));
        } else {
          fallbackCopy(text);
        }
      });

      document.getElementById('btn-switch-scenario').addEventListener('click', () => {
        c.skenario = isSanggah ? 'perbaikan' : 'sanggahan';
        if (c.skenario === 'perbaikan' && c.checklistPerbaikan.length === 0) {
          c.checklistPerbaikan = [
            { id: 'auto-' + Date.now(), teks: 'Lengkapi dokumen pendukung yang diminta BPJS sebelum diajukan ulang.', done: false }
          ];
        }
        renderSepList();
        renderSepDetail();
        showToast('Skenario berhasil diperbarui.');
      });

      document.getElementById('btn-toggle-approve').addEventListener('click', () => {
        c.statusReview = c.statusReview === 'selesai' ? 'draft' : 'selesai';
        updateBadgeCounts();
        renderSepList();
        renderSepDetail();
        showToast(c.statusReview === 'selesai' ? `SEP ${c.sep} ditandai Siap Ekspor.` : `SEP ${c.sep} dikembalikan ke Draft.`);
      });

      detailEl.querySelectorAll('.chk-fix').forEach(chk => {
        chk.addEventListener('change', (e) => {
          const item = c.checklistPerbaikan.find(i => i.id === e.target.dataset.checkId);
          if (item) {
            item.done = e.target.checked;
            renderSepDetail();
          }
        });
      });

      refreshIcons();
    }

    function fallbackCopy(text) {
      const ta = document.createElement('textarea');
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      try {
        document.execCommand('copy');
        showToast('Draf disalin ke clipboard!');
      } catch (err) {
        showToast('Gagal menyalin otomatis. Pilih teks secara manual.');
      }
      document.body.removeChild(ta);
    }

    document.querySelectorAll('.filter-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        activeFilter = btn.dataset.filter;
        document.querySelectorAll('.filter-btn').forEach(b => {
          const isAct = b.dataset.filter === activeFilter;
          b.classList.toggle('ring-2', isAct);
          b.classList.toggle('ring-teal-500', isAct);
        });
        renderSepList();
        renderSepDetail();
      });
    });

    document.getElementById('search-sep').addEventListener('input', (e) => {
      searchQuery = e.target.value.trim();
      renderSepList();
      renderSepDetail();
    });

    // ---------- TAB 3: DASHBOARD ----------
    function renderDashboard() {
      const sanggahan = claims.filter(c => c.skenario === 'sanggahan');
      const perbaikan = claims.filter(c => c.skenario === 'perbaikan');
      const selesai = claims.filter(c => c.statusReview === 'selesai');

      const totalNilai = claims.reduce((s, c) => s + c.tarif, 0);
      const nilaiSanggahan = sanggahan.reduce((s, c) => s + c.tarif, 0);
      const nilaiPerbaikan = perbaikan.reduce((s, c) => s + c.tarif, 0);

      document.getElementById('kpi-grid').innerHTML = `
        <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
          <div class="text-xs text-slate-500 font-medium">Total Klaim Pending</div>
          <div class="text-2xl font-bold text-slate-900 mt-1">${claims.length} SEP</div>
          <div class="text-xs text-slate-600 mt-1">${formatRupiah(totalNilai)}</div>
        </div>
        <div class="bg-white rounded-2xl border border-emerald-200 p-4 shadow-sm">
          <div class="text-xs text-emerald-700 font-medium">Siap Sanggah (Skenario A)</div>
          <div class="text-2xl font-bold text-emerald-700 mt-1">${sanggahan.length} SEP</div>
          <div class="text-xs text-emerald-700/80 mt-1">${formatRupiah(nilaiSanggahan)}</div>
        </div>
        <div class="bg-white rounded-2xl border border-amber-200 p-4 shadow-sm">
          <div class="text-xs text-amber-800 font-medium">Perbaikan RM (Skenario B)</div>
          <div class="text-2xl font-bold text-amber-700 mt-1">${perbaikan.length} SEP</div>
          <div class="text-xs text-amber-800/80 mt-1">${formatRupiah(nilaiPerbaikan)}</div>
        </div>
        <div class="bg-white rounded-2xl border border-teal-200 p-4 shadow-sm">
          <div class="text-xs text-teal-700 font-medium">Sudah Disetujui Verifikator</div>
          <div class="text-2xl font-bold text-teal-700 mt-1">${selesai.length} / ${claims.length}</div>
          <div class="text-xs text-slate-500 mt-1">Siap masuk paket ekspor</div>
        </div>
      `;

      const ctx1 = document.getElementById('chart-skenario').getContext('2d');
      if (chartSkenario) chartSkenario.destroy();
      chartSkenario = new Chart(ctx1, {
        type: 'doughnut',
        data: {
          labels: ['Skenario A: Sanggahan', 'Skenario B: Perbaikan RM'],
          datasets: [{
            data: [sanggahan.length, perbaikan.length],
            backgroundColor: ['#059669', '#d97706'],
            borderWidth: 0
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { position: 'bottom' } }
        }
      });

      const ctx2 = document.getElementById('chart-nilai').getContext('2d');
      if (chartNilai) chartNilai.destroy();
      chartNilai = new Chart(ctx2, {
        type: 'bar',
        data: {
          labels: ['Sanggahan (Ada Dasar)', 'Perbaikan Internal'],
          datasets: [{
            label: 'Nilai Klaim (Rp)',
            data: [nilaiSanggahan, nilaiPerbaikan],
            backgroundColor: ['#0d9488', '#f59e0b'],
            borderRadius: 8
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { display: false } },
          scales: {
            y: {
              beginAtZero: true,
              ticks: {
                callback: v => 'Rp ' + (v / 1000000).toFixed(1) + ' jt'
              }
            }
          }
        }
      });
    }

    document.getElementById('btn-export-csv').addEventListener('click', () => {
      const headers = ['Nomor SEP', 'Pasien', 'ICD-10', 'INA-CBG', 'Tarif (Rp)', 'Skenario', 'Status Review', 'Draf Jawaban'];
      const rows = claims.map(c => [
        c.sep,
        c.pasien,
        c.icd10,
        c.inacbg,
        c.tarif,
        c.skenario === 'sanggahan' ? 'Skenario A - Sanggahan' : 'Skenario B - Perbaikan RM',
        c.statusReview === 'selesai' ? 'Siap Ekspor' : 'Draft',
        c.drafBalikan.replace(/\r?\n/g, ' ')
      ]);
      const csvContent = [headers, ...rows]
        .map(row => row.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(','))
        .join('\n');

      const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'rekap_telaah_pending_bpjs_demo.csv';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      showToast('File rekap CSV berhasil diunduh!');
    });

    // ---------- INIT ----------
    renderIngestPreview();
    updateBadgeCounts();
    refreshIcons();
  </script>
</body>
</html>
