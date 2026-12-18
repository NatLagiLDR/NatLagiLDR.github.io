/* =========================================================================
   Asisten Generator Surat Undangan - Client-Side Application Logic
   100% browser-side, siap di-host di GitHub Pages (tanpa backend).
   ========================================================================= */

// Konfigurasi Tailwind (dipanggil sebelum/saat load)
if (typeof tailwind !== 'undefined') {
  tailwind.config = {
    theme: {
      extend: {
        fontFamily: {
          sans: ['Inter', 'sans-serif'],
        },
      },
    },
  };
}

// =========================================================================
// STATE MANAGEMENT
// =========================================================================
const state = {
  docxArrayBuffer: null,
  docxFileName: '',
  variables: [],
  excelFileName: '',
  excelHeaders: [],
  excelRows: [],
  selectedRowIndices: new Set(),
  generatedFiles: [],
  lastPreviewPdf: null,
};

const A4_PT = { width: 595.28, height: 841.89 };

// =========================================================================
// UTILITY FUNCTIONS
// =========================================================================
function showToast(message, type = 'info') {
  const container = document.getElementById('toastContainer');
  const colors = {
    info: 'bg-slate-900 text-white border-slate-700',
    success: 'bg-emerald-600 text-white border-emerald-700',
    error: 'bg-rose-600 text-white border-rose-700',
    warning: 'bg-amber-500 text-white border-amber-600',
  };

  const toast = document.createElement('div');
  toast.className = `pointer-events-auto rounded-xl border px-4 py-3 text-xs sm:text-sm font-medium shadow-lg flex items-start gap-2.5 transition-all duration-300 ${colors[type] || colors.info}`;
  toast.innerHTML = `<span class="flex-1">${escapeHtml(message)}</span>`;
  container.appendChild(toast);

  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transform = 'translateY(-8px)';
    setTimeout(() => toast.remove(), 300);
  }, 4200);
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

function formatBytes(bytes) {
  if (bytes === 0) return '0 B';
  const k = 1024;
  const sizes = ['B', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return `${parseFloat((bytes / Math.pow(k, i)).toFixed(1))} ${sizes[i]}`;
}

function sanitizeFilename(name) {
  return (
    String(name || 'Surat')
      .replace(/[<>:"/\\|?*\x00-\x1F]/g, '')
      .replace(/\s+/g, '_')
      .replace(/_+/g, '_')
      .replace(/^_|_$/g, '')
      .slice(0, 120) || 'Surat'
  );
}

function cssLengthToPt(value, fallbackPx, fallbackPt) {
  if (typeof value === 'string' && value.trim()) {
    const match = value.trim().match(/^([0-9.]+)\s*(pt|px|mm|cm|in)?$/i);
    if (match) {
      const num = parseFloat(match[1]);
      const unit = (match[2] || 'px').toLowerCase();
      if (!Number.isNaN(num) && num > 0) {
        if (unit === 'pt') return num;
        if (unit === 'px') return (num * 72) / 96;
        if (unit === 'mm') return (num * 72) / 25.4;
        if (unit === 'cm') return (num * 72) / 2.54;
        if (unit === 'in') return num * 72;
      }
    }
  }
  if (fallbackPx > 0) return (fallbackPx * 72) / 96;
  return fallbackPt;
}

function getSelectedEntries() {
  return state.excelRows
    .map((row, origIndex) => ({ row, origIndex }))
    .filter(({ origIndex }) => state.selectedRowIndices.has(origIndex));
}

function updateStepIndicators() {
  const hasDocx = !!state.docxArrayBuffer;
  const hasVars = state.variables.length > 0;
  const totalRows = state.excelRows.length;
  const hasExcel = totalRows > 0;
  const selectedCount = hasExcel ? state.selectedRowIndices.size : 0;

  document.getElementById('status-1').textContent = hasDocx ? state.docxFileName : 'Belum diunggah';
  document.getElementById('status-2').textContent = hasVars
    ? `${state.variables.length} variabel siap`
    : hasDocx
      ? 'Tidak ada variabel'
      : 'Menunggu template';
  document.getElementById('status-3').textContent = hasExcel
    ? selectedCount === totalRows
      ? `${totalRows} penerima (semua)`
      : `${selectedCount}/${totalRows} dipilih`
    : 'Belum diunggah';
  document.getElementById('status-4').textContent =
    hasDocx && hasExcel
      ? selectedCount > 0
        ? `Siap generate (${selectedCount})`
        : 'Pilih min. 1 penerima'
      : 'Lengkapi langkah 1–3';

  const setDone = (id, active, done) => {
    const el = document.getElementById(`indicator-${id}`);
    const badge = el.querySelector('span');
    if (done) {
      el.className = 'flex items-center gap-2.5 p-3 rounded-xl bg-white border border-emerald-200 shadow-sm';
      badge.className = 'w-7 h-7 rounded-full bg-emerald-600 text-white text-xs font-bold flex items-center justify-center shrink-0';
    } else if (active) {
      el.className = 'flex items-center gap-2.5 p-3 rounded-xl bg-white border border-indigo-200 shadow-sm';
      badge.className = 'w-7 h-7 rounded-full bg-indigo-600 text-white text-xs font-bold flex items-center justify-center shrink-0';
    } else {
      el.className = 'flex items-center gap-2.5 p-3 rounded-xl bg-white border border-slate-200';
      badge.className = 'w-7 h-7 rounded-full bg-slate-200 text-slate-600 text-xs font-bold flex items-center justify-center shrink-0';
    }
  };

  setDone(1, !hasDocx, hasDocx);
  setDone(2, hasDocx && !hasExcel, hasDocx && hasVars);
  setDone(3, hasDocx && !hasExcel, hasExcel);
  setDone(4, hasDocx && hasExcel && selectedCount > 0, false);
}

// =========================================================================
// STEP 1: DOCX PARSING & VARIABLE DETECTION
// =========================================================================
function extractVariablesFromDocx(arrayBuffer) {
  const zip = new PizZip(arrayBuffer);
  const xmlFiles = Object.keys(zip.files).filter((path) => /^word\/(document|header\d+|footer\d+)\.xml$/.test(path));
  const foundVars = new Set();

  xmlFiles.forEach((path) => {
    const content = zip.file(path).asText();
    // Hapus tag XML di dalam kurung kurawal agar {{</w:t><w:t>nama}} tetap terbaca
    const plainText = content.replace(/<[^>]+>/g, '');
    const regex = /\{\{\s*([^{}\s]+)\s*\}\}/g;
    let match;
    while ((match = regex.exec(plainText)) !== null) {
      if (match[1]) {
        foundVars.add(match[1].trim());
      }
    }
  });

  return Array.from(foundVars);
}

function guessDefaultMode(varName) {
  const lower = varName.toLowerCase();
  if (lower.includes('nomor') || lower === 'no_surat' || lower === 'nosurat') {
    return 'auto';
  }
  if (['tanggal', 'hari', 'waktu', 'jam', 'tempat', 'lokasi', 'acara', 'agenda', 'perihal'].some((k) => lower.includes(k))) {
    return 'static';
  }
  return 'dynamic';
}

function findMatchingExcelColumn(varName, headers) {
  if (!headers || headers.length === 0) return '';
  const norm = (s) => s.toLowerCase().replace(/[^a-z0-9]/g, '');
  const target = norm(varName);

  const exact = headers.find((h) => norm(h) === target);
  if (exact) return exact;

  const partial = headers.find((h) => norm(h).includes(target) || target.includes(norm(h)));
  return partial || '';
}

async function handleDocxFile(file) {
  if (!file) return;
  if (!file.name.toLowerCase().endsWith('.docx')) {
    showToast('Harap pilih file Word dengan format .docx', 'error');
    return;
  }

  try {
    const arrayBuffer = await file.arrayBuffer();
    const detectedVars = extractVariablesFromDocx(arrayBuffer);

    state.docxArrayBuffer = arrayBuffer;
    state.docxFileName = file.name;

    const currentMonthRoman = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'][new Date().getMonth()];
    const currentYear = new Date().getFullYear();

    state.variables = detectedVars.map((name) => {
      const mode = guessDefaultMode(name);
      return {
        name,
        mode,
        staticValue: '',
        excelColumn: findMatchingExcelColumn(name, state.excelHeaders),
        note: '',
        autoPrefix: '',
        autoStart: 1,
        autoPadding: 3,
        autoSuffix: `/PAN-ACARA/${currentMonthRoman}/${currentYear}`,
      };
    });

    document.getElementById('docxInfoBox').classList.remove('hidden');
    document.getElementById('docxFileName').textContent = file.name;
    document.getElementById('docxFileSize').textContent = formatBytes(file.size);
    document.getElementById('detectedVarCount').textContent = `${detectedVars.length} variabel terdeteksi`;

    const badgesEl = document.getElementById('detectedVarBadges');
    if (detectedVars.length === 0) {
      badgesEl.innerHTML = `<span class="text-xs text-amber-700 bg-amber-50 border border-amber-200 px-3 py-1 rounded-lg">Tidak ditemukan variabel berformat {{nama}}. Pastikan Anda menggunakan kurung kurawal ganda.</span>`;
    } else {
      badgesEl.innerHTML = detectedVars
        .map(
          (v) =>
            `<span class="inline-flex items-center px-2.5 py-1 rounded-lg bg-white border border-indigo-200 text-indigo-700 font-mono text-xs font-medium shadow-sm">{{${escapeHtml(v)}}}</span>`
        )
        .join('');
    }

    renderVariablesEditor();
    updateStepIndicators();
    showToast(`Template "${file.name}" berhasil dibaca (${detectedVars.length} variabel ditemukan).`, 'success');
  } catch (err) {
    console.error(err);
    showToast('Gagal membaca file .docx. Pastikan file tidak rusak atau terpassword.', 'error');
  }
}

// =========================================================================
// STEP 2: VARIABLES EDITOR RENDERING
// =========================================================================
function renderVariablesEditor() {
  const emptyState = document.getElementById('variablesEmptyState');
  const container = document.getElementById('variablesContainer');

  if (!state.docxArrayBuffer || state.variables.length === 0) {
    emptyState.classList.remove('hidden');
    container.classList.add('hidden');
    return;
  }

  emptyState.classList.add('hidden');
  container.classList.remove('hidden');

  container.innerHTML = state.variables
    .map((v, idx) => {
      const columnOptions = [
        `<option value="">-- Pilih kolom Excel --</option>`,
        ...state.excelHeaders.map(
          (col) => `<option value="${escapeHtml(col)}" ${v.excelColumn === col ? 'selected' : ''}>${escapeHtml(col)}</option>`
        ),
      ].join('');

      const sampleAuto = `${v.autoPrefix}${String(Number(v.autoStart) || 1).padStart(Number(v.autoPadding) || 3, '0')}${v.autoSuffix}`;

      return `
        <div class="rounded-xl border border-slate-200 bg-slate-50/70 p-4 space-y-3">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div class="flex items-center gap-2">
              <span class="px-2.5 py-1 rounded-lg bg-indigo-100 text-indigo-800 font-mono text-xs font-bold">{{${escapeHtml(v.name)}}}</span>
            </div>
            <select data-idx="${idx}" class="var-mode-select w-full sm:w-56 px-3 py-1.5 text-xs font-semibold rounded-lg border border-slate-300 bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500">
              <option value="dynamic" ${v.mode === 'dynamic' ? 'selected' : ''}>Dari Kolom Excel (Dinamis)</option>
              <option value="static" ${v.mode === 'static' ? 'selected' : ''}>Teks Tetap (Statis)</option>
              <option value="auto" ${v.mode === 'auto' ? 'selected' : ''}>Penomoran Otomatis</option>
            </select>
          </div>

          <div class="${v.mode === 'dynamic' ? '' : 'hidden'}">
            <label class="block text-[11px] font-medium text-slate-600 mb-1">Ambil nilai dari kolom Excel:</label>
            <select data-idx="${idx}" class="var-col-select w-full px-3 py-2 text-xs rounded-lg border border-slate-300 bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500">
              ${columnOptions}
            </select>
          </div>

          <div class="${v.mode === 'static' ? '' : 'hidden'}">
            <label class="block text-[11px] font-medium text-slate-600 mb-1">Nilai tetap untuk semua surat:</label>
            <input data-idx="${idx}" type="text" value="${escapeHtml(v.staticValue)}" placeholder="Contoh: Sabtu, 20 Desember 2026" class="var-static-input w-full px-3 py-2 text-xs rounded-lg border border-slate-300 bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500" />
          </div>

          <div class="${v.mode === 'auto' ? '' : 'hidden'} space-y-2">
            <div class="grid grid-cols-2 sm:grid-cols-4 gap-2">
              <div>
                <label class="block text-[10px] font-medium text-slate-500 mb-0.5">Awalan (Prefix)</label>
                <input data-idx="${idx}" data-field="autoPrefix" type="text" value="${escapeHtml(v.autoPrefix)}" placeholder="Mis: B-" class="var-auto-input w-full px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 bg-white" />
              </div>
              <div>
                <label class="block text-[10px] font-medium text-slate-500 mb-0.5">Mulai Angka</label>
                <input data-idx="${idx}" data-field="autoStart" type="number" min="1" value="${escapeHtml(v.autoStart)}" class="var-auto-input w-full px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 bg-white" />
              </div>
              <div>
                <label class="block text-[10px] font-medium text-slate-500 mb-0.5">Digit Nol</label>
                <input data-idx="${idx}" data-field="autoPadding" type="number" min="1" max="6" value="${escapeHtml(v.autoPadding)}" class="var-auto-input w-full px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 bg-white" />
              </div>
              <div>
                <label class="block text-[10px] font-medium text-slate-500 mb-0.5">Akhiran (Suffix)</label>
                <input data-idx="${idx}" data-field="autoSuffix" type="text" value="${escapeHtml(v.autoSuffix)}" placeholder="/PAN/XII/2026" class="var-auto-input w-full px-2.5 py-1.5 text-xs rounded-lg border border-slate-300 bg-white" />
              </div>
            </div>
            <p class="text-[11px] text-slate-500">Contoh surat pertama: <strong class="font-mono text-indigo-700">${escapeHtml(sampleAuto)}</strong></p>
          </div>

          <div>
            <input data-idx="${idx}" type="text" value="${escapeHtml(v.note)}" placeholder="Catatan variabel (opsional, misal: pakai gelar lengkap)" class="var-note-input w-full px-2.5 py-1 text-[11px] rounded-md border border-transparent hover:border-slate-200 focus:border-slate-300 bg-transparent focus:bg-white focus:outline-none text-slate-600" />
          </div>
        </div>
      `;
    })
    .join('');

  container.querySelectorAll('.var-mode-select').forEach((sel) => {
    sel.addEventListener('change', (e) => {
      state.variables[Number(e.target.dataset.idx)].mode = e.target.value;
      renderVariablesEditor();
    });
  });

  container.querySelectorAll('.var-col-select').forEach((sel) => {
    sel.addEventListener('change', (e) => {
      state.variables[Number(e.target.dataset.idx)].excelColumn = e.target.value;
    });
  });

  container.querySelectorAll('.var-static-input').forEach((inp) => {
    inp.addEventListener('input', (e) => {
      state.variables[Number(e.target.dataset.idx)].staticValue = e.target.value;
    });
  });

  container.querySelectorAll('.var-auto-input').forEach((inp) => {
    inp.addEventListener('input', (e) => {
      const i = Number(e.target.dataset.idx);
      const field = e.target.dataset.field;
      state.variables[i][field] = e.target.value;
      const v = state.variables[i];
      const previewEl = e.target.closest('.space-y-2').querySelector('strong');
      if (previewEl) {
        previewEl.textContent = `${v.autoPrefix}${String(Number(v.autoStart) || 1).padStart(Number(v.autoPadding) || 3, '0')}${v.autoSuffix}`;
      }
    });
  });

  container.querySelectorAll('.var-note-input').forEach((inp) => {
    inp.addEventListener('input', (e) => {
      state.variables[Number(e.target.dataset.idx)].note = e.target.value;
    });
  });
}

// =========================================================================
// STEP 3: EXCEL / CSV PARSING & SAMPLE DOWNLOAD
// =========================================================================
async function handleExcelFile(file) {
  if (!file) return;
  try {
    const data = await file.arrayBuffer();
    const workbook = XLSX.read(data, { type: 'array' });
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];
    const rows = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

    if (!rows || rows.length === 0) {
      showToast('File Excel/CSV kosong atau tidak memiliki baris data.', 'warning');
      return;
    }

    const headers = Object.keys(rows[0]);
    state.excelFileName = file.name;
    state.excelHeaders = headers;
    state.excelRows = rows;
    state.selectedRowIndices = new Set(rows.map((_, idx) => idx));
    const limitSelect = document.getElementById('excelPreviewLimit');
    if (limitSelect) limitSelect.value = 'all';

    state.variables.forEach((v) => {
      if (v.mode === 'dynamic' && !v.excelColumn) {
        v.excelColumn = findMatchingExcelColumn(v.name, headers);
      }
    });

    renderExcelPreview();
    renderVariablesEditor();
    renderFilenameQuickChips();
    updateSelectionUI();
    showToast(`Berhasil membaca ${rows.length} penerima dari "${file.name}".`, 'success');
  } catch (err) {
    console.error(err);
    showToast('Gagal membaca file Excel/CSV. Pastikan format file valid.', 'error');
  }
}

function syncVisibleCheckboxes() {
  document.querySelectorAll('#excelPreviewBody tr[data-orig-idx]').forEach((tr) => {
    const idx = Number(tr.dataset.origIdx);
    const checked = state.selectedRowIndices.has(idx);
    tr.classList.toggle('row-unselected', !checked);
    const cb = tr.querySelector('.row-select-cb');
    if (cb) cb.checked = checked;
  });
}

function updateSelectionUI() {
  const totalRows = state.excelRows.length;
  const selectedCount = state.selectedRowIndices.size;

  const badge = document.getElementById('excelRowCount');
  if (badge) {
    badge.textContent =
      totalRows === 0
        ? '0 penerima'
        : `${selectedCount} / ${totalRows} dipilih`;
    badge.className =
      totalRows > 0 && selectedCount === 0
        ? 'text-xs font-semibold px-2.5 py-0.5 rounded-full bg-amber-100 text-amber-800'
        : 'text-xs font-semibold px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-700';
  }

  const masterCb = document.getElementById('excelSelectAll');
  if (masterCb) {
    masterCb.disabled = totalRows === 0;
    masterCb.checked = totalRows > 0 && selectedCount === totalRows;
    masterCb.indeterminate = selectedCount > 0 && selectedCount < totalRows;
  }

  const btnAll = document.getElementById('btnSelectAllRows');
  const btnNone = document.getElementById('btnDeselectAllRows');
  if (btnAll) btnAll.disabled = totalRows === 0 || selectedCount === totalRows;
  if (btnNone) btnNone.disabled = totalRows === 0 || selectedCount === 0;

  // Update label tombol aksi Langkah 4
  const previewLabel = document.getElementById('btnPreviewLabel');
  const zipLabel = document.getElementById('btnZipLabel');
  const indLabel = document.getElementById('btnIndividualLabel');

  const firstSelected = getSelectedEntries()[0];
  if (previewLabel) {
    previewLabel.textContent = firstSelected ? `Pratinjau #${firstSelected.origIndex + 1}` : 'Pratinjau #1';
  }
  if (zipLabel) {
    if (totalRows === 0) {
      zipLabel.textContent = 'Generate & Download Semua';
    } else if (selectedCount === 0) {
      zipLabel.textContent = 'Pilih Min. 1 Penerima';
    } else if (selectedCount < totalRows) {
      zipLabel.textContent = `Generate & Download (${selectedCount} Dipilih)`;
    } else {
      zipLabel.textContent = `Generate & Download Semua (${totalRows})`;
    }
  }
  if (indLabel) {
    if (totalRows === 0 || selectedCount === 0) {
      indLabel.textContent = 'Satu per Satu';
    } else {
      indLabel.textContent = `Satu per Satu (${selectedCount})`;
    }
  }

  // Nonaktifkan tombol generate bila file sudah diunggah tapi belum ada baris yang dicentang
  const disableAction = totalRows > 0 && selectedCount === 0;
  ['btnPreviewFirst', 'btnGenerateZip', 'btnGenerateIndividual'].forEach((id) => {
    const el = document.getElementById(id);
    if (el) el.disabled = disableAction;
  });

  updateFilenamePreview();
  updateStepIndicators();
}

function renderExcelPreview() {
  const box = document.getElementById('excelPreviewBox');
  box.classList.remove('hidden');

  const totalRows = state.excelRows.length;
  document.getElementById('excelFileName').textContent = state.excelFileName;

  const limitSelect = document.getElementById('excelPreviewLimit');
  const limitVal = limitSelect ? limitSelect.value : 'all';
  const allEntries = state.excelRows.map((row, origIndex) => ({ row, origIndex }));

  let previewEntries;
  let statusText;
  if (limitVal === 'selected') {
    previewEntries = allEntries.filter(({ origIndex }) => state.selectedRowIndices.has(origIndex));
    statusText = `Menampilkan ${previewEntries.length} baris yang dicentang`;
  } else if (limitVal === 'all') {
    previewEntries = allEntries;
    statusText = `Menampilkan semua ${totalRows} baris`;
  } else {
    const cap = Number(limitVal) || totalRows;
    previewEntries = allEntries.slice(0, cap);
    statusText =
      previewEntries.length >= totalRows
        ? `Menampilkan semua ${totalRows} baris`
        : `Menampilkan ${previewEntries.length} dari ${totalRows} baris`;
  }

  const statusEl = document.getElementById('excelPreviewStatus');
  if (statusEl) statusEl.textContent = statusText;

  const thead = document.getElementById('excelPreviewHead');
  thead.innerHTML = `<tr>
    <th class="col-check px-3 py-2 bg-slate-50 border-b border-slate-200 sticky left-0 w-10 text-center">
      <input id="excelSelectAll" type="checkbox" aria-label="Pilih atau batalkan semua penerima" title="Pilih / batalkan semua penerima" class="w-4 h-4 accent-indigo-600 rounded cursor-pointer align-middle" />
    </th>
    <th class="px-3 py-2 whitespace-nowrap bg-slate-50 border-b border-slate-200 text-slate-400 w-10">#</th>${state.excelHeaders
      .map((h) => `<th class="px-3 py-2 whitespace-nowrap bg-slate-50 border-b border-slate-200">${escapeHtml(h)}</th>`)
      .join('')}</tr>`;

  const tbody = document.getElementById('excelPreviewBody');
  const colSpan = state.excelHeaders.length + 2;
  if (previewEntries.length === 0) {
    tbody.innerHTML = `<tr><td colspan="${colSpan}" class="px-4 py-6 text-center text-slate-400 italic">Belum ada penerima yang dicentang.</td></tr>`;
  } else {
    tbody.innerHTML = previewEntries
      .map(({ row, origIndex }) => {
        const checked = state.selectedRowIndices.has(origIndex);
        return `<tr data-orig-idx="${origIndex}" class="cursor-pointer hover:bg-indigo-50/40 transition-colors ${checked ? '' : 'row-unselected'}">
          <td class="col-check px-3 py-2 sticky left-0 bg-white text-center">
            <input type="checkbox" data-orig-idx="${origIndex}" ${checked ? 'checked' : ''} aria-label="Pilih baris ${origIndex + 1}" class="row-select-cb w-4 h-4 accent-indigo-600 rounded cursor-pointer align-middle" />
          </td>
          <td class="px-3 py-2 whitespace-nowrap text-slate-400 font-mono">${origIndex + 1}</td>${state.excelHeaders
            .map((h) => `<td class="px-3 py-2 whitespace-nowrap text-slate-700">${escapeHtml(row[h])}</td>`)
            .join('')}</tr>`;
      })
      .join('');
  }

  updateSelectionUI();
}

function downloadSampleExcel() {
  const sampleData = [
    { nama: 'Budi Santoso', jabatan: 'Ketua Umum', instansi: 'BEM Universitas' },
    { nama: 'Siti Aminah', jabatan: 'Sekretaris', instansi: 'HIMA Informatika' },
    { nama: 'Ahmad Fauzi', jabatan: 'Koordinator Acara', instansi: 'UKM Kesenian' },
  ];
  const ws = XLSX.utils.json_to_sheet(sampleData);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Penerima');
  XLSX.writeFile(wb, 'Contoh_Daftar_Penerima_Undangan.xlsx');
  showToast('File contoh Excel berhasil diunduh.', 'success');
}

// =========================================================================
// STEP 4: FILENAME BUILDER & DOCUMENT GENERATION
// =========================================================================
function renderFilenameQuickChips() {
  const container = document.getElementById('filenameQuickChips');
  const chips = ['index', ...state.excelHeaders];
  container.innerHTML = chips
    .map(
      (c) =>
        `<button type="button" data-col="${escapeHtml(c)}" class="quick-chip px-2 py-1 text-[11px] font-mono rounded-md bg-white border border-slate-200 text-slate-700 hover:border-indigo-400 hover:text-indigo-700 transition">+ {{${escapeHtml(c)}}}</button>`
    )
    .join('');

  container.querySelectorAll('.quick-chip').forEach((btn) => {
    btn.addEventListener('click', () => {
      const inp = document.getElementById('filenamePattern');
      inp.value = `${inp.value}_${`{{${btn.dataset.col}}}`}`.replace(/^_/, '');
      updateFilenamePreview();
    });
  });
}

function buildFilenameForRow(pattern, row, rowIndex, ext = 'docx') {
  const result = pattern.replace(/\{\{\s*([^{}\s]+)\s*\}\}/g, (_, key) => {
    if (key === 'index') return String(rowIndex + 1).padStart(3, '0');
    return row[key] !== undefined ? String(row[key]) : '';
  });
  return `${sanitizeFilename(result)}.${ext}`;
}

function getOutputFormat() {
  return document.querySelector('input[name="outputFormat"]:checked').value;
}

function shouldStripHighlights() {
  const el = document.getElementById('stripHighlights');
  return el ? el.checked : true;
}

function updateFilenamePreview() {
  const pattern = document.getElementById('filenamePattern').value || 'Undangan_{{index}}';
  const firstSelected = getSelectedEntries()[0];
  const sampleRow = firstSelected ? firstSelected.row : state.excelRows[0] || { nama: 'Budi_Santoso' };
  const sampleIndex = firstSelected ? firstSelected.origIndex : 0;
  const format = getOutputFormat();
  document.getElementById('filenamePreview').textContent = buildFilenameForRow(pattern, sampleRow, sampleIndex, format);
  document.getElementById('btnZipFormat').textContent = '(.zip)';
  document.getElementById('btnIndividualFormat').textContent = `(.${format})`;
}

function buildContextForRow(row, rowIndex) {
  const ctx = {};
  state.variables.forEach((v) => {
    if (v.mode === 'static') {
      ctx[v.name] = v.staticValue ?? '';
    } else if (v.mode === 'auto') {
      const start = Number(v.autoStart) || 1;
      const pad = Number(v.autoPadding) || 3;
      ctx[v.name] = `${v.autoPrefix}${String(start + rowIndex).padStart(pad, '0')}${v.autoSuffix}`;
    } else {
      ctx[v.name] = v.excelColumn && row[v.excelColumn] !== undefined ? String(row[v.excelColumn]) : '';
    }
  });
  return ctx;
}

function renderSingleDocxBlob(row, rowIndex) {
  const zip = new PizZip(state.docxArrayBuffer);
  const doc = new window.docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    delimiters: { start: '{{', end: '}}' },
    nullGetter: () => '',
  });

  const context = buildContextForRow(row, rowIndex);
  try {
    doc.render(context);
  } catch (err) {
    if (err.properties && Array.isArray(err.properties.errors)) {
      const detail = err.properties.errors.map((e) => e.properties?.explanation || e.message).join('; ');
      throw new Error(`Kesalahan tag template: ${detail}`);
    }
    throw err;
  }

  return doc.getZip().generate({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

// =========================================================================
// PDF EXPORT (FIXED: border-box A4, respect Word page breaks, auto-paginate overflow)
// =========================================================================
async function stripHighlightsFromDocxBlob(docxBlob) {
  const buf = await docxBlob.arrayBuffer();
  const zip = new PizZip(buf);
  const xmlPaths = Object.keys(zip.files).filter((path) => /^word\/(document|header\d+|footer\d+)\.xml$/.test(path));

  xmlPaths.forEach((path) => {
    let xml = zip.file(path).asText();
    // Hapus semua tag stabilo/highlight Word dan shading kuning
    xml = xml.replace(/<w:highlight\b[^>]*\/>/gi, '');
    xml = xml.replace(/<w:shd\b[^>]*\bw:fill=["'](?:fff176|ffff00|ffeb3b|fff59d|ffee58)["'][^>]*\/>/gi, '');
    zip.file(path, xml);
  });

  return zip.generate({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

function getSectionPageSizePt(section) {
  const widthPt = cssLengthToPt(section.style.width, 0, A4_PT.width);
  const heightPt = cssLengthToPt(section.style.minHeight || section.style.height, 0, A4_PT.height);
  return { widthPt, heightPt };
}

function fixDataUrlMimeFromMagicBytes(dataUrl) {
  const match = dataUrl.match(/^data:application\/octet-stream;base64,([A-Za-z0-9+/=]+)/i);
  if (!match) return dataUrl;
  const b64 = match[1];
  let mime = '';
  if (b64.startsWith('/9j/')) mime = 'image/jpeg';
  else if (b64.startsWith('iVBOR')) mime = 'image/png';
  else if (b64.startsWith('R0lGOD')) mime = 'image/gif';
  else if (b64.startsWith('UklGR')) mime = 'image/webp';
  return mime ? `data:${mime};base64,${b64}` : dataUrl;
}

async function waitAndNormalizeImages(container) {
  const imgs = [...container.querySelectorAll('img')];
  imgs.forEach((img) => {
    if (img.src && img.src.startsWith('data:application/octet-stream')) {
      img.src = fixDataUrlMimeFromMagicBytes(img.src);
    }
  });
  await Promise.all(
    imgs.map((img) =>
      img.decode().catch(() => {
        if (img.complete) return;
        return new Promise((resolve) => {
          img.addEventListener('load', resolve, { once: true });
          img.addEventListener('error', resolve, { once: true });
        });
      })
    )
  );
}

function fixFloatingLetterhead(pages) {
  pages.forEach((page) => {
    const { widthPt, heightPt } = getSectionPageSizePt(page);
    const pageRect = page.getBoundingClientRect();
    const pxPerPt = pageRect.width > 0 ? pageRect.width / widthPt : 96 / 72;

    page.querySelectorAll('header img').forEach((img) => {
      const box = img.parentElement;
      const boxRect = box ? box.getBoundingClientRect() : { width: 0, height: 0 };
      const collapsed = boxRect.width === 0 || boxRect.height === 0;
      const imgWpt = cssLengthToPt(img.style.width, img.getBoundingClientRect().width, 0);
      const imgHpt = cssLengthToPt(img.style.height, img.getBoundingClientRect().height, 0);
      const fullPage = imgHpt >= heightPt * 0.7 || imgWpt >= widthPt * 0.7;

      // Juga dukung gambar full-page yang terdeteksi via rasio dimensi natural jika CSS width/height kosong
      const isNaturalFullBg =
        !fullPage &&
        collapsed &&
        img.naturalHeight > 0 &&
        img.naturalWidth > 0 &&
        pxPerPt > 0 &&
        Math.abs(img.naturalWidth / img.naturalHeight - widthPt / heightPt) < 0.08;

      if (!collapsed || (!fullPage && !isNaturalFullBg)) return;

      const layer = document.createElement('div');
      layer.dataset.letterheadLayer = '1';
      Object.assign(layer.style, {
        position: 'absolute',
        inset: '0',
        width: '100%',
        height: '100%',
        zIndex: '0',
        overflow: 'hidden',
        pointerEvents: 'none',
      });

      Object.assign(img.style, {
        position: 'relative',
        left: '0px',
        top: '0px',
        width: '100%',
        height: '100%',
        objectFit: 'fill', // Presisi penuh sesuai proporsi halaman A4 tanpa terpotong
        display: 'block',
      });

      layer.appendChild(img);
      page.insertBefore(layer, page.firstChild);
    });

    // Pastikan isi surat berada di atas layer background kop surat
    page.querySelectorAll(':scope > article, :scope > header, :scope > footer').forEach((el) => {
      if (getComputedStyle(el).position === 'static') {
        el.style.position = 'relative';
      }
      el.style.zIndex = '1';
    });
  });
}

function isElementEffectivelyEmpty(el) {
  if (!el) return true;
  if (el.nodeType === Node.TEXT_NODE) return !el.textContent.replace(/[\s\u00a0\u200b]/g, '').length;
  if (el.nodeType !== Node.ELEMENT_NODE) return true;
  if (['IMG', 'SVG', 'CANVAS', 'VIDEO', 'TABLE', 'HR', 'OBJECT', 'EMBED'].includes(el.tagName)) return false;
  if (el.querySelector('img, svg, canvas, video, table, hr, object, embed')) return false;
  const txt = (el.textContent || '').replace(/[\s\u00a0\u200b]/g, '');
  return txt.length === 0;
}

function areAllRemainingEmpty(blocks, startIdx) {
  for (let i = startIdx; i < blocks.length; i++) {
    if (!isElementEffectivelyEmpty(blocks[i])) return false;
  }
  return true;
}

function getSafeArticleBottomY(section, targetHeightPx) {
  const secRect = section.getBoundingClientRect();
  const cs = getComputedStyle(section);
  const padBottom = parseFloat(cs.paddingBottom) || 0;
  const footer = section.querySelector(':scope > footer');
  let footerReserve = 0;

  if (footer) {
    const fRect = footer.getBoundingClientRect();
    const fcs = getComputedStyle(footer);
    const fmt = parseFloat(fcs.marginTop) || 0;
    const fmb = parseFloat(fcs.marginBottom) || 0;
    if (fmb < 0) {
      // Footer ditarik masuk ke area padding bawah lewat margin negatif: jangan double-count
      footerReserve = Math.max(0, fRect.height + Math.max(fmt, 0) + fmb);
    } else {
      // Footer berada di atas padding bawah: sisakan ruang padBottom + tinggi footer
      footerReserve = padBottom + fRect.height + Math.max(fmt, 0) + fmb;
    }
  }

  // Toleransi 3px agar descender baris terbawah tidak pernah terpotong
  return secRect.top + targetHeightPx - Math.max(padBottom, footerReserve) - 3;
}

function getArticleContentBottomY(article) {
  const children = Array.from(article.children);
  let maxBottom = -Infinity;
  for (let i = children.length - 1; i >= 0; i--) {
    const el = children[i];
    if (isElementEffectivelyEmpty(el)) continue;
    const bottom = el.getBoundingClientRect().bottom;
    if (bottom > maxBottom) maxBottom = bottom;
    break;
  }
  if (maxBottom === -Infinity && children.length > 0) {
    return children[children.length - 1].getBoundingClientRect().bottom;
  }
  return maxBottom;
}

function createContinuationSection(templateShell, widthPt, heightPt) {
  const clone = templateShell.cloneNode(true);
  clone.style.width = `${widthPt}pt`;
  clone.style.height = 'auto';
  clone.style.minHeight = `${heightPt}pt`;
  clone.style.maxHeight = 'none';
  clone.style.overflow = 'visible';

  const article = clone.querySelector(':scope > article');
  if (article) article.innerHTML = '';
  return { section: clone, article };
}

function buildSectionTemplateShell(origSection) {
  const shell = origSection.cloneNode(false);
  Array.from(origSection.children).forEach((child) => {
    if (child.tagName === 'ARTICLE') {
      shell.appendChild(child.cloneNode(false));
    } else {
      shell.appendChild(child.cloneNode(true));
    }
  });
  return shell;
}

function splitParagraphByBr(pEl) {
  if (!pEl || pEl.tagName !== 'P' || !pEl.querySelector('br')) return null;

  const chunks = [];
  let currentNodes = [];

  function flushChunk() {
    const p = pEl.cloneNode(false);
    currentNodes.forEach((n) => p.appendChild(n));
    if (p.childNodes.length === 0) p.innerHTML = '&nbsp;';
    chunks.push(p);
    currentNodes = [];
  }

  function walkNode(node, wrapperChain) {
    if (node.nodeType === Node.ELEMENT_NODE && node.tagName === 'BR') {
      flushChunk();
      return;
    }
    if (node.nodeType === Node.ELEMENT_NODE && node.querySelector && node.querySelector('br')) {
      const nextChain = [...wrapperChain, node];
      Array.from(node.childNodes).forEach((child) => walkNode(child, nextChain));
      return;
    }
    let wrapped = node.cloneNode(true);
    for (let i = wrapperChain.length - 1; i >= 0; i--) {
      const w = wrapperChain[i].cloneNode(false);
      w.appendChild(wrapped);
      wrapped = w;
    }
    currentNodes.push(wrapped);
  }

  Array.from(pEl.childNodes).forEach((child) => walkNode(child, []));
  if (currentNodes.length > 0) flushChunk();

  return chunks.length > 1 ? chunks : null;
}

function createTableShell(tableEl) {
  const shell = tableEl.cloneNode(false);
  const colgroup = tableEl.querySelector(':scope > colgroup');
  if (colgroup) shell.appendChild(colgroup.cloneNode(true));
  const thead = tableEl.querySelector(':scope > thead');
  if (thead) shell.appendChild(thead.cloneNode(true));
  const tbody = document.createElement('tbody');
  const origTbody = tableEl.querySelector(':scope > tbody');
  if (origTbody) {
    tbody.className = origTbody.className;
    tbody.style.cssText = origTbody.style.cssText;
  }
  shell.appendChild(tbody);
  return { shell, tbody };
}

function paginateOverflowingSections(container) {
  const origSections = [...container.querySelectorAll('section.docx')];
  let autoSplitCount = 0;

  origSections.forEach((origSection) => {
    const article = origSection.querySelector(':scope > article');
    if (!article) return;

    const { widthPt, heightPt } = getSectionPageSizePt(origSection);

    // Pastikan section bisa diukur penuh (tidak terpotong height/overflow)
    origSection.style.width = `${widthPt}pt`;
    origSection.style.height = 'auto';
    origSection.style.minHeight = `${heightPt}pt`;
    origSection.style.maxHeight = 'none';
    origSection.style.overflow = 'visible';

    const secWidthPx = origSection.getBoundingClientRect().width;
    const pxPerPt = secWidthPx > 0 ? secWidthPx / widthPt : 96 / 72;
    const targetHeightPx = heightPt * pxPerPt;
    const initialSafeBottom = getSafeArticleBottomY(origSection, targetHeightPx);
    const initialContentBottom = getArticleContentBottomY(article);

    // Jika sudah muat 1 halaman, jangan disentuh sama sekali
    if (initialContentBottom === -Infinity || initialContentBottom <= initialSafeBottom + 1) {
      return;
    }

    // Jika seluruh isi hanya meluap 0..4px (pembulatan font browser), biarkan tetap 1 halaman
    const rawBlocks = Array.from(article.childNodes).filter((node) => {
      if (node.nodeType === Node.TEXT_NODE) return node.textContent.trim().length > 0;
      return node.nodeType === Node.ELEMENT_NODE;
    });
    if (rawBlocks.length === 0) return;

    const templateShell = buildSectionTemplateShell(origSection);
    const parentWrapper = origSection.parentNode;
    const nextSibling = origSection.nextSibling;

    const queue = rawBlocks.map((node) => {
      if (node.nodeType === Node.TEXT_NODE) {
        const div = document.createElement('div');
        div.textContent = node.textContent;
        return div;
      }
      return node;
    });

    // Kosongkan halaman pertama dan isi ulang blok demi blok berdasarkan batas tinggi A4
    article.innerHTML = '';

    let currentSection = origSection;
    let currentArticle = article;
    let currentSafeBottom = getSafeArticleBottomY(currentSection, targetHeightPx);
    let currentHasVisible = false;
    let pageHasAnyBlock = false;
    let spawnedForThisSection = 0;

    function startNextPage() {
      const next = createContinuationSection(templateShell, widthPt, heightPt);
      parentWrapper.insertBefore(next.section, nextSibling);
      currentSection = next.section;
      currentArticle = next.article;
      currentSafeBottom = getSafeArticleBottomY(currentSection, targetHeightPx);
      currentHasVisible = false;
      pageHasAnyBlock = false;
      spawnedForThisSection++;
      autoSplitCount++;
    }

    function placeBlock(block, remainingAfterBlock) {
      // Coba taruh langsung
      currentArticle.appendChild(block);
      const blockBottom = block.getBoundingClientRect().bottom;
      const fits = blockBottom <= currentSafeBottom;

      if (fits) {
        pageHasAnyBlock = true;
        if (!isElementEffectivelyEmpty(block)) currentHasVisible = true;
        return;
      }

      // Blok tidak muat di halaman aktif
      if (isElementEffectivelyEmpty(block) && !remainingAfterBlock) {
        // Jangan buat halaman baru hanya untuk baris kosong di akhir dokumen
        currentArticle.removeChild(block);
        return;
      }

      // Kasus khusus: TABLE multi-baris dipecah per baris (<tr>) sambil mengulang <thead>
      if (block.tagName === 'TABLE') {
        const tbody = block.querySelector(':scope > tbody');
        const rows = tbody ? Array.from(tbody.querySelectorAll(':scope > tr')) : Array.from(block.querySelectorAll(':scope > tr'));
        if (rows.length > 1) {
          currentArticle.removeChild(block);
          let { shell, tbody: curTbody } = createTableShell(block);
          currentArticle.appendChild(shell);

          let rowPlacedOnCurrent = 0;
          for (let r = 0; r < rows.length; r++) {
            const row = rows[r];
            curTbody.appendChild(row);
            const rowFits = shell.getBoundingClientRect().bottom <= currentSafeBottom;

            if (!rowFits) {
              if (rowPlacedOnCurrent === 0 && currentHasVisible) {
                // Header tabel + baris pertama pun tidak muat di sisa halaman -> pindah seluruh sisa ke halaman baru
                curTbody.removeChild(row);
                currentArticle.removeChild(shell);
                startNextPage();
                ({ shell, tbody: curTbody } = createTableShell(block));
                currentArticle.appendChild(shell);
                curTbody.appendChild(row);
                rowPlacedOnCurrent = 1;
                pageHasAnyBlock = true;
                currentHasVisible = true;
              } else if (rowPlacedOnCurrent > 0) {
                curTbody.removeChild(row);
                startNextPage();
                ({ shell, tbody: curTbody } = createTableShell(block));
                currentArticle.appendChild(shell);
                curTbody.appendChild(row);
                rowPlacedOnCurrent = 1;
                pageHasAnyBlock = true;
                currentHasVisible = true;
              } else {
                // Halaman benar-benar kosong tapi 1 baris raksasa tetap melebihi tinggi -> paksa taruh (hindari loop tak terbatas)
                rowPlacedOnCurrent++;
                pageHasAnyBlock = true;
                currentHasVisible = true;
              }
            } else {
              rowPlacedOnCurrent++;
              pageHasAnyBlock = true;
              currentHasVisible = true;
            }
          }
          return;
        }
      }

      // Kasus khusus: List <ul>/<ol> multi-item dipecah per <li>
      if (block.tagName === 'UL' || block.tagName === 'OL') {
        const items = Array.from(block.querySelectorAll(':scope > li'));
        if (items.length > 1) {
          currentArticle.removeChild(block);
          let listShell = block.cloneNode(false);
          let placedCount = 0;
          const startNum = block.tagName === 'OL' ? parseInt(block.getAttribute('start') || '1', 10) : 1;
          currentArticle.appendChild(listShell);

          for (let k = 0; k < items.length; k++) {
            const li = items[k];
            listShell.appendChild(li);
            const liFits = listShell.getBoundingClientRect().bottom <= currentSafeBottom;
            if (!liFits) {
              if (placedCount === 0 && currentHasVisible) {
                listShell.removeChild(li);
                currentArticle.removeChild(listShell);
                startNextPage();
                listShell = block.cloneNode(false);
                if (block.tagName === 'OL') listShell.setAttribute('start', String(startNum + k));
                currentArticle.appendChild(listShell);
                listShell.appendChild(li);
                placedCount = 1;
                pageHasAnyBlock = true;
                currentHasVisible = true;
              } else if (placedCount > 0) {
                listShell.removeChild(li);
                startNextPage();
                listShell = block.cloneNode(false);
                if (block.tagName === 'OL') listShell.setAttribute('start', String(startNum + k));
                currentArticle.appendChild(listShell);
                listShell.appendChild(li);
                placedCount = 1;
                pageHasAnyBlock = true;
                currentHasVisible = true;
              } else {
                placedCount++;
                pageHasAnyBlock = true;
                currentHasVisible = true;
              }
            } else {
              placedCount++;
              pageHasAnyBlock = true;
              currentHasVisible = true;
            }
          }
          return;
        }
      }

      // Jika halaman sekarang sudah berisi teks nyata -> pindah blok utuh ke halaman baru
      if (currentHasVisible) {
        currentArticle.removeChild(block);
        // Jangan buat halaman kosong jika sisa elemen kosong semua
        if (isElementEffectivelyEmpty(block) && !remainingAfterBlock) {
          return;
        }
        startNextPage();
        // Coba pecah paragraf raksasa berisi <br> jika nanti tetap meluap di halaman kosong
        currentArticle.appendChild(block);
        if (block.getBoundingClientRect().bottom > currentSafeBottom) {
          const brParts = splitParagraphByBr(block);
          if (brParts) {
            currentArticle.removeChild(block);
            brParts.forEach((part, idx) => {
              const hasMore = idx < brParts.length - 1 || remainingAfterBlock;
              placeBlock(part, hasMore);
            });
            return;
          }
        }
        pageHasAnyBlock = true;
        if (!isElementEffectivelyEmpty(block)) currentHasVisible = true;
        return;
      }

      // Halaman sekarang belum berisi teks nyata (misal paragraf kosong di atas atau 1 paragraf raksasa berisi <br>)
      const brParts = splitParagraphByBr(block);
      if (brParts) {
        currentArticle.removeChild(block);
        brParts.forEach((part, idx) => {
          const hasMore = idx < brParts.length - 1 || remainingAfterBlock;
          placeBlock(part, hasMore);
        });
        return;
      }

      // Pengaman anti infinite-loop: tetap letakkan blok tunggal di halaman kosong
      pageHasAnyBlock = true;
      if (!isElementEffectivelyEmpty(block)) currentHasVisible = true;
    }

    for (let i = 0; i < queue.length; i++) {
      const hasVisibleAfter = !areAllRemainingEmpty(queue, i + 1);
      // Skip baris kosong yang menggantung di paling akhir jika sudah melampaui halaman pertama
      if (spawnedForThisSection > 0 && !currentHasVisible && isElementEffectivelyEmpty(queue[i]) && !hasVisibleAfter) {
        continue;
      }
      placeBlock(queue[i], hasVisibleAfter);
    }

    // Jika kebetulan halaman terakhir hasil split kosong melompong (tidak ada konten terlihat), buang
    if (spawnedForThisSection > 0 && !currentHasVisible && currentSection !== origSection) {
      currentSection.remove();
      autoSplitCount--;
    }
  });

  return autoSplitCount;
}

async function renderDocxToPdfResult(docxBlob, { includeDataUrls = false } = {}) {
  const container = document.createElement('div');
  container.className = 'pdf-stage';
  document.body.appendChild(container);

  try {
    const sourceBlob = shouldStripHighlights() ? await stripHighlightsFromDocxBlob(docxBlob) : docxBlob;

    await window.docx.renderAsync(sourceBlob, container, null, {
      className: 'docx',
      inWrapper: true,
      breakPages: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreLastRenderedPageBreak: false, // Hormati pemisah halaman otomatis dari Word!
      renderHeaders: true,
      renderFooters: true,
      experimental: true,
      // Pakai false agar logo kop surat tidak berubah jadi data:application/octet-stream
      useBase64URL: false,
    });

    if (document.fonts && document.fonts.ready) {
      await document.fonts.ready;
    }
    await waitAndNormalizeImages(container);

    const initialPages = [...container.querySelectorAll('section.docx')];
    if (initialPages.length === 0) throw new Error('Halaman dokumen tidak terbentuk.');

    // Ekstrak background kop surat full-page sebelum paginasi agar ikut terkloning ke halaman 2+
    fixFloatingLetterhead(initialPages);

    // Pecah halaman yang isinya melampaui tinggi A4 (misal export Google Docs / teks merge panjang)
    const autoSplitCount = paginateOverflowingSections(container);

    const pages = [...container.querySelectorAll('section.docx')];
    if (pages.length === 0) throw new Error('Halaman dokumen tidak terbentuk.');

    // Pastikan setiap gambar hasil kloning di halaman lanjutan sudah ter-decode
    await waitAndNormalizeImages(container);

    // Kunci setiap halaman ke ukuran kertas asli (presisi 1:1 tanpa ditarik/gepeng)
    pages.forEach((page) => {
      const { widthPt, heightPt } = getSectionPageSizePt(page);
      page.style.width = `${widthPt}pt`;
      page.style.height = `${heightPt}pt`;
      page.style.minHeight = `${heightPt}pt`;
      page.style.maxHeight = `${heightPt}pt`;
      page.style.overflow = 'hidden';
    });

    const firstSize = getSectionPageSizePt(pages[0]);
    const firstOrient = firstSize.widthPt > firstSize.heightPt ? 'landscape' : 'portrait';

    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({
      unit: 'pt',
      format: [firstSize.widthPt, firstSize.heightPt],
      orientation: firstOrient,
      compress: true,
    });
    const pageDataUrls = [];

    for (let i = 0; i < pages.length; i++) {
      const { widthPt, heightPt } = getSectionPageSizePt(pages[i]);
      const orientation = widthPt > heightPt ? 'landscape' : 'portrait';
      const rect = pages[i].getBoundingClientRect();
      const targetW = Math.round(rect.width) || Math.round((widthPt * 96) / 72);
      const targetH = Math.round(rect.height) || Math.round((heightPt * 96) / 72);

      const canvas = await html2canvas(pages[i], {
        backgroundColor: '#ffffff',
        scale: 2,
        width: targetW,
        height: targetH,
        windowWidth: Math.max(document.documentElement.clientWidth, targetW + 100),
        windowHeight: Math.max(document.documentElement.clientHeight, targetH + 100),
        scrollX: 0,
        scrollY: 0,
        logging: false,
        useCORS: true,
      });

      const dataUrl = canvas.toDataURL('image/png');
      if (includeDataUrls) pageDataUrls.push(dataUrl);

      if (i > 0) pdf.addPage([widthPt, heightPt], orientation);
      pdf.addImage(dataUrl, 'PNG', 0, 0, widthPt, heightPt, undefined, 'FAST');
    }

    return {
      pdfBlob: pdf.output('blob'),
      pageDataUrls,
      widthPt: firstSize.widthPt,
      heightPt: firstSize.heightPt,
      autoSplitCount,
    };
  } finally {
    container.remove();
  }
}

async function buildOutputBlob(row, rowIndex, format) {
  const docxBlob = await renderSingleDocxBlob(row, rowIndex);
  if (format !== 'pdf') return docxBlob;
  const { pdfBlob } = await renderDocxToPdfResult(docxBlob);
  return pdfBlob;
}

function validateBeforeGenerate() {
  if (!state.docxArrayBuffer) {
    showToast('Silakan upload template surat (.docx) pada Langkah 1 terlebih dahulu.', 'error');
    return false;
  }
  if (state.excelRows.length === 0) {
    showToast('Silakan upload daftar penerima (.xlsx / .csv) pada Langkah 3 terlebih dahulu.', 'error');
    return false;
  }
  if (state.selectedRowIndices.size === 0) {
    showToast('Centang minimal 1 penerima pada Langkah 3 terlebih dahulu.', 'warning');
    return false;
  }
  return true;
}

function makeUniqueFilename(pattern, row, rowIndex, ext, usedNames) {
  let fname = buildFilenameForRow(pattern, row, rowIndex, ext);
  if (usedNames.has(fname)) {
    fname = fname.replace(new RegExp(`\\.${ext}$`), `_${rowIndex + 1}.${ext}`);
  }
  usedNames.add(fname);
  return fname;
}

async function previewFirstLetter() {
  if (!validateBeforeGenerate()) return;

  const btn = document.getElementById('btnPreviewFirst');
  const origHtml = btn.innerHTML;
  btn.disabled = true;
  btn.textContent = 'Merender...';

  try {
    const pattern = document.getElementById('filenamePattern').value || 'Undangan_{{index}}';
    const first = getSelectedEntries()[0];
    const fname = buildFilenameForRow(pattern, first.row, first.origIndex, 'pdf');
    const docxBlob = await renderSingleDocxBlob(first.row, first.origIndex);
    const { pdfBlob, pageDataUrls, widthPt, heightPt, autoSplitCount } = await renderDocxToPdfResult(docxBlob, { includeDataUrls: true });

    state.lastPreviewPdf = { blob: pdfBlob, fname };

    const splitNote = autoSplitCount > 0 ? ` • ${autoSplitCount} pemisahan halaman otomatis` : '';
    document.getElementById('previewSubtitle').textContent = `${fname} • ${Math.round(widthPt)} × ${Math.round(heightPt)} pt • ${pageDataUrls.length} halaman${splitNote}`;
    const container = document.getElementById('previewPagesContainer');
    container.innerHTML = pageDataUrls
      .map(
        (url, idx) => `
        <div class="preview-page-card">
          <span class="preview-page-label">Halaman ${idx + 1} dari ${pageDataUrls.length}</span>
          <img src="${url}" alt="Pratinjau halaman ${idx + 1}" />
        </div>`
      )
      .join('');

    document.getElementById('previewModal').classList.remove('hidden');
  } catch (err) {
    console.error(err);
    showToast(err.message || 'Gagal merender pratinjau surat pertama.', 'error');
  } finally {
    btn.disabled = false;
    btn.innerHTML = origHtml;
  }
}

async function generateAllAsZip() {
  if (!validateBeforeGenerate()) return;

  const pattern = document.getElementById('filenamePattern').value || 'Undangan_{{index}}';
  const progressBox = document.getElementById('progressContainer');
  const progressBar = document.getElementById('progressBar');
  const progressLabel = document.getElementById('progressLabel');
  const progressPercent = document.getElementById('progressPercent');

  progressBox.classList.remove('hidden');
  const zipOut = new JSZip();
  const usedNames = new Set();
  const format = getOutputFormat();

  const selected = getSelectedEntries();

  try {
    for (let i = 0; i < selected.length; i++) {
      const { row, origIndex } = selected[i];
      progressLabel.textContent = `Menyusun surat ${i + 1} dari ${selected.length} (baris #${origIndex + 1})...`;
      const blob = await buildOutputBlob(row, origIndex, format);
      const fname = makeUniqueFilename(pattern, row, origIndex, format, usedNames);
      zipOut.file(fname, blob);

      const pct = Math.round(((i + 1) / selected.length) * 100);
      progressBar.style.width = `${pct}%`;
      progressPercent.textContent = `${pct}%`;

      if (i % 3 === 0) await new Promise((r) => setTimeout(r, 0));
    }

    progressLabel.textContent = 'Mengemas file ke dalam .ZIP...';
    const zipBlob = await zipOut.generateAsync({ type: 'blob' });
    saveAs(zipBlob, `Surat_Undangan_Batch_${new Date().toISOString().slice(0, 10)}.zip`);

    progressLabel.textContent = 'Selesai! File .ZIP berhasil diunduh.';
    const suffix = selected.length < state.excelRows.length ? ' terpilih' : '';
    showToast(`Berhasil membuat ${selected.length} surat ${format.toUpperCase()}${suffix} dalam 1 file .ZIP!`, 'success');
  } catch (err) {
    console.error(err);
    showToast(
      format === 'pdf'
        ? err.message || 'Gagal membuat PDF. Coba ekspor Word (.docx), lalu simpan ke PDF dari Word.'
        : err.message || 'Terjadi kesalahan saat memproses template .docx. Periksa tag {{...}} di Word.',
      'error'
    );
    progressLabel.textContent = 'Gagal memproses surat.';
  }
}

async function generateIndividualList() {
  if (!validateBeforeGenerate()) return;

  const pattern = document.getElementById('filenamePattern').value || 'Undangan_{{index}}';
  const resultsBox = document.getElementById('individualResultsBox');
  const listEl = document.getElementById('individualList');
  const countEl = document.getElementById('individualCount');

  const format = getOutputFormat();
  const progressBox = document.getElementById('progressContainer');
  const progressBar = document.getElementById('progressBar');
  const progressLabel = document.getElementById('progressLabel');
  const progressPercent = document.getElementById('progressPercent');

  state.generatedFiles = [];
  const usedNames = new Set();
  listEl.innerHTML = '';
  progressBox.classList.remove('hidden');

  const selected = getSelectedEntries();

  try {
    for (let i = 0; i < selected.length; i++) {
      const { row, origIndex } = selected[i];
      progressLabel.textContent = `Menyusun surat ${i + 1} dari ${selected.length} (baris #${origIndex + 1})...`;
      const fname = makeUniqueFilename(pattern, row, origIndex, format, usedNames);
      const blob = await buildOutputBlob(row, origIndex, format);
      state.generatedFiles.push({ fname, blob });

      const rowEl = document.createElement('div');
      rowEl.className = 'flex items-center justify-between gap-3 px-4 py-3 hover:bg-slate-50 transition';
      rowEl.innerHTML = `
        <div class="min-w-0">
          <p class="text-xs sm:text-sm font-medium text-slate-800 truncate">${escapeHtml(fname)}</p>
          <p class="text-[11px] text-slate-500">Penerima #${origIndex + 1}</p>
        </div>
        <button type="button" data-idx="${i}" class="btn-dl-single shrink-0 inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-indigo-50 text-indigo-700 text-xs font-semibold hover:bg-indigo-100 transition">
          Download .${format}
        </button>
      `;
      listEl.appendChild(rowEl);

      const pct = Math.round(((i + 1) / selected.length) * 100);
      progressBar.style.width = `${pct}%`;
      progressPercent.textContent = `${pct}%`;

      if (i % 3 === 0) await new Promise((r) => setTimeout(r, 0));
    }

    progressLabel.textContent = 'Selesai! Daftar surat siap diunduh.';
    countEl.textContent = `${state.generatedFiles.length} file siap diunduh`;
    resultsBox.classList.remove('hidden');
    showToast(`${state.generatedFiles.length} surat ${format.toUpperCase()} berhasil disiapkan satu per satu.`, 'success');
  } catch (err) {
    console.error(err);
    showToast(
      format === 'pdf'
        ? err.message || 'Gagal membuat PDF. Coba ekspor Word (.docx), lalu simpan ke PDF dari Word.'
        : err.message || 'Terjadi kesalahan saat generate dokumen. Periksa kembali format tag {{...}} di Word.',
      'error'
    );
    progressLabel.textContent = 'Gagal memproses surat.';
  }
}

// =========================================================================
// EVENT BINDINGS & INIT
// =========================================================================
function bindDropzone(zoneId, inputId, handler) {
  const zone = document.getElementById(zoneId);
  const input = document.getElementById(inputId);

  zone.addEventListener('click', () => input.click());
  input.addEventListener('change', (e) => {
    if (e.target.files[0]) handler(e.target.files[0]);
    e.target.value = '';
  });

  ['dragenter', 'dragover'].forEach((evt) => {
    zone.addEventListener(evt, (e) => {
      e.preventDefault();
      zone.classList.add('dropzone-active');
    });
  });

  ['dragleave', 'drop'].forEach((evt) => {
    zone.addEventListener(evt, (e) => {
      e.preventDefault();
      zone.classList.remove('dropzone-active');
    });
  });

  zone.addEventListener('drop', (e) => {
    const file = e.dataTransfer.files[0];
    if (file) handler(file);
  });
}

function initApp() {
  bindDropzone('docxDropzone', 'docxInput', handleDocxFile);
  bindDropzone('excelDropzone', 'excelInput', handleExcelFile);

  document.getElementById('btnDownloadSampleExcel').addEventListener('click', downloadSampleExcel);
  document.getElementById('excelPreviewLimit').addEventListener('change', () => {
    if (state.excelRows.length > 0) renderExcelPreview();
  });

  document.getElementById('btnSelectAllRows').addEventListener('click', () => {
    state.selectedRowIndices = new Set(state.excelRows.map((_, idx) => idx));
    if (document.getElementById('excelPreviewLimit').value === 'selected') {
      renderExcelPreview();
    } else {
      syncVisibleCheckboxes();
      updateSelectionUI();
    }
  });

  document.getElementById('btnDeselectAllRows').addEventListener('click', () => {
    state.selectedRowIndices.clear();
    syncVisibleCheckboxes();
    updateSelectionUI();
  });

  document.getElementById('excelPreviewHead').addEventListener('change', (e) => {
    if (e.target.id !== 'excelSelectAll') return;
    if (e.target.checked) {
      state.selectedRowIndices = new Set(state.excelRows.map((_, idx) => idx));
    } else {
      state.selectedRowIndices.clear();
    }
    if (e.target.checked && document.getElementById('excelPreviewLimit').value === 'selected') {
      renderExcelPreview();
    } else {
      syncVisibleCheckboxes();
      updateSelectionUI();
    }
  });

  document.getElementById('excelPreviewBody').addEventListener('change', (e) => {
    if (!e.target.classList.contains('row-select-cb')) return;
    const origIdx = Number(e.target.dataset.origIdx);
    if (e.target.checked) state.selectedRowIndices.add(origIdx);
    else state.selectedRowIndices.delete(origIdx);
    const tr = e.target.closest('tr');
    if (tr) tr.classList.toggle('row-unselected', !e.target.checked);
    updateSelectionUI();
  });

  document.getElementById('excelPreviewBody').addEventListener('click', (e) => {
    if (e.target.closest('input, button, a, label')) return;
    if (window.getSelection && String(window.getSelection()).trim().length > 0) return;
    const tr = e.target.closest('tr[data-orig-idx]');
    if (!tr) return;
    const origIdx = Number(tr.dataset.origIdx);
    const willSelect = !state.selectedRowIndices.has(origIdx);
    if (willSelect) state.selectedRowIndices.add(origIdx);
    else state.selectedRowIndices.delete(origIdx);
    const cb = tr.querySelector('.row-select-cb');
    if (cb) cb.checked = willSelect;
    tr.classList.toggle('row-unselected', !willSelect);
    updateSelectionUI();
  });
  document.getElementById('filenamePattern').addEventListener('input', updateFilenamePreview);
  document.getElementById('btnPreviewFirst').addEventListener('click', previewFirstLetter);
  document.getElementById('btnGenerateZip').addEventListener('click', generateAllAsZip);
  document.getElementById('btnGenerateIndividual').addEventListener('click', generateIndividualList);

  document.querySelectorAll('input[name="outputFormat"]').forEach((radio) => {
    radio.addEventListener('change', updateFilenamePreview);
  });

  document.getElementById('individualList').addEventListener('click', (e) => {
    const btn = e.target.closest('.btn-dl-single');
    if (!btn) return;
    const item = state.generatedFiles[Number(btn.dataset.idx)];
    if (item) saveAs(item.blob, item.fname);
  });

  // Modal Pratinjau
  const previewModal = document.getElementById('previewModal');
  const closePreview = () => previewModal.classList.add('hidden');
  document.getElementById('btnClosePreview').addEventListener('click', closePreview);
  previewModal.addEventListener('click', (e) => {
    if (e.target === previewModal) closePreview();
  });
  document.getElementById('btnDownloadPreviewPdf').addEventListener('click', () => {
    if (state.lastPreviewPdf) {
      saveAs(state.lastPreviewPdf.blob, state.lastPreviewPdf.fname);
    }
  });

  // Reset
  document.getElementById('btnResetAll').addEventListener('click', () => {
    state.docxArrayBuffer = null;
    state.docxFileName = '';
    state.variables = [];
    state.excelFileName = '';
    state.excelHeaders = [];
    state.excelRows = [];
    state.selectedRowIndices = new Set();
    state.generatedFiles = [];
    state.lastPreviewPdf = null;

    document.getElementById('docxInfoBox').classList.add('hidden');
    document.getElementById('excelPreviewBox').classList.add('hidden');
    document.getElementById('excelPreviewLimit').value = 'all';
    document.getElementById('progressContainer').classList.add('hidden');
    document.getElementById('individualResultsBox').classList.add('hidden');
    document.getElementById('filenameQuickChips').innerHTML =
      '<span class="text-xs text-slate-400 italic">Upload Excel dulu untuk melihat tombol kolom.</span>';

    renderVariablesEditor();
    updateSelectionUI();
    showToast('Semua data telah direset.', 'info');
  });

  updateStepIndicators();
  updateFilenamePreview();
}

document.addEventListener('DOMContentLoaded', initApp);
