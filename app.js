/**
 * Olah Data Nilai Ijazah v2
 * Multi-Kelas — Penggabung Nilai Ujian Semester 1–6
 *
 * Fitur:
 *  - Upload mode: 1 file/semester (semua kelas) ATAU file terpisah per kelas/semester
 *  - Deteksi kolom Nama, Kelas, Mapel, Nilai
 *  - Merge by Nama + Mapel across semesters (siswa bisa pindah kelas)
 *  - Output grouped by kelas terakhir (semester terbaru)
 *  - Export per kelas atau multi-sheet semua kelas
 *  - Riwayat perpindahan kelas
 */

// ============================================
// State
// ============================================
const state = {
    uploadMode: 'single',  // 'single' | 'multi'
    classCount: 4,

    // Single mode: { semester: { data: [...], headers: [...] } }
    singleData: {},

    // Multi mode: { "sem_class": { data: [...], headers: [...], className: '' } }
    multiData: {},

    // Column config per source key
    columnConfig: {},  // { key: { nama, kelas, mapel, nilai } }

    // Merged result
    mergedData: [],       // All rows
    filteredData: [],     // After class/search/filter
    activeClass: 'all',   // Current class tab
    currentPage: 1,
    rowsPerPage: 25,
    searchQuery: '',
    filterSubject: '',

    // Class info
    allClasses: [],       // Sorted unique final classes
    studentClassHistory: {},  // { normalizedName: { sem1: 'X A', sem3: 'XI B', ... } }
};

// ============================================
// DOM
// ============================================
const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => document.querySelectorAll(sel);

const DOM = {
    modeSingle: $('#mode-single'),
    modeMulti: $('#mode-multi'),
    uploadSingle: $('#upload-single'),
    uploadMulti: $('#upload-multi'),
    classCount: $('#class-count'),
    multiGrid: $('#multi-grid'),

    configSection: $('#config-section'),
    configGrid: $('#config-grid'),
    actionBar: $('#action-bar'),
    resultSection: $('#result-section'),
    classTabs: $('#class-tabs'),
    resultThead: $('#result-thead'),
    resultTbody: $('#result-tbody'),
    searchInput: $('#search-input'),
    filterSubject: $('#filter-subject'),
    btnMerge: $('#btn-merge'),
    btnExportCurrent: $('#btn-export-current'),
    btnExportAll: $('#btn-export-all'),
    btnRename: $('#btn-rename'),
    renameModal: $('#rename-modal'),
    closeRenameModal: $('#close-rename-modal'),
    btnCancelRename: $('#btn-cancel-rename'),
    btnSaveRename: $('#btn-save-rename'),
    renameList: $('#rename-list'),
    btnReset: $('#btn-reset'),
    loadingOverlay: $('#loading-overlay'),
    loadingText: $('#loading-text'),
    toastContainer: $('#toast-container'),
    pagination: $('#pagination'),
    showingInfo: $('#showing-info'),
    statStudents: $('#stat-students'),
    statSubjects: $('#stat-subjects'),
    statClasses: $('#stat-classes'),
    statRows: $('#stat-rows'),
    classHistorySection: $('#class-history-section'),
    classHistoryList: $('#class-history-list'),
};

// ============================================
// Init
// ============================================
function init() {
    setupModeToggle();
    setupSingleDropZones();
    setupMultiGrid();
    setupEventListeners();
}

function setupModeToggle() {
    DOM.modeSingle.addEventListener('click', () => switchMode('single'));
    DOM.modeMulti.addEventListener('click', () => switchMode('multi'));
}

function switchMode(mode) {
    state.uploadMode = mode;
    DOM.modeSingle.classList.toggle('active', mode === 'single');
    DOM.modeMulti.classList.toggle('active', mode === 'multi');
    DOM.uploadSingle.classList.toggle('hidden', mode !== 'single');
    DOM.uploadMulti.classList.toggle('hidden', mode !== 'multi');

    // Hide downstream sections when mode changes
    DOM.configSection.classList.add('hidden');
    DOM.actionBar.classList.add('hidden');
    DOM.resultSection.classList.add('hidden');
}

function setupEventListeners() {
    DOM.btnMerge.addEventListener('click', mergeData);
    DOM.btnExportCurrent.addEventListener('click', () => exportToExcel('current'));
    DOM.btnExportAll.addEventListener('click', () => exportToExcel('all'));
    DOM.btnRename.addEventListener('click', openRenameModal);
    DOM.closeRenameModal.addEventListener('click', closeRenameModal);
    DOM.btnCancelRename.addEventListener('click', closeRenameModal);
    DOM.btnSaveRename.addEventListener('click', saveRename);
    DOM.btnReset.addEventListener('click', resetAll);
    DOM.searchInput.addEventListener('input', debounce(handleSearch, 300));
    DOM.filterSubject.addEventListener('change', handleFilter);
    DOM.classCount.addEventListener('change', () => {
        state.classCount = parseInt(DOM.classCount.value);
        setupMultiGrid();
    });
}

// ============================================
// Single Mode Drop Zones (1 file per semester)
// ============================================
function setupSingleDropZones() {
    for (let sem = 1; sem <= 6; sem++) {
        const dropZone = $(`#drop-zone-s-${sem}`);
        const fileInput = $(`#file-s-${sem}`);

        dropZone.addEventListener('click', () => fileInput.click());
        dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('drag-over'); });
        dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
        dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            dropZone.classList.remove('drag-over');
            if (e.dataTransfer.files[0]) handleSingleFile(sem, e.dataTransfer.files[0]);
        });
        fileInput.addEventListener('change', (e) => {
            if (e.target.files[0]) handleSingleFile(sem, e.target.files[0]);
        });
    }
}

function handleSingleFile(semester, file) {
    const ext = file.name.split('.').pop().toLowerCase();
    if (!['xlsx', 'xls', 'csv'].includes(ext)) {
        showToast('Format file tidak didukung. Gunakan .xlsx, .xls, atau .csv', 'error');
        return;
    }

    showLoading(true, `Membaca Semester ${semester}...`);
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const wb = XLSX.read(data, { type: 'array' });
            const ws = wb.Sheets[wb.SheetNames[0]];
            const parsed = parseWorksheet(ws);

            if (parsed.json.length === 0) {
                showToast(`Semester ${semester}: File kosong.`, 'error');
                showLoading(false);
                return;
            }

            const headers = parsed.headers;
            const key = `single_${semester}`;
            state.singleData[semester] = { data: parsed.json, headers, metadata: parsed.metadata };
            state.columnConfig[key] = autoDetectColumns(headers, true, parsed.metadata);

            // Update UI
            const card = $(`.upload-card[data-semester="${semester}"]`);
            card.classList.add('has-file');
            $(`#status-s-${semester}`).textContent = `✓ ${parsed.json.length} baris`;
            $(`#status-s-${semester}`).classList.add('success');
            $(`#fname-s-${semester}`).textContent = file.name;

            showToast(`Semester ${semester}: ${parsed.json.length} baris dimuat`, 'success');
            updateConfigSection();
        } catch (err) {
            console.error(err);
            showToast(`Gagal membaca: ${err.message}`, 'error');
        }
        showLoading(false);
    };
    reader.readAsArrayBuffer(file);
}

// ============================================
// Multi Mode Grid (file per kelas per semester)
// ============================================
function setupMultiGrid() {
    const classLabels = [];
    for (let c = 0; c < state.classCount; c++) {
        classLabels.push(String.fromCharCode(65 + c)); // A, B, C, D, ...
    }

    // Build grid: rows = semesters, cols = classes
    const cols = state.classCount + 1; // +1 for row header
    let html = '';

    // Header row
    html += `<div class="multi-grid-cell header-cell semester-header">Semester</div>`;
    for (const label of classLabels) {
        html += `<div class="multi-grid-cell header-cell">Kelas ${label}</div>`;
    }

    // Data rows
    for (let sem = 1; sem <= 6; sem++) {
        html += `<div class="multi-grid-cell row-header">Semester ${sem}</div>`;
        for (let c = 0; c < state.classCount; c++) {
            const label = classLabels[c];
            const cellId = `m-${sem}-${label}`;
            const existing = state.multiData[`${sem}_${label}`];
            const hasFile = existing && existing.data.length > 0;
            html += `
            <div class="multi-grid-cell">
                <div class="mini-drop ${hasFile ? 'has-file' : ''}" id="drop-${cellId}" data-sem="${sem}" data-class="${label}">
                    <input type="file" id="file-${cellId}" accept=".xlsx,.xls,.csv" hidden>
                    ${hasFile ? `✓ ${existing.data.length}` : '+ Upload'}
                </div>
            </div>`;
        }
    }

    DOM.multiGrid.style.gridTemplateColumns = `100px repeat(${state.classCount}, minmax(130px, 1fr))`;
    DOM.multiGrid.innerHTML = html;

    // Setup listeners
    for (let sem = 1; sem <= 6; sem++) {
        for (let c = 0; c < state.classCount; c++) {
            const label = classLabels[c];
            const cellId = `m-${sem}-${label}`;
            const dropEl = $(`#drop-${cellId}`);
            const fileInput = $(`#file-${cellId}`);

            dropEl.addEventListener('click', () => fileInput.click());
            fileInput.addEventListener('change', (e) => {
                if (e.target.files[0]) handleMultiFile(sem, label, e.target.files[0], cellId);
            });
        }
    }
}

function handleMultiFile(semester, classLabel, file, cellId) {
    const ext = file.name.split('.').pop().toLowerCase();
    if (!['xlsx', 'xls', 'csv'].includes(ext)) {
        showToast('Format file tidak didukung.', 'error');
        return;
    }

    showLoading(true, `Membaca Smt ${semester} Kelas ${classLabel}...`);
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const wb = XLSX.read(data, { type: 'array' });
            const ws = wb.Sheets[wb.SheetNames[0]];
            const parsed = parseWorksheet(ws);

            if (parsed.json.length === 0) {
                showToast(`Smt ${semester} Kelas ${classLabel}: File kosong.`, 'error');
                showLoading(false);
                return;
            }

            const headers = parsed.headers;
            const storeKey = `${semester}_${classLabel}`;
            state.multiData[storeKey] = { data: parsed.json, headers, className: classLabel, metadata: parsed.metadata };
            state.columnConfig[`multi_${storeKey}`] = autoDetectColumns(headers, false, parsed.metadata);

            // Update UI
            const dropEl = $(`#drop-${cellId}`);
            dropEl.classList.add('has-file');
            dropEl.textContent = `✓ ${parsed.json.length}`;

            showToast(`Smt ${semester} Kelas ${classLabel}: ${parsed.json.length} baris`, 'success');
            updateConfigSection();
        } catch (err) {
            console.error(err);
            showToast(`Gagal membaca: ${err.message}`, 'error');
        }
        showLoading(false);
    };
    reader.readAsArrayBuffer(file);
}

// ============================================
// Shared Excel Parsing
// ============================================

/**
 * Parse an Excel worksheet — handles Leger format with multi-row headers,
 * metadata rows (Sekolah, Kelas), and duplicate column names.
 */
function parseWorksheet(ws) {
    const jsonArray = XLSX.utils.sheet_to_json(ws, { header: 1 });

    // 1. Extract metadata (Kelas, Sekolah) from top rows
    const metadata = extractSheetMetadata(jsonArray);

    // 2. Find the best header row using scoring
    const headerRowIndex = findBestHeaderRow(jsonArray);

    // 3. Get raw headers, replace in-cell newlines with spaces
    let rawHeaders = [];
    if (headerRowIndex >= 0 && jsonArray[headerRowIndex]) {
        rawHeaders = jsonArray[headerRowIndex].map(c =>
            String(c || '').replace(/[\r\n]+/g, ' ').trim()
        );
    }

    // 4. Try to merge with sub-header row(s) for multi-row headers
    rawHeaders = mergeSubHeaders(jsonArray, headerRowIndex, rawHeaders);

    // 5. Make headers unique (ipa → ipa, ipa_2, ipa_3, …)
    const uniqueHeaders = makeUniqueHeaders(rawHeaders);

    // 6. Find the first actual data row (skip sub-headers & blanks)
    const dataStartRow = findDataStartRow(jsonArray, headerRowIndex, uniqueHeaders.length);

    // 7. Build row objects
    const json = [];
    for (let i = dataStartRow; i < jsonArray.length; i++) {
        const rowArr = jsonArray[i];
        if (!rowArr || rowArr.length === 0 ||
            rowArr.every(c => c === null || c === undefined || c === '')) continue;
        const obj = {};
        for (let j = 0; j < uniqueHeaders.length; j++) {
            obj[uniqueHeaders[j]] = j < rowArr.length ? rowArr[j] : '';
        }
        json.push(obj);
    }

    return { json, headers: uniqueHeaders, metadata };
}

/**
 * Extract metadata like Kelas and Sekolah from the first few rows of the sheet.
 */
function extractSheetMetadata(jsonArray) {
    const metadata = { kelas: '', sekolah: '' };
    const searchRows = Math.min(jsonArray.length, 15);

    for (let i = 0; i < searchRows; i++) {
        const row = jsonArray[i];
        if (!row) continue;

        // Scan each cell and its neighbors
        for (let j = 0; j < row.length; j++) {
            const cell = String(row[j] || '').trim();
            const cellLower = cell.toLowerCase();

            // Pattern 1: "Kelas : X. A" all in one cell
            const kelasInline = cell.match(/^kelas\s*[:=]\s*(.+)/i);
            if (kelasInline) {
                metadata.kelas = kelasInline[1].trim();
                continue;
            }

            // Pattern 2: "Kelas" in one cell, value in a subsequent cell
            if (cellLower === 'kelas') {
                for (let k = j + 1; k < row.length; k++) {
                    const v = String(row[k] || '').replace(/^[:=]\s*/, '').trim();
                    if (v && !/^mata/i.test(v)) {
                        metadata.kelas = v;
                        break;
                    }
                }
            }

            // Pattern 3: Sekolah
            const sekolahInline = cell.match(/^sekolah\s*[:=]\s*(.+)/i);
            if (sekolahInline) {
                metadata.sekolah = sekolahInline[1].trim();
                continue;
            }
            if (cellLower === 'sekolah') {
                for (let k = j + 1; k < row.length; k++) {
                    const v = String(row[k] || '').replace(/^[:=]\s*/, '').trim();
                    if (v) { metadata.sekolah = v; break; }
                }
            }
        }

        // Also try joining the whole row as a string
        const rowStr = row.map(c => String(c || '')).join(' ');
        if (!metadata.kelas) {
            const m = rowStr.match(/kelas\s*[:=]\s*([^,;]+)/i);
            if (m) metadata.kelas = m[1].trim();
        }
    }

    return metadata;
}

/**
 * Find the best header row by scoring each row.
 */
function findBestHeaderRow(jsonArray) {
    let bestIndex = 0;
    let bestScore = -1;
    const searchLimit = Math.min(jsonArray.length, 30);

    for (let i = 0; i < searchLimit; i++) {
        const row = jsonArray[i];
        if (!row || row.length === 0) continue;

        const cells = row.map(c => String(c || '').replace(/[\r\n]+/g, ' ').toLowerCase().trim());
        let score = 0;

        // +3 for "nama" related header
        if (cells.some(c => c.includes('nama') || c.includes('name') || c.includes('peserta'))) score += 3;
        // +2 for "no" / "nomor"
        if (cells.some(c => c === 'no' || c === 'nomor' || c === 'no.')) score += 2;
        // +2 for NIS / NISN
        if (cells.some(c => c === 'nis' || c === 'nisn' || c.includes('nisn'))) score += 2;
        // +2 for many non-empty short-text cells (typical header row)
        const nonEmpty = cells.filter(c => c.length > 0 && c.length < 40);
        if (nonEmpty.length >= 5) score += 2;
        if (nonEmpty.length >= 10) score += 2;
        // +2 for "nilai" / "score"
        if (cells.some(c => c.includes('nilai') || c.includes('score') || c.includes('angka'))) score += 2;
        // +2 for "mapel" / "mata pelajaran"
        if (cells.some(c => c.includes('mata pelajaran') || c.includes('mapel') || c.includes('subject'))) score += 2;
        // +1 for "kelas"
        if (cells.some(c => c.includes('kelas') || c.includes('rombel'))) score += 1;

        // Penalties for metadata rows
        const rowStr = cells.join(' ');
        if (rowStr.includes('leger') || rowStr.includes('rapor') || rowStr.includes('tahun pelajaran')) score -= 5;
        if (rowStr.includes('sekolah') && !rowStr.includes('nama')) score -= 5;
        if (/^kelas$/.test(cells[0]) && nonEmpty.length < 5) score -= 5;
        if (rowStr.includes('mata pelajaran') && nonEmpty.length < 4) score -= 3; // Merged "MATA PELAJARAN" row
        if (nonEmpty.length < 3) score -= 3;

        if (score > bestScore) {
            bestScore = score;
            bestIndex = i;
        }
    }

    return bestIndex;
}

/**
 * Merge sub-header rows into the main header row (for multi-row Leger headers).
 */
function mergeSubHeaders(jsonArray, headerRowIndex, rawHeaders) {
    for (let offset = 1; offset <= 2; offset++) {
        const subIdx = headerRowIndex + offset;
        if (subIdx >= jsonArray.length || !jsonArray[subIdx]) continue;

        const subRow = jsonArray[subIdx];

        // If the first non-empty cell is a small integer, it's a data row — stop merging
        const firstNonEmpty = subRow.find(c => c !== null && c !== undefined && String(c).trim() !== '');
        if (firstNonEmpty !== undefined) {
            const val = String(firstNonEmpty).trim();
            if (/^\d{1,3}$/.test(val) && parseInt(val) <= jsonArray.length) break;
        }

        const subCells = subRow.map(c => String(c || '').replace(/[\r\n]+/g, ' ').trim());
        if (!subCells.some(c => c.length > 0)) continue;

        // Merge: fill blanks in main header with sub-header content
        for (let i = 0; i < Math.max(rawHeaders.length, subCells.length); i++) {
            const main = (rawHeaders[i] || '').trim();
            const sub  = (subCells[i] || '').trim();
            if (i >= rawHeaders.length) {
                rawHeaders.push(sub);
            } else if (!main && sub) {
                rawHeaders[i] = sub;
            } else if (main && sub && main.toLowerCase() !== sub.toLowerCase()) {
                rawHeaders[i] = main + ' ' + sub;
            }
        }
    }
    return rawHeaders;
}

/**
 * Make an array of headers unique by appending _2, _3, … to duplicates.
 */
function makeUniqueHeaders(rawHeaders) {
    const unique = [];
    rawHeaders.forEach((h, i) => {
        let text = h || `Column${i + 1}`;
        if (unique.includes(text)) {
            let c = 2;
            while (unique.includes(`${text}_${c}`)) c++;
            text = `${text}_${c}`;
        }
        unique.push(text);
    });
    return unique;
}

/**
 * Find the first data row after the header, skipping sub-headers and blanks.
 */
function findDataStartRow(jsonArray, headerRowIndex, headerCount) {
    for (let i = headerRowIndex + 1; i < jsonArray.length; i++) {
        const row = jsonArray[i];
        if (!row || row.length === 0) continue;

        // If first cell is a small integer (row number), this is a data row
        const first = row[0];
        if (first !== null && first !== undefined) {
            const val = String(first).trim();
            if (/^\d{1,4}$/.test(val)) return i;
        }

        // If the row has significant numeric content, it's probably data
        let numCount = 0, total = 0;
        for (const cell of row) {
            if (cell !== null && cell !== undefined && String(cell).trim() !== '') {
                total++;
                if (typeof cell === 'number' || !isNaN(parseFloat(cell))) numCount++;
            }
        }
        if (total >= 3 && numCount / total > 0.3) return i;
    }
    return headerRowIndex + 1;
}

// ============================================
// Column Auto-Detection
// ============================================
function autoDetectColumns(headers, hasClassCol, metadata) {
    metadata = metadata || {};
    const config = { format: 'long', nama: '', kelas: '', mapel: '', nilai: '', mapelCols: [], metadataKelas: metadata.kelas || '' };
    const hl = headers.map(h => h.toLowerCase().trim());

    // Nama
    const namaP = ['nama siswa', 'nama_siswa', 'nama lengkap', 'nama peserta', 'peserta didik', 'nama', 'name', 'student'];
    config.nama = findColumn(headers, hl, namaP);

    // Kelas (from column)
    if (hasClassCol) {
        const kelasP = ['kelas', 'class', 'rombel', 'rombongan belajar', 'grup'];
        config.kelas = findColumn(headers, hl, kelasP);
    }

    // Mapel
    const mapelP = ['mata pelajaran', 'mata_pelajaran', 'mapel', 'matpel', 'subject', 'pelajaran', 'bidang studi'];
    config.mapel = findColumn(headers, hl, mapelP);

    // Nilai
    const nilaiP = ['nilai', 'nilai akhir', 'nilai_akhir', 'score', 'grade', 'skor', 'angka', 'na'];
    config.nilai = findColumn(headers, hl, nilaiP);

    // Format detection
    if (!config.mapel && !config.nilai) {
        config.format = 'wide';

        // Exclude known non-subject columns
        const excludePatterns = [
            'no', 'no.', 'nomor', 'nis', 'nisn', 'id', 'nip',
            ...namaP,
            'kelas', 'class', 'rombel', 'rombongan belajar',
            'semester', 'tahun', 'tahun ajaran',
            'jumlah', 'total', 'rata', 'rata-rata', 'rata rata', 'rerata',
            'ranking', 'peringkat', 'rank',
        ];
        // Also create startsWith patterns for Column* placeholders
        config.mapelCols = [];

        for (let i = 0; i < headers.length; i++) {
            const lower = hl[i];
            if (!lower || lower.startsWith('column')) continue; // skip empty / placeholder headers

            let isExcluded = false;
            for (const pat of excludePatterns) {
                if (lower === pat || lower.startsWith(pat + ' ') || lower.endsWith(' ' + pat) || lower.startsWith(pat + '_')) {
                    isExcluded = true;
                    break;
                }
            }
            if (!isExcluded && headers[i].trim() !== '') {
                config.mapelCols.push(headers[i]);
            }
        }
    } else {
        config.format = 'long';
    }

    return config;
}

function findColumn(headers, headersLower, patterns) {
    // Try exact match first, then partial
    for (const pattern of patterns) {
        const idx = headersLower.indexOf(pattern);
        if (idx !== -1) return headers[idx];
    }
    for (let i = 0; i < headersLower.length; i++) {
        for (const pattern of patterns) {
            if (headersLower[i].includes(pattern)) return headers[i];
        }
    }
    return '';
}

// ============================================
// Config Section
// ============================================
function updateConfigSection() {
    const sources = getActiveSources();
    if (sources.length === 0) {
        DOM.configSection.classList.add('hidden');
        DOM.actionBar.classList.add('hidden');
        return;
    }

    DOM.configSection.classList.remove('hidden');
    DOM.actionBar.classList.remove('hidden');

    // Check if all configs are the same (to group them)
    const isMulti = state.uploadMode === 'multi';
    const isSingle = state.uploadMode === 'single';

    // For single mode, group by semester
    // For multi mode, show representative config (assume same format)
    let html = '';

    if (isSingle) {
        for (const src of sources) {
            const { key, label, headers, config } = src;
            html += buildConfigCard(key, label, headers, config, true);
        }
    } else {
        // Multi mode: show first source as template, apply to all
        // But group by semester — typically all files per semester have the same format
        const semGroups = {};
        for (const src of sources) {
            const sem = src.semester;
            if (!semGroups[sem]) semGroups[sem] = src;
        }
        for (const sem of Object.keys(semGroups).sort()) {
            const src = semGroups[sem];
            html += buildConfigCard(src.key, `Semester ${sem} (semua kelas)`, src.headers, src.config, false);
        }
    }

    DOM.configGrid.innerHTML = html;

    // Attach change listeners for selects
    DOM.configGrid.querySelectorAll('select[data-configkey]').forEach(sel => {
        sel.addEventListener('change', (e) => {
            const configKey = e.target.dataset.configkey;
            const field = e.target.dataset.field;
            const value = e.target.value;
            applyConfigUpdate(configKey, field, value);
        });
    });

    // Attach change listeners for format radio
    DOM.configGrid.querySelectorAll('input[type="radio"][data-configkey]').forEach(rad => {
        rad.addEventListener('change', (e) => {
            const configKey = e.target.dataset.configkey;
            const format = e.target.value;
            applyConfigUpdate(configKey, 'format', format);
            updateConfigSection(); // Re-render to show appropriate fields
        });
    });

    // Attach change listeners for mapel checkboxes (Wide format)
    DOM.configGrid.querySelectorAll('input[type="checkbox"][data-configkey]').forEach(chk => {
        chk.addEventListener('change', (e) => {
            const configKey = e.target.dataset.configkey;
            
            if (state.uploadMode === 'multi') {
                const sem = configKey.split('_')[1].split('_')[0];
                for (const srcKey of Object.keys(state.columnConfig)) {
                    if (srcKey.startsWith(`multi_${sem}_`)) {
                        updateMapelColsList(srcKey, e.target.value, e.target.checked);
                    }
                }
            } else {
                updateMapelColsList(configKey, e.target.value, e.target.checked);
            }
        });
    });
}

function updateMapelColsList(configKey, value, isChecked) {
    const arr = state.columnConfig[configKey].mapelCols || [];
    if (isChecked) {
        if (!arr.includes(value)) arr.push(value);
    } else {
        const idx = arr.indexOf(value);
        if (idx !== -1) arr.splice(idx, 1);
    }
    state.columnConfig[configKey].mapelCols = arr;
}

function applyConfigUpdate(configKey, field, value) {
    if (state.uploadMode === 'multi') {
        const sem = configKey.split('_')[1].split('_')[0]; 
        for (const srcKey of Object.keys(state.columnConfig)) {
            if (srcKey.startsWith(`multi_${sem}_`)) {
                state.columnConfig[srcKey][field] = value;
            }
        }
    } else {
        state.columnConfig[configKey][field] = value;
    }
}

function buildConfigCard(configKey, label, headers, config, showKelas) {
    const rowCount = getSourceRowCount(configKey);
    const isWide = config.format === 'wide';
    
    let html = `
    <div class="config-card">
        <h3><span>${label}</span><span class="badge">${rowCount} baris</span></h3>
        
        <div class="config-row" style="margin-bottom: 20px;">
            <label style="margin-bottom: 8px;">Tipe Format Data</label>
            <div style="display: flex; gap: 15px;">
                <label style="font-weight: normal; font-size: 0.9rem; cursor: pointer; display: flex; align-items: center; gap: 5px;">
                    <input type="radio" name="fmt_${configKey}" data-configkey="${configKey}" value="long" ${!isWide ? 'checked' : ''}> Standar (Memanjang)
                </label>
                <label style="font-weight: normal; font-size: 0.9rem; cursor: pointer; display: flex; align-items: center; gap: 5px;">
                    <input type="radio" name="fmt_${configKey}" data-configkey="${configKey}" value="wide" ${isWide ? 'checked' : ''}> Leger (Melebar)
                </label>
            </div>
        </div>

        <div class="config-row">
            <label>Kolom Nama Siswa</label>
            <select class="select-input" data-configkey="${configKey}" data-field="nama">
                <option value="">-- Pilih --</option>
                ${headers.map(h => `<option value="${escapeHtml(h)}" ${h === config.nama ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('')}
            </select>
        </div>
        ${showKelas ? `
        <div class="config-row">
            <label>Kolom Kelas <span class="optional-tag">(opsional — bisa terdeteksi dari metadata sheet)</span></label>
            <select class="select-input" data-configkey="${configKey}" data-field="kelas">
                <option value="">-- Tidak ada / Pilih --</option>
                ${headers.map(h => `<option value="${escapeHtml(h)}" ${h === config.kelas ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('')}
            </select>
            ${config.metadataKelas ? `<span class="optional-tag" style="color: #4ade80;">✓ Kelas terdeteksi dari sheet: <strong>${escapeHtml(config.metadataKelas)}</strong></span>` : ''}
        </div>` : ''}
    `;

    if (isWide) {
        html += `
        <div class="config-row">
            <label>Centang Kolom Mata Pelajaran (Nilai)</label>
            <div style="display: grid; grid-template-columns: repeat(auto-fill, minmax(140px, 1fr)); gap: 8px; margin-top: 5px; padding: 10px; background: rgba(0,0,0,0.2); border-radius: 8px; max-height: 200px; overflow-y: auto;">
                ${headers.map(h => {
                    const checked = (config.mapelCols || []).includes(h) ? 'checked' : '';
                    return `
                    <label style="font-size: 0.85rem; display: flex; align-items: center; gap: 6px; cursor: pointer;">
                        <input type="checkbox" data-configkey="${configKey}" value="${escapeHtml(h)}" ${checked}>
                        <span style="white-space: nowrap; overflow: hidden; text-overflow: ellipsis;">${escapeHtml(h)}</span>
                    </label>`;
                }).join('')}
            </div>
        </div>
        `;
    } else {
        html += `
        <div class="config-row">
            <label>Kolom Mata Pelajaran</label>
            <select class="select-input" data-configkey="${configKey}" data-field="mapel">
                <option value="">-- Pilih --</option>
                ${headers.map(h => `<option value="${escapeHtml(h)}" ${h === config.mapel ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('')}
            </select>
        </div>
        <div class="config-row">
            <label>Kolom Nilai</label>
            <select class="select-input" data-configkey="${configKey}" data-field="nilai">
                <option value="">-- Pilih --</option>
                ${headers.map(h => `<option value="${escapeHtml(h)}" ${h === config.nilai ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('')}
            </select>
        </div>`;
    }

    html += `</div>`;
    return html;
}

function getActiveSources() {
    const sources = [];

    if (state.uploadMode === 'single') {
        for (const sem of Object.keys(state.singleData).sort()) {
            const d = state.singleData[sem];
            const key = `single_${sem}`;
            sources.push({
                key, semester: sem,
                label: `Semester ${sem}`,
                headers: d.headers,
                config: state.columnConfig[key],
            });
        }
    } else {
        for (const storeKey of Object.keys(state.multiData).sort()) {
            const d = state.multiData[storeKey];
            const key = `multi_${storeKey}`;
            const [sem, cls] = storeKey.split('_');
            sources.push({
                key, semester: sem, className: cls,
                label: `Smt ${sem} Kelas ${cls}`,
                headers: d.headers,
                config: state.columnConfig[key],
            });
        }
    }

    return sources;
}

function getSourceRowCount(configKey) {
    if (configKey.startsWith('single_')) {
        const sem = configKey.replace('single_', '');
        return state.singleData[sem]?.data?.length || 0;
    } else {
        const storeKey = configKey.replace('multi_', '');
        return state.multiData[storeKey]?.data?.length || 0;
    }
}

// ============================================
// Merge Logic
// ============================================
function mergeData() {
    const sources = getActiveSources();
    if (sources.length === 0) {
        showToast('Belum ada file yang diunggah.', 'error');
        return;
    }

    // Validate configs
    for (const src of sources) {
        const c = src.config;
        const isWide = c.format === 'wide';

        // Nama is always required
        if (!c.nama) {
            showToast(`Konfigurasi kolom ${src.label} belum lengkap (Nama wajib diisi).`, 'error');
            return;
        }

        // Wide/Leger format: need mapelCols
        if (isWide) {
            if (!c.mapelCols || c.mapelCols.length === 0) {
                showToast(`${src.label}: Centang minimal 1 kolom mata pelajaran (format Leger).`, 'error');
                return;
            }
        } else {
            // Long format: need mapel + nilai
            if (!c.mapel || !c.nilai) {
                showToast(`Konfigurasi kolom ${src.label} belum lengkap (Mapel dan Nilai wajib untuk format Standar).`, 'error');
                return;
            }
        }

        // Kelas: either from column, metadata, or multi-mode (not required anymore)
        // Just warn if nothing available in single mode
        if (state.uploadMode === 'single' && !c.kelas && !c.metadataKelas) {
            showToast(`Peringatan: Kolom Kelas tidak ditemukan untuk ${src.label}. Kelas akan kosong.`, 'info');
        }
    }

    showLoading(true, 'Menggabungkan data...');

    setTimeout(() => {
        try {
            // mergedMap: key = normalizedNama|||normalizedMapel
            // value = { nama, mapel, kelas_final, smt1..smt6, classHistory: {sem: kelas} }
            const mergedMap = new Map();

            // Process each source
            for (const src of sources) {
                const sem = parseInt(src.semester);
                const cfg = src.config;
                const isWide = cfg.format === 'wide';
                let rows, sourceClassName;

                if (state.uploadMode === 'single') {
                    rows = state.singleData[src.semester].data;
                    sourceClassName = null; // from data column
                } else {
                    const storeKey = src.key.replace('multi_', '');
                    rows = state.multiData[storeKey].data;
                    sourceClassName = src.className; // from grid position
                }

                for (const row of rows) {
                    const namaRaw = row[cfg.nama];
                    if (!namaRaw) continue;
                    const namaNorm = normalize(String(namaRaw));
                    if (!namaNorm) continue;

                    let kelas = '';
                    if (state.uploadMode === 'single' && cfg.kelas) {
                        kelas = String(row[cfg.kelas] || '').trim();
                    } else if (state.uploadMode === 'single' && cfg.metadataKelas) {
                        // Use class from sheet metadata (e.g. "Kelas : X. A" in header area)
                        kelas = cfg.metadataKelas;
                    } else if (state.uploadMode === 'multi') {
                        kelas = `${sourceClassName}`;
                    }

                    // Helper to insert to map
                    const insertRecord = (mapelRaw, nilaiRaw) => {
                        const mapelNorm = normalize(String(mapelRaw));
                        if (!mapelNorm) return;
                        
                        let nilai = nilaiRaw;
                        if (typeof nilai === 'string') nilai = nilai.replace(',', '.');
                        const numVal = parseFloat(nilai);

                        const mergeKey = `${namaNorm}|||${mapelNorm}`;

                        if (!mergedMap.has(mergeKey)) {
                            mergedMap.set(mergeKey, {
                                nama: capitalizeWords(String(namaRaw).trim()),
                                mapel: capitalizeWords(String(mapelRaw).trim()),
                                kelas_final: kelas,
                                smt1: null, smt2: null, smt3: null,
                                smt4: null, smt5: null, smt6: null,
                                classHistory: {},
                            });
                        }

                        const entry = mergedMap.get(mergeKey);
                        entry[`smt${sem}`] = isNaN(numVal) ? nilaiRaw : numVal;

                        // Track class per semester (update if later semester)
                        if (kelas) {
                            entry.classHistory[sem] = kelas;
                            // Final class = latest semester with class info
                            if (sem >= getMaxSemester(entry.classHistory)) {
                                entry.kelas_final = kelas;
                            }
                        }
                    };

                    if (isWide) {
                        for (const mapelCol of (cfg.mapelCols || [])) {
                            const nilai = row[mapelCol];
                            if (nilai !== undefined && nilai !== null && String(nilai).trim() !== '') {
                                insertRecord(mapelCol, nilai);
                            }
                        }
                    } else {
                        const mapel = row[cfg.mapel];
                        const nilai = row[cfg.nilai];
                        if (mapel && nilai !== undefined && nilai !== null && String(nilai).trim() !== '') {
                            insertRecord(mapel, nilai);
                        }
                    }
                }
            }

            // Compute averages & finalize
            const merged = Array.from(mergedMap.values()).map(row => {
                const vals = [];
                for (let s = 1; s <= 6; s++) {
                    const v = row[`smt${s}`];
                    if (v !== null && typeof v === 'number' && !isNaN(v)) vals.push(v);
                }
                row.rata2 = vals.length > 0 ? +(vals.reduce((a, b) => a + b, 0) / vals.length).toFixed(2) : null;
                return row;
            });

            // Sort by final class, then name, then subject
            merged.sort((a, b) => {
                const clsCmp = (a.kelas_final || '').localeCompare(b.kelas_final || '', 'id', { numeric: true });
                if (clsCmp !== 0) return clsCmp;
                const nameCmp = a.nama.localeCompare(b.nama, 'id', { numeric: true });
                if (nameCmp !== 0) return nameCmp;
                return a.mapel.localeCompare(b.mapel, 'id', { numeric: true });
            });

            state.mergedData = merged;

            // Unique classes
            const classSet = new Set(merged.map(r => r.kelas_final).filter(Boolean));
            state.allClasses = Array.from(classSet).sort((a, b) => a.localeCompare(b, 'id', { numeric: true }));

            // Student class history (for the history panel)
            buildClassHistory(mergedMap);

            // Stats
            const uniqueStudents = new Set(merged.map(r => r.nama));
            const uniqueSubjects = new Set(merged.map(r => r.mapel));
            animateCounter(DOM.statStudents, uniqueStudents.size);
            animateCounter(DOM.statSubjects, uniqueSubjects.size);
            animateCounter(DOM.statClasses, state.allClasses.length);
            animateCounter(DOM.statRows, merged.length);

            // Class tabs
            buildClassTabs();

            // Subject filter
            populateSubjectFilter(uniqueSubjects);

            // Apply initial filter & render
            state.activeClass = 'all';
            state.searchQuery = '';
            state.filterSubject = '';
            state.currentPage = 1;
            DOM.searchInput.value = '';
            applyFilters();

            // Show result
            DOM.resultSection.classList.remove('hidden');
            DOM.resultSection.scrollIntoView({ behavior: 'smooth', block: 'start' });

            const semCount = new Set(sources.map(s => s.semester)).size;
            showToast(`Berhasil! ${merged.length} data dari ${semCount} semester & ${state.allClasses.length} kelas.`, 'success');

        } catch (err) {
            console.error(err);
            showToast(`Gagal merge: ${err.message}`, 'error');
        }
        showLoading(false);
    }, 100);
}

function getMaxSemester(classHistory) {
    const semesters = Object.keys(classHistory).map(Number);
    return semesters.length > 0 ? Math.max(...semesters) : 0;
}

function buildClassHistory(mergedMap) {
    // Build per-student class history (collapse across subjects)
    const studentMap = {};
    for (const [, entry] of mergedMap) {
        const nameKey = normalize(entry.nama);
        if (!studentMap[nameKey]) {
            studentMap[nameKey] = { nama: entry.nama, history: {} };
        }
        for (const [sem, cls] of Object.entries(entry.classHistory)) {
            studentMap[nameKey].history[sem] = cls;
        }
    }

    // Find students who changed classes
    state.studentClassHistory = {};
    for (const [nameKey, info] of Object.entries(studentMap)) {
        const classes = Object.values(info.history);
        const uniqueClasses = new Set(classes);
        if (uniqueClasses.size > 1) {
            state.studentClassHistory[nameKey] = info;
        }
    }

    // Render history panel
    const movers = Object.values(state.studentClassHistory);
    if (movers.length > 0) {
        DOM.classHistorySection.classList.remove('hidden');
        DOM.classHistoryList.innerHTML = movers.sort((a, b) => a.nama.localeCompare(b.nama, 'id', { numeric: true })).map(s => {
            const semKeys = Object.keys(s.history).map(Number).sort();
            const classesHtml = semKeys.map((sem, i) => {
                const isLast = i === semKeys.length - 1;
                return `<span class="history-class-badge ${isLast ? 'current' : ''}">Smt ${sem}: ${s.history[sem]}</span>`;
            }).join('');
            return `
            <div class="history-card">
                <span class="history-name">${escapeHtml(s.nama)}</span>
                <span class="history-arrow">→</span>
                <div class="history-classes">${classesHtml}</div>
            </div>`;
        }).join('');
    } else {
        DOM.classHistorySection.classList.add('hidden');
    }
}

// ============================================
// Class Tabs
// ============================================
function buildClassTabs() {
    const allStudents = new Set(state.mergedData.map(r => r.nama));
    let html = `<button class="class-tab active" data-class="all">Semua Kelas <span class="tab-count">${allStudents.size}</span></button>`;

    for (const cls of state.allClasses) {
        const count = new Set(state.mergedData.filter(r => r.kelas_final === cls).map(r => r.nama)).size;
        html += `<button class="class-tab" data-class="${escapeHtml(cls)}">${escapeHtml(cls)} <span class="tab-count">${count}</span></button>`;
    }

    DOM.classTabs.innerHTML = html;

    DOM.classTabs.querySelectorAll('.class-tab').forEach(tab => {
        tab.addEventListener('click', () => {
            DOM.classTabs.querySelectorAll('.class-tab').forEach(t => t.classList.remove('active'));
            tab.classList.add('active');
            state.activeClass = tab.dataset.class;
            state.currentPage = 1;
            applyFilters();
        });
    });
}

// ============================================
// Search / Filter
// ============================================
function handleSearch() {
    state.searchQuery = DOM.searchInput.value.trim().toLowerCase();
    state.currentPage = 1;
    applyFilters();
}

function handleFilter() {
    state.filterSubject = DOM.filterSubject.value;
    state.currentPage = 1;
    applyFilters();
}

function applyFilters() {
    let data = state.mergedData;

    // Class filter
    if (state.activeClass !== 'all') {
        data = data.filter(r => r.kelas_final === state.activeClass);
    }

    // Search by student name
    if (state.searchQuery) {
        data = data.filter(r => r.nama.toLowerCase().includes(state.searchQuery));
    }

    state.filteredData = data;
    renderTable();
}

function populateSubjectFilter(subjects) {
    const sorted = Array.from(subjects).sort((a, b) => a.localeCompare(b, 'id', { numeric: true }));
    DOM.filterSubject.innerHTML = `<option value="">Semua Mapel</option>` +
        sorted.map(s => `<option value="${s}">${s}</option>`).join('');
}

/**
 * Pivot flat data into per-student rows with subjects as column groups.
 */
function pivotData(data) {
    const studentMap = new Map();
    for (const row of data) {
        const key = normalize(row.nama);
        if (!studentMap.has(key)) {
            studentMap.set(key, { nama: row.nama, kelas_final: row.kelas_final, subjects: {} });
        }
        const student = studentMap.get(key);
        student.subjects[row.mapel] = {
            smt1: row.smt1, smt2: row.smt2, smt3: row.smt3,
            smt4: row.smt4, smt5: row.smt5, smt6: row.smt6,
            rata2: row.rata2
        };
        // Keep latest kelas
        if (row.kelas_final) student.kelas_final = row.kelas_final;
    }
    const students = Array.from(studentMap.values());
    students.sort((a, b) => a.nama.localeCompare(b.nama, 'id', { numeric: true }));
    return students;
}

// ============================================
// Table Rendering (Pivot Format)
// ============================================
function renderTable() {
    const data = state.filteredData;

    // Get all subjects
    const allSubjects = [...new Set(state.mergedData.map(r => r.mapel))].sort((a, b) => a.localeCompare(b, 'id', { numeric: true }));
    const displaySubjects = state.filterSubject ? [state.filterSubject] : allSubjects;

    // Pivot into per-student rows
    const students = pivotData(data);
    const total = students.length;
    const start = (state.currentPage - 1) * state.rowsPerPage;
    const end = start + state.rowsPerPage;
    const page = students.slice(start, end);

    const showKelas = state.activeClass === 'all' && state.allClasses.length > 1;
    const fixedCols = 2 + (showKelas ? 1 : 0);
    const totalCols = fixedCols + displaySubjects.length * 7;

    // Header Row 1: No, Nama, [Kelas], then subject names spanning 7 cols each
    let thead = '<tr class="pivot-header-row1">';
    thead += '<th rowspan="2" class="th-fixed">No</th>';
    thead += '<th rowspan="2" class="th-fixed th-nama">Nama Siswa</th>';
    if (showKelas) thead += '<th rowspan="2" class="th-fixed">Kelas</th>';
    displaySubjects.forEach((subj, idx) => {
        const evenOdd = idx % 2 === 0 ? 'subj-even' : 'subj-odd';
        thead += `<th colspan="7" class="subject-group-header ${evenOdd}">${escapeHtml(subj)}</th>`;
    });
    thead += '</tr>';

    // Header Row 2: S1–S6, RRT for each subject
    thead += '<tr class="pivot-header-row2">';
    displaySubjects.forEach((_, idx) => {
        const evenOdd = idx % 2 === 0 ? 'subj-even' : 'subj-odd';
        thead += `<th class="${evenOdd}">S1</th><th class="${evenOdd}">S2</th><th class="${evenOdd}">S3</th>`;
        thead += `<th class="${evenOdd}">S4</th><th class="${evenOdd}">S5</th><th class="${evenOdd}">S6</th>`;
        thead += `<th class="${evenOdd} th-rrt">RRT</th>`;
    });
    thead += '</tr>';
    DOM.resultThead.innerHTML = thead;

    // Body
    if (page.length === 0) {
        DOM.resultTbody.innerHTML = `<tr><td colspan="${totalCols}" style="text-align:center;padding:40px;color:var(--text-muted);">Tidak ada data.</td></tr>`;
    } else {
        let tbody = '';
        page.forEach((student, i) => {
            tbody += '<tr>';
            tbody += `<td>${start + i + 1}</td>`;
            tbody += `<td class="td-nama"><strong>${escapeHtml(student.nama)}</strong></td>`;
            if (showKelas) tbody += `<td class="class-cell">${escapeHtml(student.kelas_final || '-')}</td>`;
            displaySubjects.forEach((subj, idx) => {
                const vals = student.subjects[subj];
                const evenOdd = idx % 2 === 0 ? 'subj-even' : 'subj-odd';
                if (vals) {
                    for (let s = 1; s <= 6; s++) tbody += gradeCellClass(vals[`smt${s}`], evenOdd);
                    tbody += `<td class="grade-cell avg-cell ${evenOdd}">${vals.rata2 != null ? vals.rata2.toFixed(2) : '—'}</td>`;
                } else {
                    for (let s = 0; s < 7; s++) tbody += `<td class="grade-cell grade-empty ${evenOdd}">—</td>`;
                }
            });
            tbody += '</tr>';
        });
        DOM.resultTbody.innerHTML = tbody;
    }

    // Footer
    DOM.showingInfo.textContent = `Menampilkan ${total > 0 ? start + 1 : 0}–${Math.min(end, total)} dari ${total} siswa`;
    renderPagination(total);

    // Update export button label
    if (state.activeClass === 'all') {
        DOM.btnExportCurrent.textContent = 'Export Semua';
    } else {
        DOM.btnExportCurrent.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="18" height="18"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg> Export ${state.activeClass}`;
    }
}

function gradeCell(value) {
    if (value === null || value === '' || value === undefined) {
        return `<td class="grade-cell grade-empty">—</td>`;
    }
    if (typeof value !== 'number') {
        return `<td class="grade-cell">${escapeHtml(String(value))}</td>`;
    }
    let cls = 'grade-mid';
    if (value >= 80) cls = 'grade-high';
    else if (value < 60) cls = 'grade-low';
    return `<td class="grade-cell ${cls}">${value}</td>`;
}

function gradeCellClass(value, extraClass) {
    if (value === null || value === '' || value === undefined) {
        return `<td class="grade-cell grade-empty ${extraClass}">—</td>`;
    }
    if (typeof value !== 'number') {
        return `<td class="grade-cell ${extraClass}">${escapeHtml(String(value))}</td>`;
    }
    let cls = 'grade-mid';
    if (value >= 80) cls = 'grade-high';
    else if (value < 60) cls = 'grade-low';
    return `<td class="grade-cell ${cls} ${extraClass}">${value}</td>`;
}

function renderPagination(total) {
    const totalPages = Math.ceil(total / state.rowsPerPage);
    if (totalPages <= 1) { DOM.pagination.innerHTML = ''; return; }

    let html = `<button ${state.currentPage === 1 ? 'disabled' : ''} data-page="${state.currentPage - 1}">‹</button>`;
    const maxShow = 7;
    let sp = Math.max(1, state.currentPage - Math.floor(maxShow / 2));
    let ep = Math.min(totalPages, sp + maxShow - 1);
    if (ep - sp + 1 < maxShow) sp = Math.max(1, ep - maxShow + 1);

    if (sp > 1) {
        html += `<button data-page="1">1</button>`;
        if (sp > 2) html += `<button disabled>…</button>`;
    }
    for (let p = sp; p <= ep; p++) {
        html += `<button data-page="${p}" class="${p === state.currentPage ? 'active' : ''}">${p}</button>`;
    }
    if (ep < totalPages) {
        if (ep < totalPages - 1) html += `<button disabled>…</button>`;
        html += `<button data-page="${totalPages}">${totalPages}</button>`;
    }
    html += `<button ${state.currentPage === totalPages ? 'disabled' : ''} data-page="${state.currentPage + 1}">›</button>`;

    DOM.pagination.innerHTML = html;
    DOM.pagination.querySelectorAll('button:not([disabled])').forEach(btn => {
        btn.addEventListener('click', () => {
            state.currentPage = parseInt(btn.dataset.page);
            renderTable();
        });
    });
}

// ============================================
// Export
// ============================================
function exportToExcel(mode) {
    if (state.mergedData.length === 0) {
        showToast('Tidak ada data.', 'error');
        return;
    }

    const wb = XLSX.utils.book_new();
    const dateStr = formatDate();

    if (mode === 'all') {
        // Multi-sheet: one sheet per class + summary sheet
        // Summary sheet (all)
        addSheetToWorkbook(wb, state.mergedData, 'Semua Kelas', true);

        // Per class
        for (const cls of state.allClasses) {
            const classData = state.mergedData.filter(r => r.kelas_final === cls);
            const sheetName = sanitizeSheetName(cls);
            addSheetToWorkbook(wb, classData, sheetName, false);
        }

        XLSX.writeFile(wb, `Nilai_Ijazah_Semua_Kelas_${dateStr}.xlsx`);
        showToast(`Exported semua kelas (${state.allClasses.length + 1} sheet)`, 'success');

    } else {
        // Current view
        const data = state.activeClass === 'all' ? state.mergedData :
            state.mergedData.filter(r => r.kelas_final === state.activeClass);
        const label = state.activeClass === 'all' ? 'Semua_Kelas' : sanitizeSheetName(state.activeClass);
        addSheetToWorkbook(wb, data, label, state.activeClass === 'all');
        XLSX.writeFile(wb, `Nilai_Ijazah_${label}_${dateStr}.xlsx`);
        showToast(`Exported: ${label}`, 'success');
    }
}

function addSheetToWorkbook(wb, data, sheetName, includeKelas) {
    // Get all subjects from data
    const allSubjects = [...new Set(data.map(r => r.mapel))].sort((a, b) => a.localeCompare(b, 'id', { numeric: true }));
    const students = pivotData(data);

    // Header row 1: No, Nama, [Kelas], then subject names spanning 7 cols
    const headerRow1 = ['No', 'Nama Siswa'];
    if (includeKelas) headerRow1.push('Kelas');
    for (const subj of allSubjects) {
        headerRow1.push(subj, '', '', '', '', '', '');
    }

    // Header row 2: blanks for fixed cols, then S1-S6, RRT per subject
    const headerRow2 = ['', ''];
    if (includeKelas) headerRow2.push('');
    for (let i = 0; i < allSubjects.length; i++) {
        headerRow2.push('S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'RRT');
    }

    // Data rows
    const dataRows = students.map((student, i) => {
        const row = [i + 1, student.nama];
        if (includeKelas) row.push(student.kelas_final || '');
        for (const subj of allSubjects) {
            const v = student.subjects[subj];
            if (v) {
                row.push(
                    v.smt1 != null ? v.smt1 : '', v.smt2 != null ? v.smt2 : '',
                    v.smt3 != null ? v.smt3 : '', v.smt4 != null ? v.smt4 : '',
                    v.smt5 != null ? v.smt5 : '', v.smt6 != null ? v.smt6 : '',
                    v.rata2 != null ? v.rata2 : ''
                );
            } else {
                row.push('', '', '', '', '', '', '');
            }
        }
        return row;
    });

    const allRows = [headerRow1, headerRow2, ...dataRows];
    const ws = XLSX.utils.aoa_to_sheet(allRows);

    // Column widths
    const cols = [{ wch: 5 }, { wch: 30 }];
    if (includeKelas) cols.push({ wch: 12 });
    for (let i = 0; i < allSubjects.length; i++) {
        cols.push({ wch: 6 }, { wch: 6 }, { wch: 6 }, { wch: 6 }, { wch: 6 }, { wch: 6 }, { wch: 8 });
    }
    ws['!cols'] = cols;

    // Merge subject header cells (row 0)
    ws['!merges'] = [];
    const offset = includeKelas ? 3 : 2;
    for (let i = 0; i < allSubjects.length; i++) {
        const startCol = offset + i * 7;
        ws['!merges'].push({ s: { r: 0, c: startCol }, e: { r: 0, c: startCol + 6 } });
    }

    XLSX.utils.book_append_sheet(wb, ws, sheetName);
}

function sanitizeSheetName(name) {
    return name.replace(/[\\\/\?\*\[\]]/g, '').substring(0, 31);
}

function formatDate() {
    const d = new Date();
    return `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
}

// ============================================
// Rename Mapel
// ============================================
function openRenameModal() {
    if (state.mergedData.length === 0) return;
    
    // Get unique subjects
    const subjects = new Set();
    state.mergedData.forEach(r => subjects.add(r.mapel));
    const sorted = Array.from(subjects).sort((a,b) => a.localeCompare(b, 'id', { numeric: true }));
    
    let html = '';
    sorted.forEach(s => {
        html += `
        <div class="rename-row">
            <label>${escapeHtml(s)}</label>
            <input type="text" data-orig="${escapeHtml(s)}" value="${escapeHtml(s)}" class="rename-input">
        </div>`;
    });
    
    DOM.renameList.innerHTML = html;
    DOM.renameModal.classList.remove('hidden');
}

function closeRenameModal() {
    DOM.renameModal.classList.add('hidden');
}

function saveRename() {
    const inputs = DOM.renameList.querySelectorAll('.rename-input');
    const changes = {}; // orig => new
    inputs.forEach(inp => {
        const orig = inp.dataset.orig;
        const newVal = inp.value.trim();
        if (newVal && newVal !== orig) {
            changes[orig] = capitalizeWords(newVal);
        }
    });
    
    if (Object.keys(changes).length === 0) {
        closeRenameModal();
        return;
    }
    
    // Update data and merge duplicates
    const newMergedMap = new Map();
    state.mergedData.forEach(row => {
        const finalMapel = changes[row.mapel] ? changes[row.mapel] : row.mapel;
        const key = `${normalize(row.nama)}|||${normalize(finalMapel)}`;
        
        if (!newMergedMap.has(key)) {
            newMergedMap.set(key, { ...row, mapel: finalMapel });
        } else {
            const existing = newMergedMap.get(key);
            for (let s = 1; s <= 6; s++) {
                if (row[`smt${s}`] !== null) {
                    existing[`smt${s}`] = row[`smt${s}`];
                }
            }
            if (row.kelas_final) {
                existing.kelas_final = row.kelas_final;
            }
            
            // Recompute rata2
            const vals = [];
            for (let s = 1; s <= 6; s++) {
                const v = existing[`smt${s}`];
                if (v !== null && typeof v === 'number' && !isNaN(v)) vals.push(v);
            }
            existing.rata2 = vals.length > 0 ? +(vals.reduce((a, b) => a + b, 0) / vals.length).toFixed(2) : null;
        }
    });
    
    state.mergedData = Array.from(newMergedMap.values());
    
    // Need to re-sort after mapel changes
    state.mergedData.sort((a, b) => {
        const clsCmp = (a.kelas_final || '').localeCompare(b.kelas_final || '', 'id', { numeric: true });
        if (clsCmp !== 0) return clsCmp;
        const nameCmp = a.nama.localeCompare(b.nama, 'id', { numeric: true });
        if (nameCmp !== 0) return nameCmp;
        return a.mapel.localeCompare(b.mapel, 'id', { numeric: true });
    });

    const uniqueSubjects = new Set(state.mergedData.map(r => r.mapel));
    populateSubjectFilter(uniqueSubjects);
    
    if (state.filterSubject && changes[state.filterSubject]) {
        state.filterSubject = changes[state.filterSubject];
    }
    DOM.filterSubject.value = state.filterSubject;
    
    animateCounter(DOM.statSubjects, uniqueSubjects.size);
    animateCounter(DOM.statRows, state.mergedData.length);

    applyFilters();
    closeRenameModal();
    showToast('Nama mata pelajaran berhasil diperbarui.', 'success');
}

// ============================================
// Reset
// ============================================
function resetAll() {
    state.singleData = {};
    state.multiData = {};
    state.columnConfig = {};
    state.mergedData = [];
    state.filteredData = [];
    state.activeClass = 'all';
    state.currentPage = 1;
    state.searchQuery = '';
    state.filterSubject = '';
    state.allClasses = [];
    state.studentClassHistory = {};

    // Reset single uploads
    for (let sem = 1; sem <= 6; sem++) {
        const fi = $(`#file-s-${sem}`);
        if (fi) fi.value = '';
        const card = $(`.upload-card[data-semester="${sem}"]`);
        if (card) card.classList.remove('has-file');
        const st = $(`#status-s-${sem}`);
        if (st) { st.textContent = ''; st.classList.remove('success'); }
        const fn = $(`#fname-s-${sem}`);
        if (fn) fn.textContent = 'Belum ada file';
    }

    // Rebuild multi grid
    setupMultiGrid();

    // Hide sections
    DOM.configSection.classList.add('hidden');
    DOM.actionBar.classList.add('hidden');
    DOM.resultSection.classList.add('hidden');
    DOM.classHistorySection.classList.add('hidden');

    DOM.searchInput.value = '';
    DOM.filterSubject.innerHTML = '<option value="">Semua Mapel</option>';

    showToast('Semua data direset.', 'info');
}

// ============================================
// Utilities
// ============================================
function normalize(str) {
    return str.trim().toLowerCase().replace(/\s+/g, ' ');
}

function capitalizeWords(str) {
    return str.replace(/\b\w/g, c => c.toUpperCase());
}

function escapeHtml(text) {
    const d = document.createElement('div');
    d.textContent = text;
    return d.innerHTML;
}

function debounce(fn, delay) {
    let t;
    return (...args) => { clearTimeout(t); t = setTimeout(() => fn(...args), delay); };
}

function showLoading(show, text) {
    DOM.loadingOverlay.classList.toggle('hidden', !show);
    if (text) DOM.loadingText.textContent = text;
}

function animateCounter(el, target) {
    const dur = 600, start = parseInt(el.textContent) || 0, diff = target - start;
    const t0 = performance.now();
    function step(t) {
        const p = Math.min((t - t0) / dur, 1);
        el.textContent = Math.round(start + diff * (1 - Math.pow(1 - p, 3)));
        if (p < 1) requestAnimationFrame(step);
    }
    requestAnimationFrame(step);
}

function showToast(message, type = 'info') {
    const icons = {
        success: `<svg class="toast-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>`,
        error: `<svg class="toast-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><line x1="15" y1="9" x2="9" y2="15"/><line x1="9" y1="9" x2="15" y2="15"/></svg>`,
        info: `<svg class="toast-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><line x1="12" y1="16" x2="12" y2="12"/><line x1="12" y1="8" x2="12.01" y2="8"/></svg>`,
    };
    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    toast.innerHTML = `${icons[type] || icons.info}<span>${message}</span>`;
    DOM.toastContainer.appendChild(toast);
    setTimeout(() => { toast.classList.add('removing'); setTimeout(() => toast.remove(), 300); }, 4000);
}

// ============================================
// Boot
// ============================================
document.addEventListener('DOMContentLoaded', init);
