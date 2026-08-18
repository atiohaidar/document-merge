/**
 * Documents Merge - UI Controller (Retro Full-Page Web App Edition)
 * Supports Microsoft Word (.docx) and PowerPoint (.pptx) Mail Merge.
 * 100% Client-Side • Purely Functional • Zero Decorative Clutter
 */

document.addEventListener('DOMContentLoaded', () => {
    // App State
    const state = {
        templateBuffer: null,
        templateName: '',
        docType: 'docx', // 'docx' or 'pptx'
        dataRows: [],
        dataHeaders: [],
        dataName: '',
        placeholders: [],
        columnMapping: {},
        outputFormat: 'individual', // 'individual' or 'merged'
        isProcessing: false
    };

    // DOM Elements - Status Bar
    const statusPaneMain = document.getElementById('status-pane-main');
    const statusPaneType = document.getElementById('status-pane-type');
    const statusPaneRows = document.getElementById('status-pane-rows');
    const statusPaneEngine = document.getElementById('status-pane-engine');

    // DOM Elements - Dropzones & Inputs
    const dropzoneTemplate = document.getElementById('dropzone-template');
    const inputTemplate = document.getElementById('input-template');
    const badgeTemplate = document.getElementById('badge-template');
    const templateFileName = document.getElementById('template-file-name');
    const templateMeta = document.getElementById('template-meta');
    const btnRemoveTemplate = document.getElementById('btn-remove-template');

    const dropzoneData = document.getElementById('dropzone-data');
    const inputData = document.getElementById('input-data');
    const badgeData = document.getElementById('badge-data');
    const dataFileName = document.getElementById('data-file-name');
    const dataMeta = document.getElementById('data-meta');
    const btnRemoveData = document.getElementById('btn-remove-data');

    // Dataset Tab & Paste Elements
    const tabBtnFile = document.getElementById('tab-btn-file');
    const tabBtnPaste = document.getElementById('tab-btn-paste');
    const paneFile = document.getElementById('pane-file');
    const panePaste = document.getElementById('pane-paste');
    const pasteTextarea = document.getElementById('paste-textarea');
    const btnApplyPaste = document.getElementById('btn-apply-paste');
    const btnSamplePaste = document.getElementById('btn-sample-paste');
    const btnClearPaste = document.getElementById('btn-clear-paste');
    const pasteStatusBadge = document.getElementById('paste-status-badge');

    // Sample Load & Theme Buttons
    const btnLoadSampleWord = document.getElementById('btn-load-sample-word');
    const btnLoadSamplePpt = document.getElementById('btn-load-sample-ppt');
    const btnThemeToggle = document.getElementById('btn-theme-toggle');
    const themeToggleLabel = document.getElementById('theme-toggle-label');

    // Sections
    const mappingSection = document.getElementById('mapping-section');
    const mappingGrid = document.getElementById('mapping-grid');
    const previewSection = document.getElementById('preview-section');
    const previewTableHead = document.getElementById('preview-table-head');
    const previewTableBody = document.getElementById('preview-table-body');
    const previewCountBadge = document.getElementById('preview-count-badge');

    const optionsSection = document.getElementById('options-section');
    const inputFilenamePattern = document.getElementById('input-filename-pattern');
    const filenameGroup = document.getElementById('filename-group');
    const optIndividual = document.getElementById('opt-individual');
    const optMerged = document.getElementById('opt-merged');
    const mergedTitleText = document.getElementById('merged-title-text');
    const mergedDescText = document.getElementById('merged-desc-text');
    const individualTitleText = document.getElementById('individual-title-text');

    const actionSection = document.getElementById('action-section');
    const btnGenerate = document.getElementById('btn-generate');
    const btnGenerateText = document.getElementById('btn-generate-text');
    const progressCard = document.getElementById('progress-card');
    const progressBar = document.getElementById('progress-bar');
    const progressPercent = document.getElementById('progress-percent');
    const progressStatus = document.getElementById('progress-status');
    const progressDetails = document.getElementById('progress-details');

    const alertContainer = document.getElementById('alert-container');

    // ==========================================
    // Status Bar Synchronizer
    // ==========================================
    function updateStatusBar() {
        if (!statusPaneMain) return;

        if (state.isProcessing) {
            statusPaneMain.textContent = 'Processing mail merge batch...';
        } else if (state.templateBuffer && state.dataRows.length > 0) {
            statusPaneMain.textContent = `Ready to merge: ${state.dataRows.length} documents`;
        } else if (state.templateBuffer) {
            statusPaneMain.textContent = 'Template loaded. Awaiting dataset...';
        } else if (state.dataRows.length > 0) {
            statusPaneMain.textContent = 'Dataset loaded. Awaiting template...';
        } else {
            statusPaneMain.textContent = 'Ready';
        }

        if (statusPaneType) {
            if (state.templateBuffer) {
                statusPaneType.textContent = state.docType === 'docx' ? 'Format: Word (.docx)' : 'Format: PPT (.pptx)';
            } else {
                statusPaneType.textContent = 'Format: None';
            }
        }

        if (statusPaneRows) {
            statusPaneRows.textContent = `Rows: ${state.dataRows.length}`;
        }
    }

    // ==========================================
    // Theme Management (Light Mode Default)
    // ==========================================
    function initTheme() {
        const savedTheme = localStorage.getItem('documerge_theme') || 'light';
        document.documentElement.setAttribute('data-theme', savedTheme);
        updateThemeButtonLabel(savedTheme);
    }

    function updateThemeButtonLabel(theme) {
        if (themeToggleLabel) {
            themeToggleLabel.textContent = theme === 'dark' ? 'Theme: Dark [Active]' : 'Theme: Light';
        }
    }

    if (btnThemeToggle) {
        btnThemeToggle.addEventListener('click', () => {
            const currentTheme = document.documentElement.getAttribute('data-theme') || 'light';
            const newTheme = currentTheme === 'light' ? 'dark' : 'light';
            document.documentElement.setAttribute('data-theme', newTheme);
            localStorage.setItem('documerge_theme', newTheme);
            updateThemeButtonLabel(newTheme);
            showAlert(`Theme diubah ke: ${newTheme === 'dark' ? 'Mode Gelap' : 'Mode Terang (Classic Light)'}`, 'info');
        });
    }

    initTheme();
    updateStatusBar();

    // ==========================================
    // Toast / Alert Notification Helper
    // ==========================================
    function showAlert(message, type = 'info', duration = 4000) {
        if (!alertContainer) return;
        const alert = document.createElement('div');
        alert.className = `alert alert-${type}`;

        const iconSvg = type === 'success'
            ? `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><polyline points="20 6 9 17 4 12"></polyline></svg>`
            : type === 'error'
                ? `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>`
                : `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="16" x2="12" y2="12"></line><line x1="12" y1="8" x2="12.01" y2="8"></line></svg>`;

        alert.innerHTML = `
            <div class="alert-icon">${iconSvg}</div>
            <div class="alert-message">${message}</div>
        `;
        alertContainer.appendChild(alert);

        setTimeout(() => {
            alert.style.opacity = '0';
            alert.style.transform = 'translateY(-10px)';
            setTimeout(() => alert.remove(), 250);
        }, duration);
    }

    // ==========================================
    // Drag and Drop & File Input Setup
    // ==========================================
    function setupDropzone(dropzone, input, onFileSelect) {
        ['dragenter', 'dragover'].forEach(eventName => {
            dropzone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                dropzone.classList.add('drag-over');
            });
        });

        ['dragleave', 'drop'].forEach(eventName => {
            dropzone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                dropzone.classList.remove('drag-over');
            });
        });

        dropzone.addEventListener('drop', (e) => {
            const files = e.dataTransfer.files;
            if (files && files.length > 0) {
                onFileSelect(files[0]);
            }
        });

        dropzone.addEventListener('click', (e) => {
            if (e.target.closest('.btn-remove')) return;
            input.click();
        });

        input.addEventListener('change', (e) => {
            if (e.target.files && e.target.files.length > 0) {
                onFileSelect(e.target.files[0]);
            }
        });
    }

    setupDropzone(dropzoneTemplate, inputTemplate, handleTemplateFile);
    setupDropzone(dropzoneData, inputData, handleDataFile);

    // ==========================================
    // Template Processing (DOCX & PPTX)
    // ==========================================
    async function handleTemplateFile(file) {
        const fn = file.name.toLowerCase();
        if (!fn.endsWith('.docx') && !fn.endsWith('.pptx')) {
            showAlert('Format file harus berupa Microsoft Word (.docx) atau PowerPoint (.pptx)', 'error');
            return;
        }

        try {
            const buffer = await file.arrayBuffer();
            const res = await DocMerger.scanPlaceholders(buffer, file.name);

            state.templateBuffer = buffer;
            state.templateName = file.name;
            state.docType = res.docType;
            state.placeholders = res.placeholders;

            // Update UI Labels
            const isWord = res.docType === 'docx';
            const typeLabel = isWord ? 'Microsoft Word (.docx)' : 'PowerPoint (.pptx)';

            templateFileName.textContent = file.name;
            templateMeta.textContent = `${typeLabel} • ${(file.size / 1024).toFixed(1)} KB • ${res.placeholders.length} tags`;
            badgeTemplate.style.display = 'flex';
            dropzoneTemplate.querySelector('.dropzone-content').style.display = 'none';

            // Update options wording
            updateOutputLabels(isWord);

            showAlert(`Template ${typeLabel} berhasil dimuat: ${res.placeholders.length} tag terdeteksi!`, 'success');
            checkReadyState();
            updateStatusBar();
        } catch (err) {
            console.error(err);
            showAlert(`Gagal membaca file template: ${err.message}`, 'error');
        }
    }

    function updateOutputLabels(isWord) {
        const ext = isWord ? '.docx' : '.pptx';
        individualTitleText.textContent = `Individual ${isWord ? 'DOCX' : 'PPTX'} (ZIP Archive)`;
        mergedTitleText.textContent = `Single Merged Document (${ext})`;
        mergedDescText.textContent = isWord
            ? 'Satukan semua baris menjadi 1 berkas Word multi-halaman'
            : 'Satukan semua baris menjadi 1 file presentasi multi-slide';

        btnGenerateText.textContent = `Mulai Generate Dokumen (${isWord ? 'Word' : 'PowerPoint'})`;

        if (isWord) {
            inputFilenamePattern.value = 'Surat_<<NO>>_<<NAMA>>.docx';
        } else {
            inputFilenamePattern.value = 'Sertifikat_<<NO>>_<<NAMA>>.pptx';
        }
    }

    btnRemoveTemplate.addEventListener('click', (e) => {
        e.stopPropagation();
        state.templateBuffer = null;
        state.templateName = '';
        state.placeholders = [];
        inputTemplate.value = '';
        badgeTemplate.style.display = 'none';
        dropzoneTemplate.querySelector('.dropzone-content').style.display = 'flex';
        checkReadyState();
        updateStatusBar();
    });

    // ==========================================
    // Dataset Spreadsheet Processing
    // ==========================================
    async function handleDataFile(file) {
        const ext = file.name.split('.').pop().toLowerCase();
        if (!['xlsx', 'xls', 'csv'].includes(ext)) {
            showAlert('Format data harus berupa spreadsheet (.xlsx, .xls, .csv)', 'error');
            return;
        }

        try {
            const buffer = await file.arrayBuffer();
            const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];

            const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

            if (!jsonData || jsonData.length === 0) {
                showAlert('File spreadsheet tidak memiliki baris data.', 'error');
                return;
            }

            const headers = Object.keys(jsonData[0]);

            state.dataRows = jsonData;
            state.dataHeaders = headers;
            state.dataName = file.name;

            dataFileName.textContent = file.name;
            dataMeta.textContent = `${(file.size / 1024).toFixed(1)} KB • ${jsonData.length} baris data`;
            badgeData.style.display = 'flex';
            dropzoneData.querySelector('.dropzone-content').style.display = 'none';

            showAlert(`Dataset loaded: ${jsonData.length} baris data berhasil dimuat!`, 'success');
            checkReadyState();
            updateStatusBar();
        } catch (err) {
            console.error(err);
            showAlert(`Gagal membaca spreadsheet: ${err.message}`, 'error');
        }
    }

    btnRemoveData.addEventListener('click', (e) => {
        e.stopPropagation();
        state.dataRows = [];
        state.dataHeaders = [];
        state.dataName = '';
        inputData.value = '';
        badgeData.style.display = 'none';
        dropzoneData.querySelector('.dropzone-content').style.display = 'flex';
        checkReadyState();
        updateStatusBar();
    });

    // ==========================================
    // Dataset Tab Switching (File vs Paste)
    // ==========================================
    tabBtnFile.addEventListener('click', () => {
        tabBtnFile.classList.add('active');
        tabBtnPaste.classList.remove('active');
        paneFile.style.display = 'block';
        panePaste.style.display = 'none';
    });

    tabBtnPaste.addEventListener('click', () => {
        tabBtnPaste.classList.add('active');
        tabBtnFile.classList.remove('active');
        panePaste.style.display = 'block';
        paneFile.style.display = 'none';
        pasteTextarea.focus();
    });

    // ==========================================
    // Paste Table Parsing Logic
    // ==========================================
    function parsePastedTable(rawText) {
        if (!rawText || !rawText.trim()) {
            showAlert('Teks tabel kosong. Silakan paste data tabel terlebih dahulu.', 'error');
            return false;
        }

        const lines = rawText.trim().split(/\r?\n/).filter(line => line.trim().length > 0);
        if (lines.length < 2) {
            showAlert('Tabel harus memiliki minimal 1 baris header dan 1 baris data.', 'error');
            return false;
        }

        const headerLine = lines[0];
        let delimiter = '\t';
        const tabCount = (headerLine.match(/\t/g) || []).length;
        const commaCount = (headerLine.match(/,/g) || []).length;
        const semiCount = (headerLine.match(/;/g) || []).length;
        const pipeCount = (headerLine.match(/\|/g) || []).length;

        if (tabCount >= 1) delimiter = '\t';
        else if (commaCount > semiCount && commaCount > pipeCount) delimiter = ',';
        else if (semiCount > pipeCount) delimiter = ';';
        else if (pipeCount >= 1) delimiter = '|';

        const headers = headerLine.split(delimiter).map(h => h.trim().replace(/^["']|["']$/g, '')).filter(h => h.length > 0);
        if (headers.length === 0) {
            showAlert('Header kolom tidak valid.', 'error');
            return false;
        }

        const rows = [];
        for (let i = 1; i < lines.length; i++) {
            const line = lines[i];
            const cells = line.split(delimiter).map(c => c.trim().replace(/^["']|["']$/g, ''));
            const rowObj = {};
            headers.forEach((header, idx) => {
                rowObj[header] = cells[idx] !== undefined ? cells[idx] : '';
            });
            rows.push(rowObj);
        }

        if (rows.length === 0) {
            showAlert('Tidak ada baris data yang ditemukan.', 'error');
            return false;
        }

        state.dataRows = rows;
        state.dataHeaders = headers;
        state.dataName = 'Pasted Table Data';

        pasteStatusBadge.style.display = 'inline-flex';
        pasteStatusBadge.textContent = `✓ ${rows.length} baris termuat`;

        showAlert(`Tabel berhasil dimuat: ${rows.length} baris data terdeteksi.`, 'success');
        checkReadyState();
        updateStatusBar();
        return true;
    }

    btnApplyPaste.addEventListener('click', () => {
        parsePastedTable(pasteTextarea.value);
    });

    btnSamplePaste.addEventListener('click', () => {
        const sampleTsv = `NO\tNAMA\tJABATAN\tTANGGAL
001\tBudi Santoso\tLead Engineer\t2026-08-18
002\tSiti Rahmawati\tProduct Manager\t2026-08-18
003\tKevin Pratama\tGrowth Specialist\t2026-08-18
004\tDewi Lestari\tUI/UX Designer\t2026-08-18
005\tAhmad Fauzi\tSecurity Analyst\t2026-08-18`;
        pasteTextarea.value = sampleTsv;
        parsePastedTable(sampleTsv);
    });

    btnClearPaste.addEventListener('click', () => {
        pasteTextarea.value = '';
        pasteStatusBadge.style.display = 'none';
        state.dataRows = [];
        state.dataHeaders = [];
        state.dataName = '';
        checkReadyState();
        updateStatusBar();
        showAlert('Tabel data berhasil dibersihkan.', 'info');
    });

    pasteTextarea.addEventListener('paste', () => {
        setTimeout(() => {
            parsePastedTable(pasteTextarea.value);
        }, 100);
    });

    // ==========================================
    // Smart Auto-Mapping & State Check
    // ==========================================
    function normalizeTag(str) {
        return (str || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    }

    function checkReadyState() {
        const isReady = state.templateBuffer && state.dataRows.length > 0;

        if (isReady) {
            performAutoMapping();
            renderMappingSection();
            renderPreviewSection();
            mappingSection.style.display = 'block';
            previewSection.style.display = 'block';
            optionsSection.style.display = 'block';
            actionSection.style.display = 'block';
        } else {
            mappingSection.style.display = 'none';
            previewSection.style.display = 'none';
            optionsSection.style.display = 'none';
            actionSection.style.display = 'none';
        }
    }

    function performAutoMapping() {
        state.columnMapping = {};

        state.placeholders.forEach(tag => {
            const normTag = normalizeTag(tag);
            let matchedCol = state.dataHeaders.find(h => normalizeTag(h) === normTag);
            if (!matchedCol) {
                matchedCol = state.dataHeaders.find(h => normalizeTag(h).includes(normTag) || normTag.includes(normalizeTag(h)));
            }
            state.columnMapping[tag] = matchedCol || state.dataHeaders[0] || '';
        });
    }

    function renderMappingSection() {
        mappingGrid.innerHTML = '';

        if (state.placeholders.length === 0) {
            mappingGrid.innerHTML = `
                <div style="grid-column: 1/-1; padding: 6px; font-size: 12px; color: var(--text-muted);">
                    Tidak ada tag placeholder terdeteksi di dokumen (misal <code>&lt;&lt;NAMA&gt;&gt;</code> atau <code>{{NAMA}}</code>).
                </div>
            `;
            return;
        }

        state.placeholders.forEach(tag => {
            const card = document.createElement('div');
            card.className = 'mapping-card';

            const optionsHtml = state.dataHeaders.map(header => {
                const isSelected = state.columnMapping[tag] === header ? 'selected' : '';
                return `<option value="${escapeHtml(header)}" ${isSelected}>${escapeHtml(header)}</option>`;
            }).join('');

            card.innerHTML = `
                <span class="mapping-tag-name">&lt;&lt;${escapeHtml(tag)}&gt;&gt;</span>
                <span class="mapping-arrow">→</span>
                <select class="form-select mapping-select" data-tag="${escapeHtml(tag)}">
                    <option value="">-- Abaikan --</option>
                    ${optionsHtml}
                </select>
            `;

            mappingGrid.appendChild(card);
        });

        mappingGrid.querySelectorAll('.mapping-select').forEach(select => {
            select.addEventListener('change', (e) => {
                const tag = e.target.getAttribute('data-tag');
                state.columnMapping[tag] = e.target.value;
                renderPreviewSection();
            });
        });
    }

    function renderPreviewSection() {
        previewTableHead.innerHTML = '';
        previewTableBody.innerHTML = '';

        const sampleRows = state.dataRows.slice(0, 5);
        previewCountBadge.textContent = `(${state.dataRows.length} total baris)`;

        const headTr = document.createElement('tr');
        headTr.innerHTML = '<th>#</th>' + state.dataHeaders.map(h => `<th>${escapeHtml(h)}</th>`).join('');
        previewTableHead.appendChild(headTr);

        sampleRows.forEach((row, idx) => {
            const tr = document.createElement('tr');
            const colsHtml = state.dataHeaders.map(h => {
                let val = row[h];
                if (val instanceof Date) val = val.toISOString().split('T')[0];
                return `<td>${escapeHtml(String(val !== undefined ? val : ''))}</td>`;
            }).join('');

            tr.innerHTML = `<td><strong>${idx + 1}</strong></td>${colsHtml}`;
            previewTableBody.appendChild(tr);
        });
    }

    // ==========================================
    // Options & Output Format Toggle
    // ==========================================
    optIndividual.addEventListener('change', () => {
        if (optIndividual.checked) {
            state.outputFormat = 'individual';
            filenameGroup.style.display = 'block';
        }
    });

    optMerged.addEventListener('change', () => {
        if (optMerged.checked) {
            state.outputFormat = 'merged';
            filenameGroup.style.display = 'none';
        }
    });

    // ==========================================
    // 1-Click Load Sample Demo (Word vs PPT)
    // ==========================================
    async function loadSampleDemo(type = 'docx') {
        const isWord = type === 'docx';
        const targetBtn = isWord ? btnLoadSampleWord : btnLoadSamplePpt;
        targetBtn.disabled = true;

        try {
            let templateBuffer, xlsxBuffer;
            const b64toBuffer = (b64) => {
                const binStr = window.atob(b64);
                const len = binStr.length;
                const bytes = new Uint8Array(len);
                for (let i = 0; i < len; i++) {
                    bytes[i] = binStr.charCodeAt(i);
                }
                return bytes.buffer;
            };

            if (window.EMBEDDED_SAMPLE_DATA) {
                templateBuffer = isWord
                    ? b64toBuffer(window.EMBEDDED_SAMPLE_DATA.docxBase64)
                    : b64toBuffer(window.EMBEDDED_SAMPLE_DATA.pptxBase64);
                xlsxBuffer = b64toBuffer(window.EMBEDDED_SAMPLE_DATA.xlsxBase64);
            } else {
                const sampleFile = isWord ? 'sample/sample_template.docx' : 'sample/sample_template.pptx';
                const [resDoc, resData] = await Promise.all([
                    fetch(sampleFile),
                    fetch('sample/sample_data.xlsx')
                ]);
                templateBuffer = await resDoc.arrayBuffer();
                xlsxBuffer = await resData.arrayBuffer();
            }

            const fileName = isWord ? 'sample_template.docx' : 'sample_template.pptx';
            const res = await DocMerger.scanPlaceholders(templateBuffer, fileName);

            state.templateBuffer = templateBuffer;
            state.templateName = fileName;
            state.docType = isWord ? 'docx' : 'pptx';
            state.placeholders = res.placeholders;

            templateFileName.textContent = fileName;
            templateMeta.textContent = `Demo ${isWord ? 'Word' : 'PowerPoint'} • ${res.placeholders.length} tags detected`;
            badgeTemplate.style.display = 'flex';
            dropzoneTemplate.querySelector('.dropzone-content').style.display = 'none';

            updateOutputLabels(isWord);

            // Process Data
            const workbook = XLSX.read(xlsxBuffer, { type: 'array', cellDates: true });
            const worksheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

            state.dataRows = jsonData;
            state.dataHeaders = Object.keys(jsonData[0]);
            state.dataName = 'sample_data.xlsx';

            dataFileName.textContent = 'sample_data.xlsx';
            dataMeta.textContent = `Demo Dataset • ${jsonData.length} baris data`;
            badgeData.style.display = 'flex';
            dropzoneData.querySelector('.dropzone-content').style.display = 'none';

            checkReadyState();
            updateStatusBar();
            showAlert(`Demo Sample ${isWord ? 'Word' : 'PowerPoint'} berhasil dimuat! Siap digenerate.`, 'success');
        } catch (err) {
            console.error('Error loading sample data:', err);
            showAlert(`Gagal memuat demo sample: ${err.message}`, 'error');
        } finally {
            targetBtn.disabled = false;
        }
    }

    if (btnLoadSampleWord) {
        btnLoadSampleWord.addEventListener('click', () => loadSampleDemo('docx'));
    }
    if (btnLoadSamplePpt) {
        btnLoadSamplePpt.addEventListener('click', () => loadSampleDemo('pptx'));
    }

    // ==========================================
    // Batch Generation & Instant Download
    // ==========================================
    btnGenerate.addEventListener('click', async () => {
        if (!state.templateBuffer || state.dataRows.length === 0) {
            showAlert('Mohon upload template dokumen (Word/PPT) dan dataset terlebih dahulu.', 'error');
            return;
        }

        state.isProcessing = true;
        btnGenerate.disabled = true;
        progressCard.style.display = 'block';
        progressBar.style.width = '0%';
        progressPercent.textContent = '0%';
        progressStatus.textContent = 'Memulai proses mail merge...';
        progressDetails.textContent = 'Menyiapkan berkas dokumen...';
        updateStatusBar();

        const startTime = performance.now();
        const isWord = state.docType === 'docx';

        try {
            let result;

            if (state.outputFormat === 'individual') {
                const defExt = isWord ? '.docx' : '.pptx';
                const pattern = inputFilenamePattern.value.trim() || `Dokumen_<<NO>>_<<NAMA>>${defExt}`;
                result = await DocMerger.generateIndividualZip(
                    state.templateBuffer,
                    state.docType,
                    state.dataRows,
                    state.columnMapping,
                    pattern,
                    (current, total, currentFile) => {
                        const pct = Math.round((current / total) * 100);
                        progressBar.style.width = `${pct}%`;
                        progressPercent.textContent = `${pct}%`;
                        progressStatus.textContent = `Memproses dokumen ${current} dari ${total}...`;
                        progressDetails.textContent = currentFile;
                    }
                );
            } else {
                if (isWord) {
                    result = await DocMerger.generateMergedDocx(
                        state.templateBuffer,
                        state.dataRows,
                        state.columnMapping,
                        (current, total, msg) => {
                            const pct = Math.round((current / total) * 100);
                            progressBar.style.width = `${pct}%`;
                            progressPercent.textContent = `${pct}%`;
                            progressStatus.textContent = `Menggabungkan surat ${current} dari ${total}...`;
                            progressDetails.textContent = msg;
                        }
                    );
                } else {
                    result = await DocMerger.generateMergedPresentation(
                        state.templateBuffer,
                        state.dataRows,
                        state.columnMapping,
                        (current, total, msg) => {
                            const pct = Math.round((current / total) * 100);
                            progressBar.style.width = `${pct}%`;
                            progressPercent.textContent = `${pct}%`;
                            progressStatus.textContent = `Menggabungkan slide ${current} dari ${total}...`;
                            progressDetails.textContent = msg;
                        }
                    );
                }
            }

            const elapsedSec = ((performance.now() - startTime) / 1000).toFixed(2);
            progressBar.style.width = '100%';
            progressPercent.textContent = '100%';
            progressStatus.textContent = 'Selesai! Mengunduh berkas...';
            progressDetails.textContent = `Total waktu: ${elapsedSec} detik.`;

            // Trigger Download
            if (typeof saveAs !== 'undefined') {
                saveAs(result.blob, result.filename);
            } else {
                const url = URL.createObjectURL(result.blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = result.filename;
                document.body.appendChild(a);
                a.click();
                setTimeout(() => {
                    document.body.removeChild(a);
                    URL.revokeObjectURL(url);
                }, 1000);
            }

            showAlert(`Berhasil! Dokumen (${isWord ? 'Word' : 'PowerPoint'}) berhasil digenerate dalam ${elapsedSec}s.`, 'success');
        } catch (err) {
            console.error('Generation failed:', err);
            showAlert(`Gagal menghasilkan dokumen: ${err.message}`, 'error');
            progressStatus.textContent = 'Terjadi kesalahan saat pemrosesan.';
        } finally {
            state.isProcessing = false;
            btnGenerate.disabled = false;
            updateStatusBar();
        }
    });

    // Helper
    function escapeHtml(str) {
        if (str === null || str === undefined) return '';
        return String(str)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#039;');
    }
});
