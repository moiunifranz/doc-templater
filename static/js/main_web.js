document.addEventListener('DOMContentLoaded', () => {
    // === ELEMENTS ===
    const coverInput = document.getElementById('coverInput');
    const coverUploadBtn = document.getElementById('coverUploadBtn');
    const coverRemoveBtn = document.getElementById('coverRemoveBtn');
    const coverThumb = document.getElementById('coverThumb');
    const coverRow = document.getElementById('coverRow');

    const headerInput = document.getElementById('headerInput');
    const headerUploadBtn = document.getElementById('headerUploadBtn');
    const headerRemoveBtn = document.getElementById('headerRemoveBtn');
    const headerThumb = document.getElementById('headerThumb');
    const headerRow = document.getElementById('headerRow');

    const footerInput = document.getElementById('footerInput');
    const footerUploadBtn = document.getElementById('footerUploadBtn');
    const footerRemoveBtn = document.getElementById('footerRemoveBtn');
    const footerThumb = document.getElementById('footerThumb');
    const footerRow = document.getElementById('footerRow');

    const backpageInput = document.getElementById('backpageInput');
    const backpageUploadBtn = document.getElementById('backpageUploadBtn');
    const backpageRemoveBtn = document.getElementById('backpageRemoveBtn');
    const backpageThumb = document.getElementById('backpageThumb');
    const backpageRow = document.getElementById('backpageRow');

    // Horizontal image elements
    const pillVertical = document.getElementById('pillVertical');
    const pillHorizontal = document.getElementById('pillHorizontal');
    const verticalImagesList = document.getElementById('verticalImagesList');
    const horizontalImagesList = document.getElementById('horizontalImagesList');

    const coverLandInput = document.getElementById('coverLandInput');
    const coverLandUploadBtn = document.getElementById('coverLandUploadBtn');
    const coverLandRemoveBtn = document.getElementById('coverLandRemoveBtn');
    const coverLandThumb = document.getElementById('coverLandThumb');
    const coverLandRow = document.getElementById('coverLandRow');

    const headerLandInput = document.getElementById('headerLandInput');
    const headerLandUploadBtn = document.getElementById('headerLandUploadBtn');
    const headerLandRemoveBtn = document.getElementById('headerLandRemoveBtn');
    const headerLandThumb = document.getElementById('headerLandThumb');
    const headerLandRow = document.getElementById('headerLandRow');

    const footerLandInput = document.getElementById('footerLandInput');
    const footerLandUploadBtn = document.getElementById('footerLandUploadBtn');
    const footerLandRemoveBtn = document.getElementById('footerLandRemoveBtn');
    const footerLandThumb = document.getElementById('footerLandThumb');
    const footerLandRow = document.getElementById('footerLandRow');

    const backpageLandInput = document.getElementById('backpageLandInput');
    const backpageLandUploadBtn = document.getElementById('backpageLandUploadBtn');
    const backpageLandRemoveBtn = document.getElementById('backpageLandRemoveBtn');
    const backpageLandThumb = document.getElementById('backpageLandThumb');
    const backpageLandRow = document.getElementById('backpageLandRow');

    // Orientation Controls
    const autoOrientation = document.getElementById('autoOrientation');
    const manualOrientationPanel = document.getElementById('manualOrientationPanel');
    const forcePortrait = document.getElementById('forcePortrait');
    const forceLandscape = document.getElementById('forceLandscape');

    const mainDropZone = document.getElementById('mainDropZone');
    const docInput = document.getElementById('docInput');
    const processBtn = document.getElementById('processBtn');

    // Production Queue
    const productionQueue = document.getElementById('productionQueue');
    const queueList = document.getElementById('queueList');
    const queueCount = document.getElementById('queueCount');
    const clearQueueBtn = document.getElementById('clearQueueBtn');
    const addMoreBtn = document.getElementById('addMoreBtn');

    // Console (Static Panel)
    const consoleLogs = document.getElementById('consoleLogs');

    // === STATE ===
    let selectedFiles = new Map();
    let paperSize = 'letter';
    let exportFormat = 'docx';

    // === TESSERACT DETECTION ===
    function checkTesseract() {
        const statusEl = document.getElementById('tesseractStatus');
        const dotEl = document.getElementById('tessDot');
        const labelEl = document.getElementById('tessLabel');
        if (!statusEl) return;
        statusEl.style.display = 'flex';
        dotEl.className = 'tess-dot fail';
        labelEl.textContent = 'OCR no disponible en versión Web (solo versión local)';
    }

    // Show/hide indicator based on OCR toggle
    const ocrToggle = document.getElementById('cfgOcrTables');
    if (ocrToggle) {
        ocrToggle.addEventListener('change', () => {
            if (ocrToggle.checked) checkTesseract();
            else {
                const st = document.getElementById('tesseractStatus');
                if (st) st.style.display = 'none';
            }
        });
    }

    // === DEBUG CONSOLE ===
    const debugToggle = document.getElementById('debugConsoleToggle');
    const debugBody = document.getElementById('debugConsoleBody');
    const debugLog = document.getElementById('debugLog');
    const debugChevron = document.getElementById('debugChevron');
    const refreshDebugBtn = document.getElementById('refreshDebugBtn');

    function loadDebugInfo() {
        if (!debugLog) return;
        const slots = Object.keys(webAssets);
        let out = '=== EDTECH DOC TEMPLATER DEBUG (WEB) ===\n';
        out += '> Modo: Web Autónoma (GitHub Pages / Navegador)\n';
        out += `> URL: ${window.location.href}\n`;
        out += `> Navegador: ${navigator.userAgent}\n`;
        out += `> Privacidad: Procesamiento 100% local en el navegador (sin servidor)\n`;
        out += `> JSZip: ${typeof JSZip !== 'undefined' ? 'Disponible' : 'No cargado'}\n`;
        out += `> Pyodide: ${window.pyodide ? 'Inicializado (' + (window.pyodide.version || 'OK') + ')' : 'En espera (se carga al procesar)'}\n`;
        out += `> OCR Tablas: No disponible en navegador (limitación de WebAssembly)\n`;
        out += `> Recursos activos en memoria (${slots.length}):\n`;
        if (slots.length === 0) {
            out += '  (ninguno cargado todavía)\n';
        } else {
            slots.forEach(k => {
                const m = currentAssetsMeta[k] || {};
                const dim = m.width ? `${m.width}x${m.height}px` : 'vector';
                const trim = (m.trimmed_height && m.trimmed_height !== m.height) ? ` -> útil ${m.trimmed_width}x${m.trimmed_height}px` : '';
                out += `  - ${k}: ${m.original_name || m.filename || k} (${dim}${trim}, v=${m.version || 'n/a'})\n`;
            });
        }
        out += '========================================\n';
        debugLog.textContent = out;
        debugLog.scrollTop = debugLog.scrollHeight;
    }

    if (debugToggle && debugBody) {
        debugToggle.addEventListener('click', () => {
            const isHidden = debugBody.style.display === 'none';
            debugBody.style.display = isHidden ? 'block' : 'none';
            if (debugChevron) debugChevron.style.transform = isHidden ? 'rotate(180deg)' : '';
            if (isHidden && debugLog && !debugLog.textContent.trim()) loadDebugInfo();
        });
    }
    if (refreshDebugBtn) refreshDebugBtn.addEventListener('click', loadDebugInfo);
    const copyDebugBtn = document.getElementById('copyDebugBtn');
    if (copyDebugBtn) copyDebugBtn.addEventListener('click', () => {
        if (debugLog && debugLog.textContent) {
            navigator.clipboard.writeText(debugLog.textContent).then(() => {
                copyDebugBtn.innerHTML = '<i class="fa-solid fa-check"></i> Copiado';
                setTimeout(() => { copyDebugBtn.innerHTML = '<i class="fa-solid fa-copy"></i> Copiar'; }, 2000);
            }).catch(() => {
                // Fallback for pywebview where clipboard API might not work
                const ta = document.createElement('textarea');
                ta.value = debugLog.textContent;
                document.body.appendChild(ta);
                ta.select();
                document.execCommand('copy');
                document.body.removeChild(ta);
                copyDebugBtn.innerHTML = '<i class="fa-solid fa-check"></i> Copiado';
                setTimeout(() => { copyDebugBtn.innerHTML = '<i class="fa-solid fa-copy"></i> Copiar'; }, 2000);
            });
        }
    });

    // Show/hide Índice tab based on TOC toggle
    const tocToggle = document.getElementById('cfgToc');
    const tabTocBtn = document.getElementById('tabTocBtn');
    if (tocToggle && tabTocBtn) {
        tocToggle.addEventListener('change', () => {
            tabTocBtn.disabled = !tocToggle.checked;
            if (!tocToggle.checked) {
                // If the TOC tab is currently active, switch to General
                if (tabTocBtn.classList.contains('active')) {
                    tabTocBtn.classList.remove('active');
                    document.getElementById('tab-toc').classList.add('hidden-tab');
                    document.querySelector('[data-tab="tab-general"]').classList.add('active');
                    document.getElementById('tab-general').classList.remove('hidden-tab');
                }
            }
        });
    }

    // === PAGE IDENTITY ===
    const brandSub = document.querySelector('.brand-sub');
    if (brandSub) {
        brandSub.textContent = 'DOC templater';
    }

    // Config Button Logic
    const sidebarConfigBtn = document.getElementById('openConfigBtnSidebar');
    if (sidebarConfigBtn) {
        sidebarConfigBtn.addEventListener('click', () => {
            if (configModal) configModal.classList.add('active');
        });
    }

    // === FOLDER PICKER ===
    const selectFolderBtn = document.getElementById('selectFolderBtn');
    const outputFolderDisplay = document.getElementById('outputFolderDisplay');
    const outputFolderValue = document.getElementById('outputFolderValue');
    if (selectFolderBtn) {
        selectFolderBtn.addEventListener('click', async () => {
            // Try pywebview native dialog first
            if (window.pywebview && window.pywebview.api && window.pywebview.api.select_folder) {
                try {
                    const folder = await window.pywebview.api.select_folder();
                    if (folder) {
                        outputFolderDisplay.value = folder;
                        outputFolderValue.value = folder;
                        log(`Carpeta seleccionada: ${folder}`, 'success');
                    }
                } catch (e) {
                    log('Error al seleccionar carpeta: ' + e.message, 'error');
                }
            } else {
                // Dev mode fallback: prompt
                const folder = prompt('Ingresa la ruta completa de la carpeta de salida:', outputFolderValue.value || '');
                if (folder && folder.trim()) {
                    outputFolderDisplay.value = folder.trim();
                    outputFolderValue.value = folder.trim();
                    log(`Carpeta de salida: ${folder.trim()}`, 'info');
                }
            }
        });
    }

    // === PREFIX / SUFFIX & FILENAME PREVIEW ===
    const filePrefixInput = document.getElementById('filePrefix');
    const fileSuffixInput = document.getElementById('fileSuffix');
    const namePreviewText = document.getElementById('namePreviewText');

    function updateNamePreview() {
        const prefix = filePrefixInput ? filePrefixInput.value : '';
        const suffix = fileSuffixInput ? fileSuffixInput.value : '';
        const ext = '.docx';
        const bothSuffix = (exportFormat === 'both') ? ' (.docx + .pdf)' : '';
        const preview = `${prefix}documento${suffix}${ext}${bothSuffix}`;
        if (namePreviewText) namePreviewText.textContent = preview;
    }

    if (filePrefixInput) filePrefixInput.addEventListener('input', updateNamePreview);
    if (fileSuffixInput) fileSuffixInput.addEventListener('input', updateNamePreview);
    updateNamePreview();

    // === FORMAT SELECTOR ===
    document.querySelectorAll('.format-btn').forEach(btn => {
        btn.addEventListener('click', () => {
            document.querySelectorAll('.format-btn').forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            exportFormat = btn.getAttribute('data-format');
            updateNamePreview();
        });
    });

    // === IMAGE ORIENTATION TABS (SIDEBAR) ===
    if (pillVertical && pillHorizontal) {
        pillVertical.addEventListener('click', () => {
            pillVertical.classList.add('active');
            pillHorizontal.classList.remove('active');
            pillVertical.style.background = 'var(--primary, #5b8fff)';
            pillVertical.style.color = '#fff';
            pillHorizontal.style.background = 'transparent';
            pillHorizontal.style.color = 'var(--text-muted, #888)';
            if (verticalImagesList) verticalImagesList.style.display = 'flex';
            if (horizontalImagesList) horizontalImagesList.style.display = 'none';
            updateMarginsPreview();
        });

        pillHorizontal.addEventListener('click', () => {
            pillHorizontal.classList.add('active');
            pillVertical.classList.remove('active');
            pillHorizontal.style.background = 'var(--primary, #5b8fff)';
            pillHorizontal.style.color = '#fff';
            pillVertical.style.background = 'transparent';
            pillVertical.style.color = 'var(--text-muted, #888)';
            if (horizontalImagesList) horizontalImagesList.style.display = 'flex';
            if (verticalImagesList) verticalImagesList.style.display = 'none';
            updateMarginsPreview();
        });
    }

    // === ORIENTATION MODE CONTROLS ===
    if (autoOrientation) {
        autoOrientation.addEventListener('change', () => {
            if (manualOrientationPanel) {
                manualOrientationPanel.style.display = autoOrientation.checked ? 'none' : 'block';
            }
        });
    }

    // === UNIFIED IMAGE SLOTS MANAGEMENT ===
    let currentAssetsMeta = {};

    const imageSlots = {
        'cover': {
            slot: 'cover',
            row: document.getElementById('coverRow'),
            thumb: document.getElementById('coverThumb'),
            metaEl: document.getElementById('coverMeta'),
            input: document.getElementById('coverInput'),
            uploadBtn: document.getElementById('coverUploadBtn'),
            removeBtn: document.getElementById('coverRemoveBtn'),
            endpoint: '/upload_cover',
            fieldName: 'coverUtils',
            isLandscape: false,
            label: 'Portada'
        },
        'header': {
            slot: 'header',
            row: document.getElementById('headerRow'),
            thumb: document.getElementById('headerThumb'),
            metaEl: document.getElementById('headerMeta'),
            input: document.getElementById('headerInput'),
            uploadBtn: document.getElementById('headerUploadBtn'),
            removeBtn: document.getElementById('headerRemoveBtn'),
            endpoint: '/upload_header',
            fieldName: 'headerUtils',
            isLandscape: false,
            label: 'Encabezado'
        },
        'footer': {
            slot: 'footer',
            row: document.getElementById('footerRow'),
            thumb: document.getElementById('footerThumb'),
            metaEl: document.getElementById('footerMeta'),
            input: document.getElementById('footerInput'),
            uploadBtn: document.getElementById('footerUploadBtn'),
            removeBtn: document.getElementById('footerRemoveBtn'),
            endpoint: '/upload_footer',
            fieldName: 'footerUtils',
            isLandscape: false,
            label: 'Pie de Página'
        },
        'backpage': {
            slot: 'backpage',
            row: document.getElementById('backpageRow'),
            thumb: document.getElementById('backpageThumb'),
            metaEl: document.getElementById('backpageMeta'),
            input: document.getElementById('backpageInput'),
            uploadBtn: document.getElementById('backpageUploadBtn'),
            removeBtn: document.getElementById('backpageRemoveBtn'),
            endpoint: '/upload_backpage',
            fieldName: 'backpageUtils',
            isLandscape: false,
            label: 'Contraportada'
        },
        'cover_landscape': {
            slot: 'cover_landscape',
            row: document.getElementById('coverLandRow'),
            thumb: document.getElementById('coverLandThumb'),
            metaEl: document.getElementById('coverLandMeta'),
            input: document.getElementById('coverLandInput'),
            uploadBtn: document.getElementById('coverLandUploadBtn'),
            removeBtn: document.getElementById('coverLandRemoveBtn'),
            endpoint: '/upload_cover_landscape',
            fieldName: 'coverUtilsLandscape',
            isLandscape: true,
            label: 'Portada'
        },
        'header_landscape': {
            slot: 'header_landscape',
            row: document.getElementById('headerLandRow'),
            thumb: document.getElementById('headerLandThumb'),
            metaEl: document.getElementById('headerLandMeta'),
            input: document.getElementById('headerLandInput'),
            uploadBtn: document.getElementById('headerLandUploadBtn'),
            removeBtn: document.getElementById('headerLandRemoveBtn'),
            endpoint: '/upload_header_landscape',
            fieldName: 'headerUtilsLandscape',
            isLandscape: true,
            label: 'Encabezado'
        },
        'footer_landscape': {
            slot: 'footer_landscape',
            row: document.getElementById('footerLandRow'),
            thumb: document.getElementById('footerLandThumb'),
            metaEl: document.getElementById('footerLandMeta'),
            input: document.getElementById('footerLandInput'),
            uploadBtn: document.getElementById('footerLandUploadBtn'),
            removeBtn: document.getElementById('footerLandRemoveBtn'),
            endpoint: '/upload_footer_landscape',
            fieldName: 'footerUtilsLandscape',
            isLandscape: true,
            label: 'Pie de Página'
        },
        'backpage_landscape': {
            slot: 'backpage_landscape',
            row: document.getElementById('backpageLandRow'),
            thumb: document.getElementById('backpageLandThumb'),
            metaEl: document.getElementById('backpageLandMeta'),
            input: document.getElementById('backpageLandInput'),
            uploadBtn: document.getElementById('backpageLandUploadBtn'),
            removeBtn: document.getElementById('backpageLandRemoveBtn'),
            endpoint: '/upload_backpage_landscape',
            fieldName: 'backpageUtilsLandscape',
            isLandscape: true,
            label: 'Contraportada'
        }
    };

    function updateSlotMetaDisplay(slotKey) {
        const item = imageSlots[slotKey];
        if (!item || !item.metaEl) return;
        const meta = currentAssetsMeta[slotKey];
        if (!meta || !meta.width) {
            item.metaEl.style.display = 'none';
            return;
        }

        const isLand = item.isLandscape;
        const curPaper = (typeof paperSize !== 'undefined' && paperSize) ? paperSize : 'letter';
        const paperWidths = {
            'letter': isLand ? 27.94 : 21.59,
            'a4': isLand ? 29.7 : 21.0,
            'legal': isLand ? 35.56 : 21.59,
            'oficio': isLand ? 33.0 : 21.59
        };
        const pw = paperWidths[curPaper] || (isLand ? 27.94 : 21.59);
        const origPhysH = (pw * meta.height / meta.width).toFixed(2);
        const trimPhysH = (pw * (meta.trimmed_height || meta.height) / meta.width).toFixed(2);

        const fnameEl = item.metaEl.querySelector('.meta-fname');
        const dimsEl = item.metaEl.querySelector('.meta-dims');
        const physEl = item.metaEl.querySelector('.meta-phys');

        const displayName = meta.original_name || meta.filename || 'recurso.png';
        if (fnameEl) fnameEl.textContent = displayName;

        if (dimsEl) {
            let dimText = `${meta.width} × ${meta.height} px`;
            if (meta.trimmed_height && meta.trimmed_height !== meta.height) {
                dimText += ` (recorte útil: ${meta.trimmed_width} × ${meta.trimmed_height} px)`;
            }
            dimsEl.textContent = dimText;
        }

        if (physEl) {
            if (meta.trimmed_height && meta.trimmed_height !== meta.height) {
                physEl.textContent = `Altura física: ${trimPhysH} cm (antes de recorte: ${origPhysH} cm)`;
            } else {
                physEl.textContent = `Altura física: ${origPhysH} cm`;
            }
        }

        item.metaEl.style.display = 'block';

        // Update row tooltip
        if (item.row) {
            item.row.title = `${displayName}\n${meta.width} × ${meta.height} px\nAltura física: ${trimPhysH} cm (papel ${curPaper.toUpperCase()})`;
        }
    }

    function setImageSlot(slotKey, imagePath, meta) {
        const item = imageSlots[slotKey];
        if (!item || !item.row) return;

        if (meta) {
            currentAssetsMeta[slotKey] = meta;
        }

        const cleanPath = (imagePath || '').split('?')[0];
        const extSource = (meta && (meta.filename || meta.original_name)) || cleanPath;
        const ext = extSource.split('.').pop().toLowerCase();
        const isVector = ['emf', 'wmf'].includes(ext);

        if (isVector) {
            item.thumb.style.backgroundImage = 'none';
            item.thumb.style.background = 'var(--primary-light)';
            item.thumb.innerHTML = '<i class="fa-solid fa-vector-square" style="font-size:10px;color:var(--primary);line-height:28px;text-align:center;width:100%;display:block"></i>';
        } else {
            const isLocalObjectUrl = (imagePath || '').startsWith('blob:') || (imagePath || '').startsWith('data:');
            const vParam = meta && meta.version ? `&v=${meta.version}` : '';
            const cacheBuster = isLocalObjectUrl ? '' : (imagePath.includes('?') ? `&t=${Date.now()}${vParam}` : `?t=${Date.now()}${vParam}`);
            item.thumb.innerHTML = '';
            item.thumb.style.background = '';
            item.thumb.style.backgroundImage = `url("${imagePath}${cacheBuster}")`;
        }

        item.thumb.classList.add('has-image');
        item.row.classList.add('uploaded');
        if (item.uploadBtn) item.uploadBtn.style.display = 'none';
        if (item.removeBtn) item.removeBtn.style.display = 'flex';

        updateSlotMetaDisplay(slotKey);

        if (slotKey.includes('cover')) updateCoverPreview();
        if (slotKey.includes('header') || slotKey.includes('footer')) updateMarginsPreview();
    }

    function clearImageSlot(slotKey) {
        const item = imageSlots[slotKey];
        if (!item || !item.row) return;

        delete currentAssetsMeta[slotKey];

        item.thumb.style.backgroundImage = '';
        item.thumb.style.background = '';
        item.thumb.innerHTML = '';
        item.thumb.classList.remove('has-image');
        item.row.classList.remove('uploaded');
        if (item.uploadBtn) item.uploadBtn.style.display = 'flex';
        if (item.removeBtn) item.removeBtn.style.display = 'none';
        if (item.input) item.input.value = '';

        if (item.metaEl) {
            item.metaEl.style.display = 'none';
            const fnameEl = item.metaEl.querySelector('.meta-fname');
            const dimsEl = item.metaEl.querySelector('.meta-dims');
            const physEl = item.metaEl.querySelector('.meta-phys');
            if (fnameEl) fnameEl.textContent = '';
            if (dimsEl) dimsEl.textContent = '';
            if (physEl) physEl.textContent = '';
        }
        if (item.row) {
            item.row.title = `Clic para cargar o reemplazar ${item.label.toLowerCase()}${item.isLandscape ? ' horizontal' : ''}`;
        }

        if (slotKey.includes('cover')) updateCoverPreview();
        if (slotKey.includes('header') || slotKey.includes('footer')) updateMarginsPreview();
    }

    // === WEB ASSET STORE & BROWSER IMAGE ANALYZER (100% LOCAL) ===
    const webAssets = {}; // slotKey -> { bytes: Uint8Array, ext: '.png', filename: 'custom_header.png', original_name: '...', objectUrl: 'blob:...', meta: {...} }
    const WEB_SLOT_TO_BASE = {
        'cover': 'custom_cover',
        'header': 'custom_header',
        'footer': 'custom_footer',
        'backpage': 'custom_backpage',
        'cover_landscape': 'custom_cover_landscape',
        'header_landscape': 'custom_header_landscape',
        'footer_landscape': 'custom_footer_landscape',
        'backpage_landscape': 'custom_backpage_landscape'
    };

    function getMimeFromExt(ext) {
        const e = (ext || '').toLowerCase();
        const map = {
            '.png': 'image/png',
            '.jpg': 'image/jpeg',
            '.jpeg': 'image/jpeg',
            '.gif': 'image/gif',
            '.webp': 'image/webp',
            '.bmp': 'image/bmp',
            '.emf': 'image/x-emf',
            '.wmf': 'image/x-wmf'
        };
        return map[e] || 'application/octet-stream';
    }

    async function computeWebSha256(uint8) {
        try {
            if (window.crypto && window.crypto.subtle) {
                const hashBuf = await window.crypto.subtle.digest('SHA-256', uint8);
                return Array.from(new Uint8Array(hashBuf)).map(b => b.toString(16).padStart(2, '0')).join('');
            }
        } catch (e) {}
        // Deterministic FNV-1a fallback when crypto.subtle is unavailable (e.g. non-HTTPS IP)
        let h1 = 0x811c9dc5 >>> 0;
        let h2 = 0x01000193 >>> 0;
        for (let i = 0; i < uint8.length; i++) {
            h1 ^= uint8[i];
            h1 = Math.imul(h1, 0x01000193) >>> 0;
            h2 ^= uint8[uint8.length - 1 - i];
            h2 = Math.imul(h2, 0x85ebca6b) >>> 0;
        }
        return h1.toString(16).padStart(8, '0') + h2.toString(16).padStart(8, '0');
    }

    function measureRasterTrimInBrowser(objectUrl, role) {
        return new Promise((resolve) => {
            const img = new Image();
            img.onload = () => {
                const w = img.naturalWidth || img.width || 0;
                const h = img.naturalHeight || img.height || 0;
                if (!w || !h) {
                    resolve({ width: 0, height: 0, trimmed_width: 0, trimmed_height: 0 });
                    return;
                }
                let trimmedW = w;
                let trimmedH = h;
                if (role === 'header' || role === 'footer') {
                    try {
                        const canvas = document.createElement('canvas');
                        canvas.width = w;
                        canvas.height = h;
                        const ctx = canvas.getContext('2d', { willReadFrequently: true });
                        ctx.drawImage(img, 0, 0);
                        const data = ctx.getImageData(0, 0, w, h).data;

                        if (role === 'header') {
                            let lastContentY = 0;
                            for (let y = h - 1; y >= 0; y--) {
                                let hasContent = false;
                                const rowOffset = y * w * 4;
                                for (let x = 0; x < w; x++) {
                                    const idx = rowOffset + x * 4;
                                    const r = data[idx], g = data[idx + 1], b = data[idx + 2], a = data[idx + 3];
                                    if (a > 15 && (r < 252 || g < 252 || b < 252)) {
                                        hasContent = true;
                                        break;
                                    }
                                }
                                if (hasContent) {
                                    lastContentY = y;
                                    break;
                                }
                            }
                            trimmedH = Math.min(h, lastContentY + 1 + 4);
                        } else if (role === 'footer') {
                            let firstContentY = h - 1;
                            for (let y = 0; y < h; y++) {
                                let hasContent = false;
                                const rowOffset = y * w * 4;
                                for (let x = 0; x < w; x++) {
                                    const idx = rowOffset + x * 4;
                                    const r = data[idx], g = data[idx + 1], b = data[idx + 2], a = data[idx + 3];
                                    if (a > 15 && (r < 252 || g < 252 || b < 252)) {
                                        hasContent = true;
                                        break;
                                    }
                                }
                                if (hasContent) {
                                    firstContentY = y;
                                    break;
                                }
                            }
                            const startY = Math.max(0, firstContentY - 4);
                            trimmedH = h - startY;
                        }
                    } catch (e) {
                        trimmedW = w;
                        trimmedH = h;
                    }
                }
                resolve({ width: w, height: h, trimmed_width: trimmedW, trimmed_height: trimmedH });
            };
            img.onerror = () => resolve({ width: 0, height: 0, trimmed_width: 0, trimmed_height: 0 });
            img.src = objectUrl;
        });
    }

    async function setWebAssetFromBytes(slotKey, bytes, originalName, ext) {
        const cleanExt = (ext && ext.startsWith('.') ? ext : ('.' + (ext || 'png'))).toLowerCase();
        const base = WEB_SLOT_TO_BASE[slotKey] || ('custom_' + slotKey);
        const filename = base + cleanExt;
        const mime = getMimeFromExt(cleanExt);
        const blob = new Blob([bytes], { type: mime });
        const objectUrl = URL.createObjectURL(blob);

        // Invalidate previous ObjectURL cache
        if (webAssets[slotKey] && webAssets[slotKey].objectUrl) {
            try { URL.revokeObjectURL(webAssets[slotKey].objectUrl); } catch (e) {}
        }

        const sha = await computeWebSha256(bytes);
        const role = slotKey.includes('header') ? 'header' : (slotKey.includes('footer') ? 'footer' : (slotKey.includes('cover') ? 'cover' : 'backpage'));
        const isVector = cleanExt === '.emf' || cleanExt === '.wmf';

        let dims = { width: 0, height: 0, trimmed_width: 0, trimmed_height: 0 };
        if (!isVector) {
            dims = await measureRasterTrimInBrowser(objectUrl, role);
        }

        const paperWidths = {
            letter_portrait: 21.59,
            letter_landscape: 27.94,
            a4_portrait: 21.0,
            a4_landscape: 29.7
        };
        const phys = {};
        if (dims.width > 0) {
            Object.entries(paperWidths).forEach(([pk, pwCm]) => {
                phys[pk] = {
                    width_cm: pwCm,
                    height_cm: +(pwCm * dims.height / dims.width).toFixed(2),
                    trimmed_height_cm: +(pwCm * dims.trimmed_height / dims.width).toFixed(2)
                };
            });
        }

        const meta = {
            slot: slotKey,
            filename: filename,
            original_name: originalName || filename,
            width: dims.width,
            height: dims.height,
            trimmed_width: dims.trimmed_width,
            trimmed_height: dims.trimmed_height,
            sha256: sha,
            version: sha.slice(0, 8),
            timestamp: Math.floor(Date.now() / 1000),
            physical: phys
        };

        webAssets[slotKey] = {
            bytes: bytes,
            ext: cleanExt,
            filename: filename,
            original_name: meta.original_name,
            objectUrl: objectUrl,
            meta: meta
        };

        return { url: objectUrl, meta: meta };
    }

    function removeWebAsset(slotKey) {
        if (webAssets[slotKey]) {
            if (webAssets[slotKey].objectUrl) {
                try { URL.revokeObjectURL(webAssets[slotKey].objectUrl); } catch (e) {}
            }
            delete webAssets[slotKey];
        }
    }

    // Attach unified handlers to each slot
    Object.keys(imageSlots).forEach(slotKey => {
        const item = imageSlots[slotKey];
        if (!item.row) return;

        // Remove button click (100% local in browser)
        if (item.removeBtn) {
            item.removeBtn.addEventListener('click', (e) => {
                e.stopPropagation();
                removeWebAsset(slotKey);
                clearImageSlot(slotKey);
                log(`Recurso eliminado: ${item.label} (${item.isLandscape ? 'Horizontal' : 'Vertical'})`, 'info');
            });
        }

        // Upload / Replace action: clicking row or uploadBtn triggers file selection
        const triggerUpload = (e) => {
            if (e) e.stopPropagation();
            if (window.pywebview && window.pywebview.api && window.pywebview.api.select_image) {
                window.pywebview.api.select_image(slotKey).then(result => {
                    if (result && result.success) {
                        setImageSlot(slotKey, result.path, result.meta);
                        log(`${item.label} (${item.isLandscape ? 'Horizontal' : 'Vertical'}) cargada: ${result.path}`, 'success');
                    }
                }).catch(() => {
                    console.log('Native file dialog cancelled for ' + slotKey);
                });
            } else if (item.input) {
                // Reset input value so re-selecting same file triggers change event
                item.input.value = '';
                item.input.click();
            }
        };

        item.row.addEventListener('click', triggerUpload);
        if (item.uploadBtn) {
            item.uploadBtn.addEventListener('click', triggerUpload);
        }

        // File input change (100% local in browser)
        if (item.input) {
            item.input.addEventListener('change', async (e) => {
                const file = e.target.files[0];
                if (!file) return;

                const isImage = file.type.startsWith('image/');
                const isVector = /\.(emf|wmf)$/i.test(file.name);

                if (!isImage && !isVector) {
                    log('Formato no soportado. Use PNG, JPG, EMF o WMF.', 'error');
                    return;
                }

                try {
                    const extMatch = file.name.match(/\.[^.]+$/);
                    const ext = extMatch ? extMatch[0].toLowerCase() : '.png';
                    const buf = await file.arrayBuffer();
                    const result = await setWebAssetFromBytes(slotKey, new Uint8Array(buf), file.name, ext);
                    setImageSlot(slotKey, result.url, result.meta);
                    const dimMsg = result.meta && result.meta.width ? ` (${result.meta.width}×${result.meta.height} px)` : '';
                    log(`${item.label} (${item.isLandscape ? 'Horizontal' : 'Vertical'}) cargada: ${file.name}${dimMsg}`, 'success');
                } catch (err) {
                    log(`Error cargando ${item.label}: ${err.message}`, 'error');
                }
            });
        }
    });

    // === DOCUMENTS LOGIC ===


    if (mainDropZone) {
        mainDropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
        });
        mainDropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            handleDocs(e.dataTransfer.files);
        });
    }

    if (docInput) {
        docInput.addEventListener('change', (e) => handleDocs(e.target.files));
    }

    function handleDocs(files) {
        if (!files || files.length === 0) return;

        const allowedExt = '.docx';

        let addedCount = 0;
        Array.from(files).forEach(f => {
            if (f.name.toLowerCase().endsWith(allowedExt) && !selectedFiles.has(f.name)) {
                selectedFiles.set(f.name, {
                    file: f,
                    status: 'pend',
                    resultDocx: null,
                    orientationInfo: null
                });
                addedCount++;
                detectFileOrientation(f);
            } else if (!f.name.toLowerCase().endsWith(allowedExt)) {
                log(`Ignorado: ${f.name} (Requiere ${allowedExt})`, 'error');
            }
        });

        if (addedCount > 0) {
            renderQueue();
            log(`${addedCount} archivo(s) añadidos.`, 'success');
        } else if (selectedFiles.size === 0) {
            log('No se añadieron archivos válidos.', 'error');
        } else {
            renderQueue();
        }
    }

    async function detectFileOrientation(file) {
        try {
            if (typeof JSZip === 'undefined') {
                throw new Error('JSZip no está disponible');
            }
            const zip = await JSZip.loadAsync(file);
            const docEntry = zip.file('word/document.xml');
            if (!docEntry) {
                throw new Error('word/document.xml no encontrado');
            }
            const xmlText = await docEntry.async('string');
            const parser = new DOMParser();
            const xmlDoc = parser.parseFromString(xmlText, 'application/xml');

            // Collect all w:sectPr elements in document order (paragraph-level and final body-level)
            const sectPrList = Array.from(xmlDoc.getElementsByTagName('*')).filter(
                el => el.localName === 'sectPr'
            );

            const sections = [];
            let portraitCount = 0;
            let landscapeCount = 0;

            const classifyPgSz = (pgSz) => {
                if (!pgSz) return 'portrait';
                let w = null, h = null, orient = '';
                for (let i = 0; i < pgSz.attributes.length; i++) {
                    const attr = pgSz.attributes[i];
                    const lname = attr.localName || attr.name.split(':').pop();
                    if (lname === 'w') w = parseInt(attr.value, 10);
                    else if (lname === 'h') h = parseInt(attr.value, 10);
                    else if (lname === 'orient') orient = (attr.value || '').toLowerCase();
                }
                if (w > 0 && h > 0) {
                    if (w > h) return 'landscape';
                    if (h > w) return 'portrait';
                }
                if (orient === 'landscape') return 'landscape';
                return 'portrait';
            };

            if (sectPrList.length === 0) {
                sections.push('portrait');
                portraitCount = 1;
            } else {
                sectPrList.forEach(sectPr => {
                    const pgSz = Array.from(sectPr.children).find(el => el.localName === 'pgSz');
                    const o = classifyPgSz(pgSz);
                    sections.push(o);
                    if (o === 'landscape') landscapeCount++;
                    else portraitCount++;
                });
            }

            let summary = 'portrait';
            if (landscapeCount > 0 && portraitCount === 0) summary = 'landscape';
            else if (landscapeCount > 0 && portraitCount > 0) summary = 'mixed';

            const data = {
                name: file.name,
                orientation: summary,
                portrait_sections: portraitCount,
                landscape_sections: landscapeCount,
                portrait_count: portraitCount,
                landscape_count: landscapeCount,
                total_sections: sections.length,
                sections: sections
            };

            if (selectedFiles.has(file.name)) {
                const item = selectedFiles.get(file.name);
                item.orientationInfo = data;
                selectedFiles.set(file.name, item);
                renderQueue();
            }
        } catch (err) {
            console.warn('Orientation detection error for', file.name, err);
            if (selectedFiles.has(file.name)) {
                const item = selectedFiles.get(file.name);
                item.orientationInfo = {
                    name: file.name,
                    orientation: 'portrait',
                    portrait_sections: 1,
                    landscape_sections: 0,
                    total_sections: 1,
                    sections: ['portrait']
                };
                selectedFiles.set(file.name, item);
                renderQueue();
            }
        }
    }

    function renderQueue() {
        // Toggle Visibility
        if (selectedFiles.size > 0) {
            if (mainDropZone) mainDropZone.style.display = 'none';
            productionQueue.classList.add('visible');
            productionQueue.style.display = 'flex';
            processBtn.disabled = false;
        } else {
            productionQueue.classList.remove('visible');
            productionQueue.style.display = 'none';
            if (mainDropZone) mainDropZone.style.display = 'flex';
            processBtn.disabled = true;
        }

        queueCount.innerText = selectedFiles.size;
        queueList.innerHTML = '';

        selectedFiles.forEach((data, name) => {
            // Determine Info display
            let infoHtml = '';
            let iconClass = 'fa-file-word';
            let iconColor = '';

            // File
            const sizeMB = (data.file.size / 1024 / 1024).toFixed(2);

            let orientBadge = '';
            if (data.orientationInfo) {
                const oi = data.orientationInfo;
                if (oi.orientation === 'portrait') {
                    orientBadge = `<span class="q-badge orient-portrait" title="Vertical (${oi.portrait_sections} secc.)"><i class="fa-solid fa-file"></i> Vertical</span>`;
                } else if (oi.orientation === 'landscape') {
                    orientBadge = `<span class="q-badge orient-landscape" title="Horizontal (${oi.landscape_sections} secc.)"><i class="fa-solid fa-file-excel" style="transform:rotate(90deg)"></i> Horizontal</span>`;
                } else if (oi.orientation === 'mixed') {
                    orientBadge = `<span class="q-badge orient-mixed" title="Mixto (${oi.portrait_sections} vert, ${oi.landscape_sections} horiz)"><i class="fa-solid fa-table-columns"></i> Mixto (${oi.portrait_sections}V / ${oi.landscape_sections}H)</span>`;
                }
            } else {
                orientBadge = `<span class="q-badge orient-detecting" title="Analizando secciones..."><i class="fa-solid fa-spinner fa-spin"></i> Detectando</span>`;
            }

            infoHtml = `
                <div class="q-info" style="display:flex; align-items:center; gap:12px; flex:1; flex-wrap:wrap;">
                    <i class="fa-solid ${iconClass} q-icon" style="color:${iconColor}"></i>
                    <span class="q-name">${name}</span>
                    <span class="q-size">${sizeMB} MB</span>
                    ${orientBadge}
                </div>
            `;

            let statusBadge = '<div class="q-status">Pendiente</div>';
            if (data.status === 'processing') statusBadge = '<div class="q-status processing">Procesando...</div>';
            if (data.status === 'done') statusBadge = '<div class="q-status done">Completado</div>';
            if (data.status === 'error') statusBadge = '<div class="q-status error">Error</div>';

            let actions = '';
            if (data.status === 'done') {
                actions = `<div class="q-status done-check"><i class="fa-solid fa-check"></i> Guardado</div>`;
            } else {
                actions = `<div class="btn-mini disabled"><i class="fa-solid fa-clock"></i> Esperando</div>`;
            }

            const div = document.createElement('div');
            div.className = 'queue-item';
            div.innerHTML = `
                ${infoHtml}
                ${statusBadge}
                <div class="q-actions">${actions}</div>
            `;
            queueList.appendChild(div);
        });
    }

    // === QUEUE ACTIONS ===
    if (clearQueueBtn) {
        clearQueueBtn.addEventListener('click', () => {
            selectedFiles.clear();
            renderQueue();
            const ga = document.getElementById('globalActions');
            if (ga) ga.style.display = 'none';
            log('Cola vaciada.', 'info');
        });
    }


    if (addMoreBtn) {
        addMoreBtn.addEventListener('click', () => {
            docInput.click(); // Re-open file dialog
        });
    }

    // === ADVANCED CONFIG LOGIC ===
    const openConfigBtn = document.getElementById('openConfigBtn');
    const configModal = document.getElementById('configModal');
    const closeConfigBtn = document.getElementById('closeConfigBtn');
    const saveConfigBtn = document.getElementById('saveConfigBtn');

    const importTemplateBtn = document.getElementById('importTemplateBtn');
    const exportTemplateBtn = document.getElementById('exportTemplateBtn');
    const templateInput = document.getElementById('templateInput');

    // ─── .EDD TEMPLATE: SAVE (100% LOCAL VIA JSZIP) ───────────────────────────
    if (exportTemplateBtn) {
        exportTemplateBtn.addEventListener('click', async () => {
            const origHTML = exportTemplateBtn.innerHTML;
            exportTemplateBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i>';
            exportTemplateBtn.disabled = true;

            try {
                if (typeof JSZip === 'undefined') {
                    throw new Error('JSZip no está disponible para guardar plantillas .edd');
                }
                const cfg = getAdvancedConfig();
                cfg._paper_size = paperSize;
                const forceEl = document.getElementById('forceStyles');
                cfg._force_styles = forceEl ? forceEl.checked : true;

                const zip = new JSZip();
                const manifest = {
                    format: 'edd',
                    version: '1.1',
                    app: 'EDTech Doc Templater',
                    supports_landscape: true,
                    created: new Date().toISOString()
                };
                zip.file('manifest.json', JSON.stringify(manifest, null, 2));
                zip.file('config.json', JSON.stringify(cfg, null, 2));
                zip.file('assets_meta.json', JSON.stringify(currentAssetsMeta || {}, null, 2));

                const slotArcMap = {
                    'cover': 'images/cover',
                    'header': 'images/header',
                    'footer': 'images/footer',
                    'backpage': 'images/backpage',
                    'cover_landscape': 'images/landscape/cover',
                    'header_landscape': 'images/landscape/header',
                    'footer_landscape': 'images/landscape/footer',
                    'backpage_landscape': 'images/landscape/backpage'
                };

                Object.entries(slotArcMap).forEach(([slotKey, arcPrefix]) => {
                    const asset = webAssets[slotKey];
                    if (asset && asset.bytes) {
                        zip.file(arcPrefix + asset.ext, asset.bytes);
                    }
                });

                const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
                const url = URL.createObjectURL(blob);
                const filename = prompt('Nombre del archivo de plantilla:', 'plantilla') || 'plantilla';
                const a = document.createElement('a');
                a.href = url;
                a.download = filename.replace(/\.edd$/i, '') + '.edd';
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                setTimeout(() => URL.revokeObjectURL(url), 1000);
                log('✓ Plantilla .edd (v1.1) guardada localmente.', 'success');
            } catch (e) {
                log(`Error guardando plantilla: ${e.message}`, 'error');
            } finally {
                exportTemplateBtn.innerHTML = origHTML;
                exportTemplateBtn.disabled = false;
            }
        });
    }

    // ─── .EDD TEMPLATE: LOAD ───────────────────────────────────────────────────
    if (importTemplateBtn) {
        importTemplateBtn.addEventListener('click', () => templateInput.click());
    }

    if (templateInput) {
        templateInput.addEventListener('change', async (e) => {
            const file = e.target.files[0];
            if (!file) return;
            templateInput.value = ''; // reset so same file can be re-loaded

            const origHTML = importTemplateBtn.innerHTML;
            importTemplateBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i>';
            importTemplateBtn.disabled = true;

            log('Cargando plantilla .edd localmente…', 'info');

            try {
                if (typeof JSZip === 'undefined') {
                    throw new Error('JSZip no está disponible para leer plantillas .edd');
                }
                const zip = await JSZip.loadAsync(file);
                const configEntry = zip.file('config.json');
                if (!configEntry) {
                    throw new Error('Archivo .edd inválido: falta config.json');
                }
                const cfg = JSON.parse(await configEntry.async('string'));

                // Backward compatibility defaults for v1.0 templates
                if (!cfg.margins_landscape && cfg.margins) {
                    cfg.margins_landscape = Object.assign({ top: 3.0, bottom: 3.0, left: 3.0, right: 3.0 }, cfg.margins);
                }
                if (!cfg.cover_landscape && cfg.cover) {
                    cfg.cover_landscape = Object.assign({ pos_y: 50 }, cfg.cover);
                }

                let metaFromZip = {};
                const metaEntry = zip.file('assets_meta.json');
                if (metaEntry) {
                    try { metaFromZip = JSON.parse(await metaEntry.async('string')); } catch (err) {}
                }

                let eddVersion = '1.0';
                const manifestEntry = zip.file('manifest.json');
                if (manifestEntry) {
                    try {
                        const m = JSON.parse(await manifestEntry.async('string'));
                        eddVersion = m.version || '1.0';
                    } catch (err) {}
                }

                // Clear all previous assets before loading new template
                Object.keys(imageSlots).forEach(k => removeWebAsset(k));
                currentAssetsMeta = {};

                const restoredImages = {};
                const restoredMeta = {};
                const entries = Object.keys(zip.files);

                for (const rawName of entries) {
                    const entry = zip.files[rawName];
                    if (entry.dir) continue;
                    const cleanName = rawName.replace(/\\/g, '/');
                    if (!cleanName.startsWith('images/')) continue;

                    const isLand = cleanName.startsWith('images/landscape/');
                    const baseName = cleanName.split('/').pop();
                    const dotIdx = baseName.lastIndexOf('.');
                    if (dotIdx <= 0) continue;

                    const subSlot = baseName.slice(0, dotIdx);
                    const ext = baseName.slice(dotIdx).toLowerCase();
                    const slotKey = isLand ? `${subSlot}_landscape` : subSlot;
                    if (!imageSlots[slotKey]) continue;

                    const bytes = await entry.async('uint8array');
                    const origName = (metaFromZip[slotKey] && metaFromZip[slotKey].original_name) || baseName;
                    const res = await setWebAssetFromBytes(slotKey, bytes, origName, ext);
                    restoredImages[slotKey] = res.url;
                    restoredMeta[slotKey] = res.meta;
                }

                applyConfig(cfg);
                syncImageSlots(restoredImages, restoredMeta);

                log(`✓ Plantilla .edd (v${eddVersion}) cargada correctamente.`, 'success');
            } catch (err) {
                log(`Error al cargar plantilla: ${err.message}`, 'error');
            } finally {
                importTemplateBtn.innerHTML = origHTML;
                importTemplateBtn.disabled = false;
            }
        });
    }

    // ─── APPLY CONFIG TO FORM ──────────────────────────────────────────────────
    function applyConfig(cfg) {
        if (!cfg) return;

        const setVal = (id, val) => { const el = document.getElementById(id); if (el && val !== undefined && val !== null) el.value = val; };
        const setBool = (id, val) => { const el = document.getElementById(id); if (el && val !== undefined) el.checked = Boolean(val); };
        const setColor = (pickerId, hexId, val) => {
            if (!val) return;
            // Normalize: always ensure # prefix
            let normalized = String(val).trim();
            if (normalized && !normalized.startsWith('#')) normalized = '#' + normalized;
            // Validate it's a real hex color before applying
            const isValid = /^#[0-9A-Fa-f]{6}$/.test(normalized);
            const safeVal = isValid ? normalized : null;
            if (!safeVal) return;
            const p = document.getElementById(pickerId);
            const h = document.getElementById(hexId);
            if (p) p.value = safeVal;
            if (h) h.value = safeVal.toUpperCase();
        };

        // General
        setVal('cfgFont', cfg.font_name);
        setVal('cfgFontSize', cfg.font_size);
        setVal('cfgLineSpacing', cfg.line_spacing);
        setVal('cfgTextAlignment', cfg.text_align);
        setColor('cfgLinkColor', 'cfgLinkColorHex', cfg.link_color);

        // Paper size
        if (cfg._paper_size) {
            paperSize = cfg._paper_size;
            document.querySelectorAll('.paper-card').forEach(c => {
                c.classList.toggle('active', c.getAttribute('data-value') === paperSize);
            });
            Object.keys(imageSlots).forEach(k => updateSlotMetaDisplay(k));
            updateMarginsPreview();
        }
        // Force styles
        if (cfg._force_styles !== undefined) {
            const el = document.getElementById('forceStyles');
            if (el) el.checked = Boolean(cfg._force_styles);
        }

        // Cover
        const cv = cfg.cover || {};
        setVal('cfgCoverFont', cv.font);
        setVal('cfgCoverFontSize', cv.size);
        setVal('cfgCoverAlign', cv.align);
        setColor('cfgCoverColor', 'cfgCoverColorHex', cv.color);
        setBool('cfgCoverBold', cv.bold);
        setBool('cfgCoverItalic', cv.italic);
        if (cv.pos_y !== undefined) {
            setVal('cfgCoverPosY', cv.pos_y);
            const lbl = document.getElementById('coverPosYLabel');
            if (lbl) lbl.textContent = cv.pos_y;
        }
        if (cv.pos_x !== undefined) {
            setVal('cfgCoverPosX', cv.pos_x);
            const lbl = document.getElementById('coverPosXLabel');
            if (lbl) lbl.textContent = cv.pos_x;
        }
        if (cv.width !== undefined) {
            setVal('cfgCoverWidth', cv.width);
            const lbl = document.getElementById('coverWidthLabel');
            if (lbl) lbl.textContent = cv.width;
        }

        // Cover Landscape
        const cvL = cfg.cover_landscape || {};
        if (cvL.pos_y !== undefined) {
            setVal('cfgCoverPosYLand', cvL.pos_y);
            const lbl = document.getElementById('coverPosYLandLabel');
            if (lbl) lbl.textContent = cvL.pos_y;
        }
        if (cvL.pos_x !== undefined) {
            setVal('cfgCoverPosXLand', cvL.pos_x);
            const lbl = document.getElementById('coverPosXLandLabel');
            if (lbl) lbl.textContent = cvL.pos_x;
        }
        if (cvL.width !== undefined) {
            setVal('cfgCoverWidthLand', cvL.width);
            const lbl = document.getElementById('coverWidthLandLabel');
            if (lbl) lbl.textContent = cvL.width;
        }

        // Headings
        const hd = cfg.headings || {};
        const dt = hd.doc_title || {};
        setVal('cfgDocTitleFont', dt.font);
        setVal('cfgDocTitleSize', dt.size);
        setVal('cfgDocTitleAlign', dt.align);
        setColor('cfgDocTitleColor', 'cfgDocTitleColorHex', dt.color);
        setBool('cfgDocTitleBold', dt.bold);
        setBool('cfgDocTitleItalic', dt.italic);

        const h1 = hd.h1 || {};
        setVal('cfgH1Size', h1.size);
        setColor('cfgH1Color', 'cfgH1ColorHex', h1.color);
        setBool('cfgH1Bold', h1.bold);

        const h2 = hd.h2 || {};
        setVal('cfgH2Size', h2.size);
        setColor('cfgH2Color', 'cfgH2ColorHex', h2.color);
        setBool('cfgH2Bold', h2.bold);

        const h3 = hd.h3 || {};
        setVal('cfgH3Size', h3.size);
        setColor('cfgH3Color', 'cfgH3ColorHex', h3.color);
        setBool('cfgH3Bold', h3.bold);

        // Page numbers
        const pn = cfg.page_numbers || {};
        setVal('cfgPageNumStyle', pn.style);
        setVal('cfgPageNumPosition', pn.position);
        setVal('cfgPageNumFormat', pn.format);
        setBool('cfgPageNumEnabled', pn.enabled);

        // Margins
        const mg = cfg.margins || {};
        setVal('cfgMarginTop', mg.top);
        setVal('cfgMarginBottom', mg.bottom);
        setVal('cfgMarginLeft', mg.left);
        setVal('cfgMarginRight', mg.right);

        // Margins Landscape
        const mgL = cfg.margins_landscape || {};
        setVal('cfgMarginTopLand', mgL.top ?? 2.5);
        setVal('cfgMarginBottomLand', mgL.bottom ?? 2.5);
        setVal('cfgMarginLeftLand', mgL.left ?? 2.5);
        setVal('cfgMarginRightLand', mgL.right ?? 2.5);

        // Safe Margins & Gap Overrides
        const sm = cfg.safe_margins || {};
        setVal('cfgSafeTop', sm.top_portrait ?? cfg.safe_top_portrait ?? '');
        setVal('cfgSafeBottom', sm.bottom_portrait ?? cfg.safe_bottom_portrait ?? '');
        setVal('cfgHeaderGap', sm.header_gap_portrait ?? cfg.header_gap ?? 0.3);
        setVal('cfgFooterGap', sm.footer_gap_portrait ?? cfg.footer_gap ?? 0.8);
        setVal('cfgSafeTopLand', sm.top_landscape ?? cfg.safe_top_landscape ?? '');
        setVal('cfgSafeBottomLand', sm.bottom_landscape ?? cfg.safe_bottom_landscape ?? '');
        setVal('cfgHeaderGapLand', sm.header_gap_landscape ?? cfg.header_gap_landscape ?? 0.3);
        setVal('cfgFooterGapLand', sm.footer_gap_landscape ?? cfg.footer_gap_landscape ?? 0.8);

        // Header/Footer Margin Protection
        const chkProt = document.getElementById('cfgProtectHeaderFooter');
        if (chkProt) chkProt.checked = (cfg.protect_header_footer !== false);

        // Orientation Mode
        if (cfg._orientation_mode) {
            if (cfg._orientation_mode === 'auto') {
                if (autoOrientation) autoOrientation.checked = true;
                if (manualOrientationPanel) manualOrientationPanel.style.display = 'none';
            } else {
                if (autoOrientation) autoOrientation.checked = false;
                if (manualOrientationPanel) manualOrientationPanel.style.display = 'block';
                const fp = document.getElementById('forcePortrait');
                const fl = document.getElementById('forceLandscape');
                if (cfg._orientation_mode === 'landscape') {
                    if (fl) fl.checked = true;
                } else {
                    if (fp) fp.checked = true;
                }
            }
        }

        // Tables
        const tb = cfg.tables || {};
        setColor('cfgTableHeaderBg', 'cfgTableHeaderBgHex', tb.header_bg);
        setColor('cfgTableHeaderText', 'cfgTableHeaderTextHex', tb.header_text);
        setVal('cfgTableBorderV', tb.border_v || 'single');
        setVal('cfgTableBorderH', tb.border_h || 'single');
        setColor('cfgTableBorderVColor', 'cfgTableBorderVColorHex', tb.border_v_color || '#000000');
        setColor('cfgTableBorderHColor', 'cfgTableBorderHColorHex', tb.border_h_color || '#000000');
        setColor('cfgTableOutlineColor', 'cfgTableOutlineColorHex', tb.border_outline_color || '#000000');
        setVal('cfgTableOutlineSz', tb.border_outline_sz || '4');
        document.getElementById('cfgTableZebra').checked = (tb.zebra !== false);
        setColor('cfgTableZebraColor', 'cfgTableZebraColorHex', tb.zebra_color || '#f1f5f9');
        setBool('cfgTableNumberAlign', tb.align_numbers);
        setBool('cfgOcrTables', tb.ocr_tables);

        // TOC
        const toc = cfg.toc || {};
        setBool('cfgToc', toc.enabled);
        setVal('cfgTocTitle', toc.title || 'ÍNDICE');
        setVal('cfgTocTitleSize', toc.title_size || '18');
        setColor('cfgTocTitleColor', 'cfgTocTitleColorHex', toc.title_color || '#000000');
        setBool('cfgTocTitleBold', toc.title_bold !== false);
        setBool('cfgTocTitleItalic', toc.title_italic);
        setVal('cfgTocStyle', toc.style || 'dotted');
        setVal('cfgTocDepth', toc.depth || '2');
        setColor('cfgTocEntryColor', 'cfgTocEntryColorHex', toc.entry_color || '#000000');
        setColor('cfgTocPageColor', 'cfgTocPageColorHex', toc.page_color || '#000000');
        setColor('cfgTocLeaderColor', 'cfgTocLeaderColorHex', toc.leader_color || '#999999');
        // Enable/disable tab button
        if (tabTocBtn) tabTocBtn.disabled = !toc.enabled;

        // Refresh live previews
        updateTablePreview();
        updateCoverPreview();
        updateMarginsPreview();
    }

    // Auto-load saved config from localStorage on page init
    try {
        const saved = localStorage.getItem('doc_templater_config_v2');
        if (saved) {
            applyConfig(JSON.parse(saved));
            console.log('Config restored from localStorage');
        } else if (window.DEFAULT_APP_CONFIG && Object.keys(window.DEFAULT_APP_CONFIG).length > 0) {
            applyConfig(window.DEFAULT_APP_CONFIG);
            console.log('Default config applied');
        }
    } catch (e) { console.warn('Config load error', e); }

    // Synchronize image controls with existing backend images
    function syncImageSlots(imagesDict, metaDict) {
        if (metaDict) {
            currentAssetsMeta = metaDict;
        }
        Object.keys(imageSlots).forEach(slotKey => {
            if (imagesDict && imagesDict[slotKey]) {
                setImageSlot(slotKey, imagesDict[slotKey], currentAssetsMeta[slotKey]);
            } else {
                clearImageSlot(slotKey);
            }
        });
    }

    // 1. Initial sync from pre-rendered window.CURRENT_IMAGES if present
    if (window.CURRENT_IMAGES && typeof window.CURRENT_IMAGES === 'object') {
        syncImageSlots(window.CURRENT_IMAGES);
    } else {
        syncImageSlots({});
    }

    // 2. Standalone Web Mode: images live in local browser memory (no backend endpoint)
    if (window.CURRENT_IMAGES && Object.keys(window.CURRENT_IMAGES).length > 0) {
        syncImageSlots(window.CURRENT_IMAGES);
    }

    // Force default toggle states (always on fresh load)
    const _fs = document.getElementById('forceStyles');
    if (_fs) _fs.checked = true;
    const _ocr = document.getElementById('cfgOcrTables');
    if (_ocr) _ocr.checked = false;
    const _toc = document.getElementById('cfgToc');
    if (_toc) { _toc.checked = false; if (tabTocBtn) tabTocBtn.disabled = true; }


    // === TABLE PREVIEW LOGIC ===
    function updateTablePreview() {
        const bg = document.getElementById('cfgTableHeaderBg').value;
        const text = document.getElementById('cfgTableHeaderText').value;

        const colorV = document.getElementById('cfgTableBorderVColor').value;
        const colorH = document.getElementById('cfgTableBorderHColor').value;
        const colorO = document.getElementById('cfgTableOutlineColor').value;
        const zebraColor = document.getElementById('cfgTableZebraColor')?.value || '#f1f5f9';

        const borderUsageV = document.getElementById('cfgTableBorderV').value;
        const borderUsageH = document.getElementById('cfgTableBorderH').value;
        const zebra = document.getElementById('cfgTableZebra').checked;

        const table = document.querySelector('.preview-table');
        if (!table) return;

        // Apply Styles via CSS Variables
        table.style.setProperty('--preview-bg', bg);
        table.style.setProperty('--preview-text', text);

        function getBorderCss(type, color) {
            if (type === 'none') return 'none';
            if (type === 'thick') return '2px solid ' + color;
            if (type === 'dashed') return '1px dashed ' + color;
            return '1px solid ' + color;
        }

        const borderV = getBorderCss(borderUsageV, colorV);
        const borderH = getBorderCss(borderUsageH, colorH);
        // Outline - assuming simple solid for preview if any inside usage is active, or user just wants outline color
        // We'll apply it to the table element which often has border-collapse
        // But standard HTML table border applies to outline.
        table.style.border = '1px solid ' + colorO;

        table.style.setProperty('--preview-border-v', borderV);
        table.style.setProperty('--preview-border-h', borderH);

        // Zebra Striping
        const rows = table.querySelectorAll('tbody tr');
        rows.forEach((row, index) => {
            if (zebra && index % 2 !== 0) {
                row.style.background = zebraColor;
            } else {
                row.style.background = 'transparent';
            }
        });
    }

    // Listeners for Preview
    const previewInputs = ['cfgTableHeaderBg', 'cfgTableHeaderText', 'cfgTableBorderV', 'cfgTableBorderH',
        'cfgTableBorderVColor', 'cfgTableBorderHColor', 'cfgTableOutlineColor', 'cfgTableZebraColor', 'cfgTableZebra'];
    previewInputs.forEach(id => {
        const el = document.getElementById(id);
        if (el) {
            el.addEventListener('input', updateTablePreview);
            el.addEventListener('change', updateTablePreview);
        }
    });

    // === COLOR PICKER SYNC ===
    const colorPairs = [
        { picker: 'cfgLinkColor', hex: 'cfgLinkColorHex' },
        { picker: 'cfgCoverColor', hex: 'cfgCoverColorHex' },
        { picker: 'cfgH1Color', hex: 'cfgH1ColorHex' },
        { picker: 'cfgH2Color', hex: 'cfgH2ColorHex' },
        { picker: 'cfgH3Color', hex: 'cfgH3ColorHex' },
        { picker: 'cfgTableHeaderBg', hex: 'cfgTableHeaderBgHex' },
        { picker: 'cfgTableHeaderText', hex: 'cfgTableHeaderTextHex' },
        { picker: 'cfgTableBorderVColor', hex: 'cfgTableBorderVColorHex' },
        { picker: 'cfgTableBorderHColor', hex: 'cfgTableBorderHColorHex' },
        { picker: 'cfgTableOutlineColor', hex: 'cfgTableOutlineColorHex' },
        { picker: 'cfgTableZebraColor', hex: 'cfgTableZebraColorHex' },
        { picker: 'cfgTocTitleColor', hex: 'cfgTocTitleColorHex' },
        { picker: 'cfgTocEntryColor', hex: 'cfgTocEntryColorHex' },
        { picker: 'cfgTocPageColor', hex: 'cfgTocPageColorHex' },
        { picker: 'cfgTocLeaderColor', hex: 'cfgTocLeaderColorHex' },
        { picker: 'cfgDocTitleColor', hex: 'cfgDocTitleColorHex' }
    ];

    colorPairs.forEach(pair => {
        const pEl = document.getElementById(pair.picker);
        const hEl = document.getElementById(pair.hex);

        if (pEl && hEl) {
            // Picker -> Hex
            pEl.addEventListener('input', () => {
                hEl.value = pEl.value.toUpperCase();
                updateTablePreview(); // Update preview if applicable
            });
            pEl.addEventListener('change', () => {
                hEl.value = pEl.value.toUpperCase();
                updateTablePreview();
            });

            // Hex -> Picker
            hEl.addEventListener('input', () => {
                let val = hEl.value.trim();
                // Auto-prepend # if user types without it
                if (val && !val.startsWith('#')) {
                    val = '#' + val;
                    hEl.value = val; // update display
                }
                const isValidHex = /^#[0-9A-F]{6}$/i.test(val);
                if (isValidHex) {
                    pEl.value = val;
                    updateTablePreview();
                }
            });
        }
    });

    // Tab Logic
    const tabs = document.querySelectorAll('.tab-btn');
    const contents = document.querySelectorAll('.tab-content');

    tabs.forEach(tab => {
        tab.addEventListener('click', () => {
            // Remove active class from all tabs
            tabs.forEach(t => t.classList.remove('active'));
            contents.forEach(c => c.classList.add('hidden-tab'));

            // Activate clicked tab
            tab.classList.add('active');
            const targetId = tab.dataset.tab;
            document.getElementById(targetId).classList.remove('hidden-tab');
        });
    });

    if (openConfigBtn && configModal) {
        openConfigBtn.addEventListener('click', () => {
            configModal.classList.add('active');
        });
    }

    if (openConfigBtn) {
        openConfigBtn.addEventListener('click', () => {
            configModal.classList.add('active');
        });
    }

    if (closeConfigBtn) {
        closeConfigBtn.addEventListener('click', () => {
            configModal.classList.remove('active');
        });
    }

    if (configModal) {
        configModal.addEventListener('click', (e) => {
            if (e.target === configModal) configModal.classList.remove('active');
        });
    }

    if (saveConfigBtn) {
        saveConfigBtn.addEventListener('click', () => {
            configModal.classList.remove('active');
            // Persist to localStorage
            try {
                const cfg = getAdvancedConfig();
                cfg._paper_size = paperSize;
                const forceEl = document.getElementById('forceStyles');
                cfg._force_styles = forceEl ? forceEl.checked : true;
                localStorage.setItem('doc_templater_config_v2', JSON.stringify(cfg));
            } catch (e) { console.warn('Config save error', e); }
            updateMarginsPreview();
            log('Configuración guardada ✓', 'success');
        });
    }

    // Capture Advanced Config
    function getAdvancedConfig() {
        const cfgFont = document.getElementById('cfgFont');
        if (!cfgFont) return {};

        const getBool = (id) => { const el = document.getElementById(id); return el ? el.checked : false; };
        const getVal = (id, def) => { const el = document.getElementById(id); return el ? el.value : def; };

        const parseNum = (id, def) => {
            const el = document.getElementById(id);
            if (!el || el.value === undefined || el.value === null || String(el.value).trim() === '') return def;
            const s = String(el.value).trim().replace(',', '.');
            if (s.toLowerCase() === 'auto') return null;
            const n = parseFloat(s);
            return isNaN(n) ? def : n;
        };

        return {
            font_name: getVal('cfgFont', 'Calibri'),
            font_size: getVal('cfgFontSize', '11'),
            line_spacing: getVal('cfgLineSpacing', '1.15'),
            link_color: getVal('cfgLinkColor', '#0563C1'),
            text_align: getVal('cfgTextAlignment', 'left'),

            cover: {
                font: getVal('cfgCoverFont', 'Calibri'),
                size: getVal('cfgCoverFontSize', '36'),
                color: getVal('cfgCoverColor', '#000000'),
                align: getVal('cfgCoverAlign', 'center'),
                bold: getBool('cfgCoverBold'),
                italic: getBool('cfgCoverItalic'),
                pos_y: parseInt(getVal('cfgCoverPosY', '55'), 10),
                pos_x: parseInt(getVal('cfgCoverPosX', '50'), 10),
                width: parseInt(getVal('cfgCoverWidth', '80'), 10),
            },

            cover_landscape: {
                font: getVal('cfgCoverFont', 'Calibri'),
                size: getVal('cfgCoverFontSize', '36'),
                color: getVal('cfgCoverColor', '#000000'),
                align: getVal('cfgCoverAlign', 'center'),
                bold: getBool('cfgCoverBold'),
                italic: getBool('cfgCoverItalic'),
                pos_y: parseInt(getVal('cfgCoverPosYLand', '50'), 10),
                pos_x: parseInt(getVal('cfgCoverPosXLand', '50'), 10),
                width: parseInt(getVal('cfgCoverWidthLand', '85'), 10),
            },

            headings: {
                doc_title: {
                    font: getVal('cfgDocTitleFont', ''),
                    size: getVal('cfgDocTitleSize', '18'),
                    color: getVal('cfgDocTitleColor', '#000000'),
                    align: getVal('cfgDocTitleAlign', 'left'),
                    bold: getBool('cfgDocTitleBold'),
                    italic: getBool('cfgDocTitleItalic'),
                },
                h1: {
                    size: getVal('cfgH1Size', '16'),
                    color: getVal('cfgH1Color', '#000000'),
                    bold: getBool('cfgH1Bold')
                },
                h2: {
                    size: getVal('cfgH2Size', '13'),
                    color: getVal('cfgH2Color', '#2c6eff'),
                    bold: getBool('cfgH2Bold')
                },
                h3: {
                    size: getVal('cfgH3Size', '12'),
                    color: getVal('cfgH3Color', '#555555'),
                    bold: getBool('cfgH3Bold')
                }
            },

            page_numbers: {
                enabled: getBool('cfgPageNumEnabled'),
                style: getVal('cfgPageNumStyle', 'arabic'),
                position: getVal('cfgPageNumPosition', 'center'),
                format: getVal('cfgPageNumFormat', 'page_only'),
            },

            margins: {
                top: parseNum('cfgMarginTop', 3.7),
                bottom: parseNum('cfgMarginBottom', 3.0),
                left: parseNum('cfgMarginLeft', 3.0),
                right: parseNum('cfgMarginRight', 3.0),
            },

            margins_landscape: {
                top: parseNum('cfgMarginTopLand', 3.0),
                bottom: parseNum('cfgMarginBottomLand', 3.0),
                left: parseNum('cfgMarginLeftLand', 3.0),
                right: parseNum('cfgMarginRightLand', 3.0),
            },

            safe_margins: {
                top_portrait: parseNum('cfgSafeTop', null),
                bottom_portrait: parseNum('cfgSafeBottom', null),
                header_gap_portrait: parseNum('cfgHeaderGap', 0.3),
                footer_gap_portrait: parseNum('cfgFooterGap', 0.4),
                top_landscape: parseNum('cfgSafeTopLand', null),
                bottom_landscape: parseNum('cfgSafeBottomLand', null),
                header_gap_landscape: parseNum('cfgHeaderGapLand', 0.3),
                footer_gap_landscape: parseNum('cfgFooterGapLand', 0.4),
            },

            protect_header_footer: document.getElementById('cfgProtectHeaderFooter') ? document.getElementById('cfgProtectHeaderFooter').checked : true,

            _orientation_mode: (autoOrientation && !autoOrientation.checked)
                ? (document.getElementById('forceLandscape')?.checked ? 'landscape' : 'portrait')
                : 'auto',

            tables: {
                header_bg: getVal('cfgTableHeaderBg', '#2c6eff'),
                header_text: getVal('cfgTableHeaderText', '#FFFFFF'),
                border_v: getVal('cfgTableBorderV', 'single'),
                border_h: getVal('cfgTableBorderH', 'single'),
                border_v_color: getVal('cfgTableBorderVColor', '#000000'),
                border_h_color: getVal('cfgTableBorderHColor', '#000000'),
                border_outline_color: getVal('cfgTableOutlineColor', '#000000'),
                border_outline_sz: parseInt(getVal('cfgTableOutlineSz', '4'), 10),
                zebra: getBool('cfgTableZebra'),
                zebra_color: getVal('cfgTableZebraColor', '#f1f5f9'),
                align_numbers: getBool('cfgTableNumberAlign'),
                ocr_tables: getBool('cfgOcrTables'),
            },

            toc: {
                enabled: getBool('cfgToc'),
                title: getVal('cfgTocTitle', 'ÍNDICE'),
                title_size: getVal('cfgTocTitleSize', '18'),
                title_color: getVal('cfgTocTitleColor', '#000000'),
                title_bold: getBool('cfgTocTitleBold'),
                title_italic: getBool('cfgTocTitleItalic'),
                style: getVal('cfgTocStyle', 'dotted'),
                depth: parseInt(getVal('cfgTocDepth', '2'), 10),
                entry_color: getVal('cfgTocEntryColor', '#000000'),
                page_color: getVal('cfgTocPageColor', '#000000'),
                leader_color: getVal('cfgTocLeaderColor', '#999999'),
            },
        };
    }

    // === PROCESS LOGIC ===
    if (processBtn) {
        processBtn.addEventListener('click', async () => {
            if (selectedFiles.size === 0) return;

            // Determine orientation mode
            let orientMode = 'auto';
            if (autoOrientation && !autoOrientation.checked) {
                const forceLand = document.getElementById('forceLandscape');
                orientMode = (forceLand && forceLand.checked) ? 'landscape' : 'portrait';
            }

            // Warning if horizontal sections exist but horizontal header/footer are not loaded
            const hasLandscapeDocs = Array.from(selectedFiles.values()).some(item => {
                const o = item.orientationInfo?.orientation;
                return o === 'landscape' || o === 'mixed';
            });
            const forcingLandscape = orientMode === 'landscape';
            const missingHorizAssets = !headerLandThumb?.classList.contains('has-image') && !footerLandThumb?.classList.contains('has-image');

            if ((hasLandscapeDocs || forcingLandscape) && missingHorizAssets) {
                const proceed = confirm(
                    "⚠️ Advertencia sobre recursos gráficos horizontales:\n\n" +
                    "Uno o más documentos contienen páginas en orientación horizontal, pero no has cargado un encabezado o pie de página horizontal en la pestaña 'Horizontal'.\n\n" +
                    "Las secciones horizontales se generarán limpias sin deformar los gráficos verticales.\n\n" +
                    "¿Deseas continuar con el procesamiento?"
                );
                if (!proceed) return;
            }

            processBtn.disabled = true;
            processBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> PROCESANDO...';
            const tStart = performance.now();

            if (!window.pyodide) {
                log('Iniciando motor local WebAssembly (Pyodide + Pillow + python-docx). La primera vez puede tardar unos segundos...', 'info');
                try {
                    if (typeof loadPyodide === 'undefined') {
                        throw new Error('Pyodide no se cargó desde el CDN. Verifica tu conexión a internet.');
                    }
                    window.pyodide = await loadPyodide();
                    await window.pyodide.loadPackage(["micropip", "lxml", "pillow"]);
                    const micropip = window.pyodide.pyimport("micropip");
                    await micropip.install("python-docx");

                    // Fetch and evaluate templater_core.py using relative path (works on root and GitHub Pages subpaths)
                    const coreResp = await fetch('./templater_core.py');
                    if (!coreResp.ok) {
                        throw new Error(`No se pudo cargar templater_core.py (HTTP ${coreResp.status})`);
                    }
                    const coreCode = await coreResp.text();
                    window.pyodide.runPython(coreCode);
                    log('Motor WebAssembly listo ✓', 'success');
                } catch (e) {
                    log('Error iniciando Pyodide: ' + (e.message || e), 'error');
                    processBtn.disabled = false;
                    processBtn.innerHTML = '<span>INICIAR PROCESO</span><i class="fa-solid fa-play"></i>';
                    return;
                }
            }

            log('Procesando cola localmente en el navegador...', 'info');

            const pyodide = window.pyodide;
            const prefix = filePrefixInput ? filePrefixInput.value : '';
            const suffix = fileSuffixInput ? fileSuffixInput.value : '';
            const forceStyles = document.getElementById('forceStyles');

            const cfg = getAdvancedConfig();
            cfg._paper_size = paperSize;
            cfg._force_styles = forceStyles ? forceStyles.checked : true;
            cfg._orientation_mode = orientMode;

            // Ensure /tmp exists and clean stale assets so removed/replaced images never linger
            try { pyodide.FS.mkdir('/tmp'); } catch (e) {}
            try {
                const existingFiles = pyodide.FS.readdir('/tmp');
                existingFiles.forEach(fname => {
                    if (fname.startsWith('custom_') || fname === 'assets_meta.json' || fname === 'input.docx' || fname === 'output.docx') {
                        try { pyodide.FS.unlink('/tmp/' + fname); } catch (e) {}
                    }
                });
            } catch (e) {}

            // Write all active web assets (vertical + horizontal) into Pyodide /tmp
            Object.entries(webAssets).forEach(([slotKey, asset]) => {
                if (asset && asset.bytes && asset.filename) {
                    pyodide.FS.writeFile('/tmp/' + asset.filename, asset.bytes);
                }
            });
            pyodide.FS.writeFile('/tmp/assets_meta.json', JSON.stringify(currentAssetsMeta || {}));

            let successCount = 0;
            let errorCount = 0;
            let totalSections = 0;
            const processedFiles = [];

            for (let [name, v] of selectedFiles.entries()) {
                v.status = 'processing';
                selectedFiles.set(name, v);
                renderQueue();
                log('Transformando: ' + name + '...', 'info');

                try {
                    const arrayBuffer = await v.file.arrayBuffer();
                    pyodide.FS.writeFile('/tmp/input.docx', new Uint8Array(arrayBuffer));
                    pyodide.FS.writeFile('/tmp/config.json', JSON.stringify(cfg));

                    const secCount = pyodide.runPython(`
import json
import types
from docx import Document

with open('/tmp/config.json', 'r', encoding='utf-8') as f:
    config = json.load(f)

app = types.SimpleNamespace()
app.config = {'UPLOAD_FOLDER': '/tmp'}
globals()['app'] = app
globals()['UPLOAD_FOLDER'] = '/tmp'

doc = Document('/tmp/input.docx')
sec_count = len(doc.sections)
apply_styles(doc, config, config.get('_paper_size', 'letter'), orientation_mode=config.get('_orientation_mode', 'auto'))
doc.save('/tmp/output.docx')
sec_count
`);
                    totalSections += Number(secCount || 0);

                    const outBuf = pyodide.FS.readFile('/tmp/output.docx');
                    const baseName = name.replace(/\.docx$/i, '');
                    const outName = `${prefix}${baseName}${suffix}.docx`;
                    processedFiles.push({ outName, bytes: new Uint8Array(outBuf) });

                    v.status = 'done';
                    v.resultDocx = outName;
                    successCount++;
                    log('Completado: ' + name, 'success');
                } catch (e) {
                    v.status = 'error';
                    errorCount++;
                    log('[ERROR] ' + name + ' -> ' + (e.message || e), 'error');
                }

                selectedFiles.set(name, v);
                renderQueue();
            }

            // Trigger download: single .docx directly, or single .zip when multiple files succeeded
            let downloadLabel = '';
            try {
                if (processedFiles.length === 1) {
                    const pf = processedFiles[0];
                    const blob = new Blob([pf.bytes], {
                        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                    });
                    const url = URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = pf.outName;
                    document.body.appendChild(a);
                    a.click();
                    document.body.removeChild(a);
                    setTimeout(() => URL.revokeObjectURL(url), 2000);
                    downloadLabel = pf.outName;
                } else if (processedFiles.length > 1) {
                    if (typeof JSZip !== 'undefined') {
                        const batchZip = new JSZip();
                        processedFiles.forEach(pf => batchZip.file(pf.outName, pf.bytes));
                        const zipBlob = await batchZip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
                        const zipName = `DOC_TEMPLATER_${processedFiles.length}_archivos.zip`;
                        const url = URL.createObjectURL(zipBlob);
                        const a = document.createElement('a');
                        a.href = url;
                        a.download = zipName;
                        document.body.appendChild(a);
                        a.click();
                        document.body.removeChild(a);
                        setTimeout(() => URL.revokeObjectURL(url), 2000);
                        downloadLabel = zipName;
                        log(`📦 Lote empaquetado en ${zipName}`, 'success');
                    } else {
                        for (const pf of processedFiles) {
                            const blob = new Blob([pf.bytes], {
                                type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                            });
                            const url = URL.createObjectURL(blob);
                            const a = document.createElement('a');
                            a.href = url;
                            a.download = pf.outName;
                            document.body.appendChild(a);
                            a.click();
                            document.body.removeChild(a);
                            setTimeout(() => URL.revokeObjectURL(url), 2000);
                        }
                        downloadLabel = `${processedFiles.length} archivo(s) DOCX`;
                    }
                }
            } catch (dlErr) {
                log('Error al iniciar la descarga: ' + dlErr.message, 'error');
            }

            const elapsedSec = ((performance.now() - tStart) / 1000).toFixed(1);
            log(`✅ Cola finalizada — ${successCount} de ${selectedFiles.size} archivo(s) · ${totalSections} sección(es) · ${elapsedSec}s`, 'success');
            if (errorCount > 0) log(`⚠️ ${errorCount} archivo(s) con error.`, 'error');

            const globalActions = document.getElementById('globalActions');
            const exportResultSummary = document.getElementById('exportResultSummary');
            const exportResultPath = document.getElementById('exportResultPath');
            if (globalActions && successCount > 0) {
                globalActions.style.display = 'block';
                if (exportResultSummary) {
                    exportResultSummary.textContent = `${successCount} archivo(s) procesados localmente en formato DOCX.`;
                }
                if (exportResultPath && downloadLabel) {
                    exportResultPath.textContent = `Descarga: ${downloadLabel}`;
                    exportResultPath.classList.add('visible');
                }
            }

            processBtn.disabled = false;
            processBtn.innerHTML = '<span>INICIAR PROCESO</span><i class="fa-solid fa-play"></i>';
        });
    }

    // === PAPER SELECTOR ===
    document.querySelectorAll('.paper-card').forEach(card => {
        card.addEventListener('click', () => {
            document.querySelectorAll('.paper-card').forEach(c => c.classList.remove('active'));
            card.classList.add('active');
            paperSize = card.getAttribute('data-value');
            Object.keys(imageSlots).forEach(k => updateSlotMetaDisplay(k));
            updateMarginsPreview();
        });
    });

    // === COVER PREVIEW LOGIC ===
    function updateCoverPreview() {
        const titleEl = document.getElementById('coverPreviewTitle');
        const guideEl = document.getElementById('coverPreviewGuide');
        const bgEl = document.getElementById('coverPreviewBg');
        const posLabel = document.getElementById('coverPosYLabel');
        if (!titleEl) return;

        const font = document.getElementById('cfgCoverFont')?.value || 'Calibri';
        const size = parseInt(document.getElementById('cfgCoverFontSize')?.value || '36', 10);
        const color = document.getElementById('cfgCoverColor')?.value || '#000000';
        const align = document.getElementById('cfgCoverAlign')?.value || 'center';
        const bold = document.getElementById('cfgCoverBold')?.checked || false;
        const italic = document.getElementById('cfgCoverItalic')?.checked || false;
        const posY = parseInt(document.getElementById('cfgCoverPosY')?.value || '55', 10);
        const posX = parseInt(document.getElementById('cfgCoverPosX')?.value || '50', 10);
        const widthPct = parseInt(document.getElementById('cfgCoverWidth')?.value || '80', 10);

        // Scale font size for preview (real 36pt -> ~11px in mini)
        const scaledSize = Math.max(8, Math.min(16, Math.round(size / 3.2)));

        titleEl.style.fontFamily = font + ', sans-serif';
        titleEl.style.fontSize = scaledSize + 'px';
        titleEl.style.color = color;
        titleEl.style.textAlign = align;
        titleEl.style.fontWeight = bold ? '700' : '400';
        titleEl.style.fontStyle = italic ? 'italic' : 'normal';
        titleEl.style.top = posY + '%';
        // In Word, posY% dictates the top edge (space_before), so we remove vertical centering
        titleEl.style.transform = 'translate(-50%, 0)';

        // Width and X position
        const w = widthPct;
        titleEl.style.width = w + '%';
        titleEl.style.left = posX + '%';
        titleEl.style.right = 'auto';

        if (guideEl) {
            guideEl.style.top = posY + '%';
        }
        if (posLabel) {
            posLabel.textContent = posY;
        }
        const posXLabel = document.getElementById('coverPosXLabel');
        if (posXLabel) posXLabel.textContent = posX;
        const widthLabel = document.getElementById('coverWidthLabel');
        if (widthLabel) widthLabel.textContent = widthPct;

        // Sync cover image from sidebar thumbnail
        if (bgEl) {
            const coverThumbEl = document.getElementById('coverThumb');
            if (coverThumbEl && coverThumbEl.classList.contains('has-image')) {
                bgEl.style.backgroundImage = coverThumbEl.style.backgroundImage;
            } else {
                bgEl.style.backgroundImage = 'none';
            }
        }
    }

    // Cover preview live listeners
    const coverPreviewInputs = ['cfgCoverFont', 'cfgCoverFontSize', 'cfgCoverColor', 'cfgCoverColorHex',
        'cfgCoverAlign', 'cfgCoverBold', 'cfgCoverItalic', 'cfgCoverPosY', 'cfgCoverPosX', 'cfgCoverWidth'];
    coverPreviewInputs.forEach(id => {
        const el = document.getElementById(id);
        if (el) {
            el.addEventListener('input', updateCoverPreview);
            el.addEventListener('change', updateCoverPreview);
        }
    });

    // Position slider label sync
    ['cfgCoverPosY:coverPosYLabel', 'cfgCoverPosX:coverPosXLabel', 'cfgCoverWidth:coverWidthLabel',
     'cfgCoverPosYLand:coverPosYLandLabel', 'cfgCoverPosXLand:coverPosXLandLabel', 'cfgCoverWidthLand:coverWidthLandLabel'].forEach(pair => {
        const [sliderId, labelId] = pair.split(':');
        const slider = document.getElementById(sliderId);
        if (slider) {
            slider.addEventListener('input', () => {
                const lbl = document.getElementById(labelId);
                if (lbl) lbl.textContent = slider.value;
            });
        }
    });

    // Cover Position Sub-tabs (Modal)
    const btnCoverPosVert = document.getElementById('btnCoverPosVert');
    const btnCoverPosLand = document.getElementById('btnCoverPosLand');
    const coverPosVert = document.getElementById('coverPosVerticalControls');
    const coverPosLand = document.getElementById('coverPosHorizontalControls');
    if (btnCoverPosVert && btnCoverPosLand) {
        btnCoverPosVert.addEventListener('click', () => {
            btnCoverPosVert.classList.add('active');
            btnCoverPosLand.classList.remove('active');
            btnCoverPosVert.style.background = 'var(--primary, #5b8fff)';
            btnCoverPosVert.style.color = '#fff';
            btnCoverPosLand.style.background = 'transparent';
            btnCoverPosLand.style.color = 'var(--text-muted, #888)';
            if (coverPosVert) coverPosVert.style.display = 'block';
            if (coverPosLand) coverPosLand.style.display = 'none';
        });
        btnCoverPosLand.addEventListener('click', () => {
            btnCoverPosLand.classList.add('active');
            btnCoverPosVert.classList.remove('active');
            btnCoverPosLand.style.background = 'var(--primary, #5b8fff)';
            btnCoverPosLand.style.color = '#fff';
            btnCoverPosVert.style.background = 'transparent';
            btnCoverPosVert.style.color = 'var(--text-muted, #888)';
            if (coverPosLand) coverPosLand.style.display = 'block';
            if (coverPosVert) coverPosVert.style.display = 'none';
        });
    }

    // Margins Sub-tabs (Modal)
    const btnMarginsVert = document.getElementById('btnMarginsVert');
    const btnMarginsLand = document.getElementById('btnMarginsLand');
    const marginsVert = document.getElementById('marginsVerticalControls');
    const marginsLand = document.getElementById('marginsHorizontalControls');
    if (btnMarginsVert && btnMarginsLand) {
        btnMarginsVert.addEventListener('click', () => {
            btnMarginsVert.classList.add('active');
            btnMarginsLand.classList.remove('active');
            btnMarginsVert.style.background = 'var(--primary, #5b8fff)';
            btnMarginsVert.style.color = '#fff';
            btnMarginsLand.style.background = 'transparent';
            btnMarginsLand.style.color = 'var(--text-muted, #888)';
            if (marginsVert) marginsVert.style.display = 'block';
            if (marginsLand) marginsLand.style.display = 'none';
            updateMarginsPreview();
        });
        btnMarginsLand.addEventListener('click', () => {
            btnMarginsLand.classList.add('active');
            btnMarginsVert.classList.remove('active');
            btnMarginsLand.style.background = 'var(--primary, #5b8fff)';
            btnMarginsLand.style.color = '#fff';
            btnMarginsVert.style.background = 'transparent';
            btnMarginsVert.style.color = 'var(--text-muted, #888)';
            if (marginsLand) marginsLand.style.display = 'block';
            if (marginsVert) marginsVert.style.display = 'none';
            updateMarginsPreview();
        });
    }

    // === DRAG TITLE IN PREVIEW (X + Y) ===
    const coverPreview = document.getElementById('coverMiniPreview');
    const coverTitle = document.getElementById('coverPreviewTitle');
    if (coverPreview && coverTitle) {
        let isDragging = false;

        coverTitle.addEventListener('mousedown', (e) => {
            e.preventDefault();
            isDragging = true;
            coverTitle.style.transition = 'none';
            const guideEl = document.getElementById('coverPreviewGuide');
            if (guideEl) guideEl.style.transition = 'none';
        });

        document.addEventListener('mousemove', (e) => {
            if (!isDragging) return;
            const rect = coverPreview.getBoundingClientRect();
            const relY = e.clientY - rect.top;
            const relX = e.clientX - rect.left;
            let pctY = Math.round((relY / rect.height) * 100);
            let pctX = Math.round((relX / rect.width) * 100);
            pctY = Math.max(10, Math.min(90, pctY));
            pctX = Math.max(10, Math.min(90, pctX));

            const sliderY = document.getElementById('cfgCoverPosY');
            if (sliderY) sliderY.value = pctY;
            const lblY = document.getElementById('coverPosYLabel');
            if (lblY) lblY.textContent = pctY;

            const sliderX = document.getElementById('cfgCoverPosX');
            if (sliderX) sliderX.value = pctX;
            const lblX = document.getElementById('coverPosXLabel');
            if (lblX) lblX.textContent = pctX;

            coverTitle.style.top = pctY + '%';
            coverTitle.style.left = pctX + '%';
            const guideEl = document.getElementById('coverPreviewGuide');
            if (guideEl) guideEl.style.top = pctY + '%';
        });

        document.addEventListener('mouseup', () => {
            if (isDragging) {
                isDragging = false;
                coverTitle.style.transition = '';
                const guideEl = document.getElementById('coverPreviewGuide');
                if (guideEl) guideEl.style.transition = '';
            }
        });
    }

    // === MARGINS PREVIEW LOGIC ===
    function updateMarginsPreview() {
        const isLand = document.getElementById('btnMarginsLand')?.classList.contains('active');
        
        // Dynamic paper dimensions (cm)
        const curPaper = (typeof paperSize !== 'undefined' && paperSize) ? paperSize : 'letter';
        const paperMap = {
            'letter': { w: 21.59, h: 27.94 },
            'a4': { w: 21.0, h: 29.7 },
            'legal': { w: 21.59, h: 35.56 },
            'oficio': { w: 21.59, h: 33.0 }
        };
        const pDims = paperMap[curPaper] || paperMap['letter'];
        const pageW = isLand ? pDims.h : pDims.w;
        const pageH = isLand ? pDims.w : pDims.h;

        const parseNum = (id, def) => {
            const el = document.getElementById(id);
            if (!el || el.value === undefined || el.value === null || String(el.value).trim() === '') return def;
            const s = String(el.value).trim().replace(',', '.');
            if (s.toLowerCase() === 'auto') return null;
            const n = parseFloat(s);
            return isNaN(n) ? def : n;
        };

        const reqTop = parseNum(isLand ? 'cfgMarginTopLand' : 'cfgMarginTop', isLand ? 3.0 : 3.7);
        const reqBottom = parseNum(isLand ? 'cfgMarginBottomLand' : 'cfgMarginBottom', 3.0);
        const reqLeft = parseNum(isLand ? 'cfgMarginLeftLand' : 'cfgMarginLeft', 3.0);
        const reqRight = parseNum(isLand ? 'cfgMarginRightLand' : 'cfgMarginRight', 3.0);

        // Get actual asset metadata for active orientation
        const hdrSlot = isLand ? 'header_landscape' : 'header';
        const ftrSlot = isLand ? 'footer_landscape' : 'footer';
        const hdrMeta = currentAssetsMeta[hdrSlot];
        const ftrMeta = currentAssetsMeta[ftrSlot];

        // Dynamic visual physical heights (cm)
        let hdrVisualCm = 0;
        let hdrOrigCm = 0;
        if (hdrMeta && hdrMeta.width > 0) {
            hdrVisualCm = +(pageW * (hdrMeta.trimmed_height || hdrMeta.height) / hdrMeta.width).toFixed(2);
            hdrOrigCm = +(pageW * hdrMeta.height / hdrMeta.width).toFixed(2);
        } else {
            hdrVisualCm = isLand ? 3.75 : 3.31;
            hdrOrigCm = hdrVisualCm;
        }

        let ftrVisualCm = 0;
        let ftrOrigCm = 0;
        if (ftrMeta && ftrMeta.width > 0) {
            ftrVisualCm = +(pageW * (ftrMeta.trimmed_height || ftrMeta.height) / ftrMeta.width).toFixed(2);
            ftrOrigCm = +(pageW * ftrMeta.height / ftrMeta.width).toFixed(2);
        } else {
            ftrVisualCm = isLand ? 0.46 : 0.42;
            ftrOrigCm = ftrVisualCm;
        }

        const hdrGap = parseNum(isLand ? 'cfgHeaderGapLand' : 'cfgHeaderGap', 0.3);
        const ftrGap = parseNum(isLand ? 'cfgFooterGapLand' : 'cfgFooterGap', 0.4);

        const safeTop = parseNum(isLand ? 'cfgSafeTopLand' : 'cfgSafeTop', null);
        const safeBot = parseNum(isLand ? 'cfgSafeBottomLand' : 'cfgSafeBottom', null);

        const protectHf = document.getElementById('cfgProtectHeaderFooter') ? document.getElementById('cfgProtectHeaderFooter').checked : true;

        // Calculate minimum safe areas according to Section 9 rules
        let minTop = +(hdrVisualCm + hdrGap).toFixed(2);
        let reasonTop = `encabezado visual (${hdrVisualCm.toFixed(2)} cm + ${hdrGap.toFixed(2)} cm sep)`;
        let safeTopWarning = false;

        if (safeTop !== null) {
            minTop = +(safeTop + hdrGap).toFixed(2);
            reasonTop = `área segura personalizada (${safeTop.toFixed(2)} cm + ${hdrGap.toFixed(2)} cm sep)`;
            if (safeTop < hdrVisualCm) {
                safeTopWarning = true;
            }
        }

        const footerDistCm = +(ftrVisualCm + ftrGap).toFixed(2);
        let minBot = +(footerDistCm + 0.5).toFixed(2);
        let reasonBot = `pie institucional (${footerDistCm.toFixed(2)} cm dist + 0.5 cm sep)`;

        if (safeBot !== null) {
            minBot = +(safeBot + ftrGap).toFixed(2);
            reasonBot = `área segura inferior (${safeBot.toFixed(2)} cm + ${ftrGap.toFixed(2)} cm sep)`;
        }

        // Effective margins applied
        const effTop = protectHf ? Math.max(reqTop, minTop) : reqTop;
        const effBottom = protectHf ? Math.max(reqBottom, minBot) : reqBottom;
        const effLeft = reqLeft;
        const effRight = reqRight;

        // Available content area
        const availW = +(pageW - effLeft - effRight).toFixed(2);
        const availH = +(pageH - effTop - effBottom).toFixed(2);

        const topPct = (effTop / pageH * 100).toFixed(1);
        const bottomPct = (effBottom / pageH * 100).toFixed(1);
        const leftPct = (effLeft / pageW * 100).toFixed(1);
        const rightPct = (effRight / pageW * 100).toFixed(1);

        const previewBox = document.getElementById('marginsMiniPreview');
        if (previewBox) {
            previewBox.style.aspectRatio = `${pageW} / ${pageH}`;
        }

        const zt = document.getElementById('marginZoneTop');
        const zb = document.getElementById('marginZoneBottom');
        const zl = document.getElementById('marginZoneLeft');
        const zr = document.getElementById('marginZoneRight');
        const cz = document.getElementById('marginContentZone');

        if (zt) zt.style.height = topPct + '%';
        if (zb) zb.style.height = bottomPct + '%';
        if (zl) zl.style.width = leftPct + '%';
        if (zr) zr.style.width = rightPct + '%';

        if (cz) {
            cz.style.top = topPct + '%';
            cz.style.bottom = bottomPct + '%';
            cz.style.left = leftPct + '%';
            cz.style.right = rightPct + '%';
        }

        // Labels on preview box
        const lt = document.getElementById('mlTop');
        const lb = document.getElementById('mlBottom');
        const ll = document.getElementById('mlLeft');
        const lr = document.getElementById('mlRight');
        if (lt) {
            lt.innerHTML = (effTop > reqTop && protectHf) 
                ? `${effTop.toFixed(2)} <small style="color:#10b981;" title="Solicitado: ${reqTop.toFixed(2)}cm">[Prot]</small>` 
                : reqTop.toFixed(2);
        }
        if (lb) {
            lb.innerHTML = (effBottom > reqBottom && protectHf) 
                ? `${effBottom.toFixed(2)} <small style="color:#10b981;" title="Solicitado: ${reqBottom.toFixed(2)}cm">[Prot]</small>` 
                : reqBottom.toFixed(2);
        }
        if (ll) ll.textContent = reqLeft.toFixed(2);
        if (lr) lr.textContent = reqRight.toFixed(2);

        // Sync header/footer images from sidebar
        const headerPreview = document.getElementById('marginPreviewHeader');
        const footerPreview = document.getElementById('marginPreviewFooter');
        const headerThumb = document.getElementById(isLand ? 'headerLandThumb' : 'headerThumb');
        const footerThumb = document.getElementById(isLand ? 'footerLandThumb' : 'footerThumb');

        if (headerPreview && headerThumb && headerThumb.classList.contains('has-image')) {
            headerPreview.style.backgroundImage = headerThumb.style.backgroundImage;
            headerPreview.style.height = (hdrVisualCm / pageH * 100).toFixed(1) + '%';
        } else if (headerPreview) {
            headerPreview.style.backgroundImage = 'none';
        }
        if (footerPreview && footerThumb && footerThumb.classList.contains('has-image')) {
            footerPreview.style.backgroundImage = footerThumb.style.backgroundImage;
            footerPreview.style.height = (ftrVisualCm / pageH * 100).toFixed(1) + '%';
        } else if (footerPreview) {
            footerPreview.style.backgroundImage = 'none';
        }

        // Status Card: Distinguish clearly between requested and effective margins
        const statusBox = document.getElementById('marginEffectiveStatus');
        if (statusBox) {
            const orientLabel = isLand ? 'Horizontal' : 'Vertical';
            let topMsg = (effTop > reqTop && protectHf)
                ? `<span style="color:#10b981;"><b>${effTop.toFixed(2)} cm</b></span> (Solicitado: ${reqTop.toFixed(2)} cm, ajustado por ${reasonTop})`
                : `<b>${reqTop.toFixed(2)} cm</b> (Respetado sin ajuste)`;
            let botMsg = (effBottom > reqBottom && protectHf)
                ? `<span style="color:#10b981;"><b>${effBottom.toFixed(2)} cm</b></span> (Solicitado: ${reqBottom.toFixed(2)} cm, ajustado por ${reasonBot})`
                : `<b>${reqBottom.toFixed(2)} cm</b> (Respetado sin ajuste)`;
            let protBadge = protectHf
                ? `<span style="color:#10b981; font-weight:700;"><i class="fa-solid fa-shield-check"></i> Activa</span>`
                : `<span style="color:#f59e0b; font-weight:700;"><i class="fa-solid fa-triangle-exclamation"></i> Inactiva (Márgenes manuales directos)</span>`;

            let warningHtml = '';
            if (safeTopWarning && protectHf) {
                warningHtml = `
                    <div style="margin-top:6px; padding:4px 8px; background:rgba(245,158,11,0.15); border:1px solid #f59e0b; border-radius:4px; color:#f59e0b; font-size:10px;">
                        <i class="fa-solid fa-triangle-exclamation"></i> <b>Advertencia:</b> El área segura (${safeTop.toFixed(2)} cm) es menor que la altura visual del encabezado (${hdrVisualCm.toFixed(2)} cm). El texto podría superponerse con los gráficos decorativos.
                    </div>
                `;
            }

            statusBox.innerHTML = `
                <div style="font-weight:700; margin-bottom:5px; color:var(--text-color, #e0e0e0); display:flex; justify-content:space-between; align-items:center;">
                    <span>Márgenes Efectivos (${orientLabel} — Papel ${curPaper.toUpperCase()} ${pageW}×${pageH} cm):</span>
                    <span>${protBadge}</span>
                </div>
                <div style="display:grid; grid-template-columns:1fr 1fr; gap:4px; font-size:11px; margin-bottom:4px;">
                    <div>• Altura física encabezado: <b>${hdrVisualCm.toFixed(2)} cm</b></div>
                    <div>• Altura física pie: <b>${ftrVisualCm.toFixed(2)} cm</b></div>
                    <div>• Margen Superior: ${topMsg}</div>
                    <div>• Margen Inferior: ${botMsg}</div>
                    <div>• Distancia Pie (w:footer): <b>${footerDistCm.toFixed(2)} cm</b></div>
                    <div>• Área disponible para texto: <b>${availW.toFixed(2)} × ${availH.toFixed(2)} cm</b></div>
                </div>
                ${warningHtml}
            `;
        }
    }

    // Margins preview listeners (both vertical and landscape inputs)
    [
        'cfgMarginTop', 'cfgMarginBottom', 'cfgMarginLeft', 'cfgMarginRight',
        'cfgMarginTopLand', 'cfgMarginBottomLand', 'cfgMarginLeftLand', 'cfgMarginRightLand',
        'cfgSafeTop', 'cfgSafeBottom', 'cfgHeaderGap', 'cfgFooterGap',
        'cfgSafeTopLand', 'cfgSafeBottomLand', 'cfgHeaderGapLand', 'cfgFooterGapLand'
    ].forEach(id => {
        const el = document.getElementById(id);
        if (el) {
            el.addEventListener('input', updateMarginsPreview);
            el.addEventListener('change', updateMarginsPreview);
        }
    });

    const chkProtect = document.getElementById('cfgProtectHeaderFooter');
    if (chkProtect) {
        chkProtect.addEventListener('change', updateMarginsPreview);
    }

    // === TAB SWITCH — refresh previews ===
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.addEventListener('click', () => {
            const target = btn.getAttribute('data-tab');
            if (target === 'tab-cover') setTimeout(updateCoverPreview, 50);
            if (target === 'tab-margins') setTimeout(updateMarginsPreview, 50);
            if (target === 'tab-tables') setTimeout(updateTablePreview, 50);
        });
    });

    // Initial render
    updateCoverPreview();
    updateMarginsPreview();

    // === UTILS ===
    function log(msg, type = 'info') {
        if (!consoleLogs) { console.log(`[${type}] ${msg}`); return; }
        const div = document.createElement('div');
        div.className = `log-item ${type}`;
        const time = new Date().toLocaleTimeString();
        div.innerText = `[${time}] ${msg}`;
        consoleLogs.appendChild(div);
        consoleLogs.scrollTop = consoleLogs.scrollHeight;
        // Also append to debug console
        const dl = document.getElementById('debugLog');
        if (dl) {
            dl.textContent += `[${time}] [${type.toUpperCase()}] ${msg}\n`;
            dl.scrollTop = dl.scrollHeight;
        }
    }
});
