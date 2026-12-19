const MM_PER_INCH = 25.4;
const INFINITE_HEIGHT_CAP_MM = 20000;

class SheetBuilder {
    constructor() {
        this.images = [];
        this.layout = [];
        this.selectedImages = new Set();
        this.lastSelectedId = null;
        this._boxSelectState = null;
        this.isRatioLocked = true;
        this.bulkAspectRatio = null;
        this.lastPreviewParams = null;
        this._previewRerenderTimer = null;
        // UI unit for all length inputs/labels. Internally we store and compute in mm.
        this.unit = 'mm';
        this._exportState = {
            inProgress: false,
            abortController: null
        };
        this._uploadFeedback = {
            token: 0,
            hideTimer: null
        };
        this.initializeEventListeners();
        this.ensureDefaultPaperSettings();
        this.initializeUnits();
        this.initializeDpiSettings();
        this.updateImagesWindowState();
    }

    getImagesWindowEl() {
        return document.getElementById('imagesWindow') || document.querySelector('.file-upload');
    }

    updateImagesWindowState() {
        const win = this.getImagesWindowEl();
        if (!win) return;
        win.classList.toggle('has-images', this.images.length > 0);
    }

    isInteractiveTarget(target) {
        if (!target) return false;
        const el = target.closest?.('input, button, label, select, textarea, a');
        return Boolean(el);
    }

    setImageSelected(id, selected) {
        const tile = document.querySelector(`[data-id="${id}"]`);
        if (selected) {
            this.selectedImages.add(id);
            if (tile) tile.classList.add('selected');
        } else {
            this.selectedImages.delete(id);
            if (tile) tile.classList.remove('selected');
        }
    }

    clearSelection() {
        for (const id of Array.from(this.selectedImages)) {
            this.setImageSelected(id, false);
        }
    }

    applySelectionSet(nextSet) {
        const next = nextSet instanceof Set ? nextSet : new Set(nextSet);
        for (const img of this.images) {
            this.setImageSelected(img.id, next.has(img.id));
        }
    }

    getUploadStatusEl() {
        return document.getElementById('uploadStatus');
    }

    setUploadStatus(text, { visible } = {}) {
        const el = this.getUploadStatusEl();
        if (!el) return;
        if (typeof text === 'string') {
            el.textContent = text;
        }
        if (typeof visible === 'boolean') {
            el.hidden = !visible;
        }
    }

    getExportUi() {
        return {
            overlay: document.getElementById('exportOverlay'),
            status: document.getElementById('exportStatus'),
            bar: document.getElementById('exportProgressBar'),
            text: document.getElementById('exportProgressText'),
            cancelBtn: document.getElementById('cancelExport')
        };
    }

    setExportOverlayVisible(visible) {
        const { overlay } = this.getExportUi();
        if (!overlay) return;
        overlay.classList.toggle('hidden', !visible);
    }

    setExportProgress(current, total, statusText) {
        const { status, bar, text } = this.getExportUi();
        const safeTotal = Math.max(1, Number.isFinite(total) ? total : 1);
        const safeCurrent = Math.min(safeTotal, Math.max(0, Number.isFinite(current) ? current : 0));
        const percent = Math.round((safeCurrent / safeTotal) * 100);
        if (status && typeof statusText === 'string') status.textContent = statusText;
        if (bar) bar.style.width = `${percent}%`;
        if (text) text.textContent = `${percent}%`;
    }

    cancelExport() {
        if (!this._exportState?.inProgress) return;
        const { cancelBtn } = this.getExportUi();
        if (cancelBtn) {
            cancelBtn.disabled = true;
            cancelBtn.textContent = 'Canceling…';
        }
        try {
            this._exportState.abortController?.abort();
        } catch {
            // ignore
        }
    }

    getPaperSizePresetsMm() {
        return {
            a4: { width: 210, height: 297, label: 'A4' },
            a3: { width: 297, height: 420, label: 'A3' },
            a5: { width: 148, height: 210, label: 'A5' },
            letter: { width: 216, height: 279, label: 'Letter' },
            legal: { width: 216, height: 356, label: 'Legal' },
            tabloid: { width: 279, height: 432, label: 'Tabloid' },
            photo4x6: { width: 102, height: 152, label: 'Photo 4×6' },
            photo5x7: { width: 127, height: 178, label: 'Photo 5×7' },
            photo8x10: { width: 203, height: 254, label: 'Photo 8×10' }
        };
    }

    getUnitLabel() {
        return this.unit === 'in' ? 'in' : 'mm';
    }

    mmToDisplay(mm) {
        if (!Number.isFinite(mm)) return NaN;
        return this.unit === 'in' ? (mm / MM_PER_INCH) : mm;
    }

    displayToMm(value) {
        if (!Number.isFinite(value)) return NaN;
        return this.unit === 'in' ? (value * MM_PER_INCH) : value;
    }

    formatLengthValue(mm) {
        const displayValue = this.mmToDisplay(mm);
        if (!Number.isFinite(displayValue)) return '';
        const decimals = this.unit === 'in' ? 2 : 1;
        return displayValue.toFixed(decimals);
    }

    formatSizePair(mmW, mmH) {
        return `${this.formatLengthValue(mmW)}×${this.formatLengthValue(mmH)}${this.getUnitLabel()}`;
    }

    parseLengthFromInputValue(raw) {
        const num = parseFloat(raw);
        if (!Number.isFinite(num)) return NaN;
        return this.displayToMm(num);
    }

    readLengthInputMm(el) {
        if (!el) return NaN;
        return this.parseLengthFromInputValue(el.value);
    }

    writeLengthInputFromMm(el, mm) {
        if (!el) return;
        if (!Number.isFinite(mm)) {
            el.value = '';
            return;
        }
        el.value = this.formatLengthValue(mm);
    }

    syncLengthInputAttributes(el) {
        if (!el) return;
        const baseMinMm = parseFloat(el.dataset.minMm);
        const baseStepMm = parseFloat(el.dataset.stepMm);

        if (Number.isFinite(baseMinMm)) {
            const minDisplay = this.mmToDisplay(baseMinMm);
            if (Number.isFinite(minDisplay)) el.min = String(minDisplay);
        }
        if (Number.isFinite(baseStepMm)) {
            const stepDisplay = this.mmToDisplay(baseStepMm);
            if (Number.isFinite(stepDisplay)) el.step = String(stepDisplay);
        }
    }

    syncAllLengthInputsAttributes() {
        const ids = ['paperWidth', 'paperHeight', 'outerMargin', 'innerMargin', 'bleedMargin', 'bulkWidth', 'bulkHeight'];
        for (const id of ids) {
            this.syncLengthInputAttributes(document.getElementById(id));
        }
        document.querySelectorAll('.image-config input[data-min-mm][data-step-mm]').forEach((el) => this.syncLengthInputAttributes(el));
    }

    getBleedSettingsMm() {
        const enabled = Boolean(document.getElementById('bleedLinesEnabled')?.checked);
        const marginMm = this.readLengthInputMm(document.getElementById('bleedMargin'));
        const safeMargin = Number.isFinite(marginMm) ? Math.max(0, marginMm) : 0;
        return {
            enabled,
            marginMm: enabled ? safeMargin : 0
        };
    }

    initializeDpiSettings() {
        const dpiEl = document.getElementById('sourceDpi');
        const modeEls = Array.from(document.querySelectorAll('input[name="sizeMode"]'));
        try {
            const savedDpi = parseFloat(localStorage.getItem('sheetbuilder_source_dpi'));
            if (dpiEl && Number.isFinite(savedDpi)) dpiEl.value = String(savedDpi);
            let savedMode = localStorage.getItem('sheetbuilder_size_mode');
            // Older versions stored a "use file DPI" checkbox instead of a mode.
            if (savedMode === null && localStorage.getItem('sheetbuilder_use_file_dpi') === '0') savedMode = 'pixels';
            const match = modeEls.find(el => el.value === savedMode);
            if (match) match.checked = true;
        } catch {
            // localStorage may be unavailable (private mode); defaults are fine.
        }

        const save = () => {
            const { dpi, useFileDpi } = this.getSourceDpiSettings();
            if (dpiEl) dpiEl.value = String(dpi);
            try {
                localStorage.setItem('sheetbuilder_source_dpi', String(dpi));
                localStorage.setItem('sheetbuilder_size_mode', useFileDpi ? 'file' : 'pixels');
            } catch {
                // ignore
            }
            this.updateSizeModeHint();
        };
        if (dpiEl) {
            dpiEl.addEventListener('change', save);
            dpiEl.addEventListener('input', () => this.updateSizeModeHint());
        }
        const applyBox = document.getElementById('sizeModeApply');
        const applyBtn = document.getElementById('sizeModeApplyBtn');
        modeEls.forEach(el => el.addEventListener('change', () => {
            save();
            // Offer to re-size images that are already on the list, right where the setting was changed.
            if (applyBox) applyBox.hidden = !(this.images && this.images.length > 0);
        }));
        if (applyBtn) applyBtn.addEventListener('click', () => {
            this.sizeImagesFromPixels({ all: true });
            if (applyBox) applyBox.hidden = true;
        });
        this.updateSizeModeHint();
    }

    getSourceDpiSettings() {
        const raw = parseFloat(document.getElementById('sourceDpi')?.value);
        const dpi = Number.isFinite(raw) ? Math.min(2400, Math.max(50, Math.round(raw))) : 300;
        const modeEl = document.querySelector('input[name="sizeMode"]:checked');
        return { dpi, useFileDpi: modeEl ? modeEl.value !== 'pixels' : true };
    }

    // Plain-language explanation under the sizing setting, matching the chosen mode.
    updateSizeModeHint() {
        const hint = document.getElementById('sizeModeHint');
        const dpiLabel = document.getElementById('sourceDpiLabel');
        const { dpi, useFileDpi } = this.getSourceDpiSettings();
        const inches = this.unit === 'in';
        const exampleIn = 3000 / dpi;
        const example = inches
            ? `${Number(exampleIn.toFixed(2))} in`
            : `${Math.round(exampleIn * 25.4)} mm`;
        const saved = inches ? '4 in wide stays 4 in' : '100 mm wide stays 100 mm';
        if (dpiLabel) dpiLabel.textContent = useFileDpi ? 'If a file has no size saved, use' : 'Pixels per inch';
        if (hint) {
            hint.textContent = useFileDpi
                ? `${saved}, whatever the resolution. Files with no size saved are flagged on their tile.`
                : `3000 px at ${dpi} DPI = ${example}.`;
        }
        document.querySelectorAll('.size-mode-option').forEach(opt => {
            const input = opt.querySelector('input');
            opt.classList.toggle('is-checked', Boolean(input?.checked));
        });
    }

    // DPI used to turn an image's pixels into a print size.
    resolveImageDpi(image) {
        const { dpi, useFileDpi } = this.getSourceDpiSettings();
        if (useFileDpi && Number.isFinite(image.fileDpi) && image.fileDpi > 0) return image.fileDpi;
        return dpi;
    }

    // Largest box (mm) an image can occupy on the current sheet, or null if paper settings are invalid.
    getMaxImageBoxMm() {
        const { paperWidth, paperHeight, outerMargin } = this.getPaperSettingsMm();
        if (this.getPaperSettingsIssue(paperWidth, paperHeight, outerMargin)) return null;
        const { marginMm: bleedMm } = this.getBleedSettingsMm();
        const w = paperWidth - (2 * outerMargin) - (2 * bleedMm);
        const h = this.isInfiniteHeight() ? Infinity : paperHeight - (2 * outerMargin) - (2 * bleedMm);
        if (!(w > 0) || !(h > 0)) return null;
        const allowRotation = document.getElementById('rotateImages')?.checked ?? true;
        return { w, h, allowRotation };
    }

    // Print size (mm) from pixels ÷ DPI, scaled down proportionally if it can't fit the sheet.
    computeSizeFromPixels(image) {
        const pxW = Number(image.originalWidth) || 0;
        const pxH = Number(image.originalHeight) || 0;
        if (!(pxW > 0) || !(pxH > 0)) {
            const ratio = image.aspectRatio > 0 ? image.aspectRatio : 1;
            return { width: 50, height: 50 / ratio, fitted: false };
        }

        const dpi = this.resolveImageDpi(image);
        const { useFileDpi } = this.getSourceDpiSettings();
        const fromFile = useFileDpi && Number.isFinite(image.fileDpi) && image.fileDpi > 0;
        let width = (pxW / dpi) * 25.4;
        let height = (pxH / dpi) * 25.4;
        let fitted = false;

        const box = this.getMaxImageBoxMm();
        if (box) {
            const scaleFor = (bw, bh) => Math.min(1, bw / width, bh / height);
            let scale = scaleFor(box.w, box.h);
            if (box.allowRotation) scale = Math.max(scale, scaleFor(box.h, box.w));
            if (scale < 1) {
                // Tiny safety factor so float rounding never trips the "too large" check.
                scale *= 0.99999;
                width *= scale;
                height *= scale;
                fitted = true;
            }
        }
        // Remembered so the tile can explain an automatic size until the user changes it.
        image.autoSize = { width, height, fitted, guessed: useFileDpi && !fromFile };
        return { width, height, fitted };
    }

    // DPI the image will actually print at, at its current size (worst axis).
    getEffectiveDpi(image) {
        const pxW = Number(image.originalWidth) || 0;
        const pxH = Number(image.originalHeight) || 0;
        if (!(pxW > 0) || !(pxH > 0) || !(image.width > 0) || !(image.height > 0)) return null;
        return Math.min(pxW / (image.width / 25.4), pxH / (image.height / 25.4));
    }

    updateDpiBadge(image) {
        const config = document.querySelector(`[data-id="${image.id}"]`);
        const badge = config?.querySelector('.dpi-badge');
        if (!badge) return;

        const dpi = this.getEffectiveDpi(image);
        if (!dpi) {
            badge.hidden = true;
            return;
        }
        this.updateSizeNoteBadge(image, config);
        const rounded = Math.round(dpi);
        badge.hidden = false;
        badge.textContent = `${rounded} DPI`;
        badge.classList.toggle('dpi-low', rounded < 150);
        badge.classList.toggle('dpi-mid', rounded >= 150 && rounded < 200);
        let hint = '';
        if (rounded < 150) hint = ' May print blurry: make it smaller or use a higher-resolution file.';
        else if (rounded < 200) hint = ' Acceptable, but may look soft up close.';
        badge.title = `${image.originalWidth}×${image.originalHeight} px printed at this size ≈ ${rounded} DPI.${hint}`;
    }

    // Small tag on the tile when the automatic size needs a second look.
    updateSizeNoteBadge(image, config) {
        const note = config?.querySelector('.size-note-badge');
        if (!note) return;
        const auto = image.autoSize;
        const untouched = auto
            && Math.abs(image.width - auto.width) < 0.01
            && Math.abs(image.height - auto.height) < 0.01;
        let text = '';
        let title = '';
        let kind = '';
        if (untouched && auto.guessed) {
            text = 'No size in file';
            kind = 'guessed';
            title = `This file doesn't say how big it should print, so it was sized at ${this.getSourceDpiSettings().dpi} DPI. Check the size.`;
        } else if (untouched && auto.fitted) {
            text = 'Shrunk to fit';
            kind = 'fitted';
            title = 'This image was bigger than the sheet, so it was scaled down to fit.';
        }
        note.hidden = !text;
        note.textContent = text;
        note.title = title;
        note.dataset.kind = kind;
    }

    flashUploadStatus(text, durationMs = 2500) {
        this._uploadFeedback.token += 1;
        const token = this._uploadFeedback.token;
        if (this._uploadFeedback.hideTimer) window.clearTimeout(this._uploadFeedback.hideTimer);
        this.setUploadStatus(text, { visible: true });
        this._uploadFeedback.hideTimer = window.setTimeout(() => {
            if (this._uploadFeedback.token !== token) return;
            this.setUploadStatus('', { visible: false });
        }, durationMs);
    }

    // Reset selected images (or all, if none are selected) to their automatic size.
    sizeImagesFromPixels({ all = false } = {}) {
        if (!this.images || this.images.length === 0) {
            this.showInfoModal('Add some images first.');
            return;
        }

        const useSelection = !all && this.selectedImages.size > 0;
        const targets = useSelection
            ? this.images.filter(img => this.selectedImages.has(img.id))
            : this.images;

        let fitted = 0;
        for (const img of targets) {
            const size = this.computeSizeFromPixels(img);
            img.width = size.width;
            img.height = size.height;
            if (size.fitted) fitted += 1;
            this.updateImageConfigDisplay(img);
            this.validateImageInRealTime(img);
        }

        this.markLayoutStale();

        const n = targets.length;
        const scope = useSelection ? `${n} selected image${n === 1 ? '' : 's'}` : `all ${n} image${n === 1 ? '' : 's'}`;
        const fittedNote = fitted > 0 ? ` ${fitted} scaled down to fit the sheet.` : '';
        const how = this.getSourceDpiSettings().useFileDpi ? 'to their saved file size' : 'from pixels';
        this.flashUploadStatus(`Reset ${scope} ${how}.${fittedNote}`, fitted > 0 ? 4000 : 2500);
    }

    // Reads the resolution saved in a PNG (pHYs) or JPEG (Photoshop/JFIF/EXIF) header. Returns null if absent.
    // Pixels ÷ this resolution is the physical size the file was exported at, so it is kept unrounded.
    async readEmbeddedDpi(file) {
        try {
            const buf = await file.slice(0, 512 * 1024).arrayBuffer();
            const view = new DataView(buf);
            const dpi = this.parsePngDpi(view) ?? this.parseJpegDpi(view);
            if (!Number.isFinite(dpi) || dpi < 1 || dpi > 10000) return null;
            return dpi;
        } catch {
            return null;
        }
    }

    parsePngDpi(view) {
        if (view.byteLength < 8 || view.getUint32(0) !== 0x89504E47 || view.getUint32(4) !== 0x0D0A1A0A) return null;
        let off = 8;
        while (off + 8 <= view.byteLength) {
            const len = view.getUint32(off);
            const type = view.getUint32(off + 4);
            if (type === 0x70485973) { // pHYs
                if (len < 9 || off + 17 > view.byteLength) return null;
                const pixelsPerUnitX = view.getUint32(off + 8);
                const unit = view.getUint8(off + 16); // 1 = metre
                return unit === 1 && pixelsPerUnitX > 0 ? pixelsPerUnitX * 0.0254 : null;
            }
            if (type === 0x49444154 || type === 0x49454E44) return null; // IDAT / IEND: pHYs must come before
            off += 12 + len;
        }
        return null;
    }

    parseJpegDpi(view) {
        if (view.byteLength < 4 || view.getUint16(0) !== 0xFFD8) return null;
        let off = 2;
        let jfifDpi = null;
        let exifDpi = null;
        let psDpi = null;
        while (off + 4 <= view.byteLength) {
            if (view.getUint8(off) !== 0xFF) break;
            const marker = view.getUint8(off + 1);
            if (marker === 0xFF) { off += 1; continue; }
            if (marker === 0xDA || marker === 0xD9) break; // start of scan / end of image
            const len = view.getUint16(off + 2);
            if (len < 2) break;
            const seg = off + 4;
            const segEnd = Math.min(off + 2 + len, view.byteLength);

            if (marker === 0xE0 && jfifDpi === null && segEnd - seg >= 12
                && view.getUint32(seg) === 0x4A464946 && view.getUint8(seg + 4) === 0) { // "JFIF\0"
                const units = view.getUint8(seg + 7);
                const xDensity = view.getUint16(seg + 8);
                if (xDensity > 0 && units === 1) jfifDpi = xDensity;
                else if (xDensity > 0 && units === 2) jfifDpi = xDensity * 2.54;
            } else if (marker === 0xE1 && exifDpi === null && segEnd - seg >= 14
                && view.getUint32(seg) === 0x45786966 && view.getUint16(seg + 4) === 0) { // "Exif\0\0"
                exifDpi = this.parseExifDpi(view, seg + 6, segEnd);
            } else if (marker === 0xED && psDpi === null) {
                psDpi = this.parsePhotoshopDpi(view, seg, segEnd);
            }
            off += 2 + len;
        }
        // Photoshop's own resolution record is what its Image Size dialog shows, so it wins.
        if (psDpi > 0) return psDpi;
        // Otherwise prefer whichever value looks deliberately set (above the 72/96 defaults).
        if (jfifDpi > 96) return jfifDpi;
        if (exifDpi > 96) return exifDpi;
        return jfifDpi ?? exifDpi;
    }

    parseExifDpi(view, tiff, end) {
        if (tiff + 8 > end) return null;
        const byteOrder = view.getUint16(tiff);
        const le = byteOrder === 0x4949;
        if (!le && byteOrder !== 0x4D4D) return null;
        const u16 = (o) => view.getUint16(o, le);
        const u32 = (o) => view.getUint32(o, le);

        const ifd = tiff + u32(tiff + 4);
        if (ifd + 2 > end) return null;
        const count = u16(ifd);
        let xRes = null;
        let unit = 2; // EXIF default: inches
        for (let i = 0; i < count; i++) {
            const entry = ifd + 2 + (i * 12);
            if (entry + 12 > end) break;
            const tag = u16(entry);
            if (tag === 0x011A) { // XResolution (RATIONAL)
                const valueOff = tiff + u32(entry + 8);
                if (valueOff + 8 <= end) {
                    const num = u32(valueOff);
                    const den = u32(valueOff + 4);
                    if (den > 0) xRes = num / den;
                }
            } else if (tag === 0x0128) { // ResolutionUnit
                unit = u16(entry + 8);
            }
        }
        if (!(xRes > 0)) return null;
        if (unit === 2) return xRes;
        if (unit === 3) return xRes * 2.54;
        return null;
    }

    // Photoshop APP13 "8BIM" resource 0x03ED (ResolutionInfo): horizontal resolution, 16.16 fixed, pixels per inch.
    parsePhotoshopDpi(view, seg, end) {
        const sig = 'Photoshop 3.0\0';
        if (seg + sig.length > end) return null;
        for (let i = 0; i < sig.length; i++) {
            if (view.getUint8(seg + i) !== sig.charCodeAt(i)) return null;
        }
        let off = seg + sig.length;
        while (off + 12 <= end) {
            if (view.getUint32(off) !== 0x3842494D) return null; // "8BIM"
            const id = view.getUint16(off + 4);
            const nameLen = view.getUint8(off + 6);
            let p = off + 6 + 1 + nameLen;
            if ((1 + nameLen) % 2) p += 1; // Pascal name is padded to an even length
            if (p + 4 > end) return null;
            const size = view.getUint32(p);
            const data = p + 4;
            if (id === 0x03ED && size >= 4 && data + 4 <= end) {
                const dpi = view.getUint32(data) / 65536;
                return dpi > 0 ? dpi : null;
            }
            off = data + size + (size % 2);
        }
        return null;
    }

    updateUnitLabels() {
        const label = this.getUnitLabel();
        document.querySelectorAll('[data-unit-label]').forEach((el) => {
            el.textContent = label;
        });
        this.updateSizeModeHint();
    }

    updatePaperSizeOptionLabels() {
        const presets = this.getPaperSizePresetsMm();
        const select = document.getElementById('paperSize');
        if (!select) return;
        Array.from(select.options).forEach((opt) => {
            if (!opt || opt.value === 'custom') return;
            const preset = presets[opt.value];
            if (!preset) return;
            const baseLabel = opt.dataset.label || preset.label || opt.textContent;
            opt.textContent = `${baseLabel} (${this.formatSizePair(preset.width, preset.height)})`;
        });
    }

    getPaperSettingsMm() {
        const paperWidthEl = document.getElementById('paperWidth');
        const paperHeightEl = document.getElementById('paperHeight');
        const outerMarginEl = document.getElementById('outerMargin');
        const innerMarginEl = document.getElementById('innerMargin');

        return {
            paperWidth: this.readLengthInputMm(paperWidthEl),
            paperHeight: this.readLengthInputMm(paperHeightEl),
            outerMargin: this.readLengthInputMm(outerMarginEl),
            innerMargin: this.readLengthInputMm(innerMarginEl)
        };
    }

    rerenderAllImageConfigs() {
        const list = document.getElementById('imagesList');
        if (!list) return;

        const selected = new Set(this.selectedImages);
        list.innerHTML = '';
        for (const img of this.images) {
            this.renderImageConfig(img);
        }

        // Restore selection state
        for (const id of selected) {
            const config = document.querySelector(`[data-id="${id}"]`);
            if (config) config.classList.add('selected');
        }
        this.updateQuickSelectionControls();
        this.updateSelectionCount();
        this.updateImagesWindowState();
    }

    initializeUnits() {
        const unitSelect = document.getElementById('unitSelect');
        if (unitSelect) {
            unitSelect.addEventListener('change', (e) => this.setUnit(e.target.value));
        }

        let preferred = null;
        try {
            preferred = localStorage.getItem('sheetbuilder_unit');
        } catch {
            preferred = null;
        }

        // Inputs are in mm on first load.
        this.setUnit(preferred === 'in' ? 'in' : 'mm');
    }

    setUnit(nextUnit) {
        const normalized = nextUnit === 'in' ? 'in' : 'mm';
        const current = this.unit;

        // Convert existing inputs from the current unit into mm before switching.
        const paperMm = this.getPaperSettingsMm();

        const bleedMarginEl = document.getElementById('bleedMargin');
        const bleedMarginMm = bleedMarginEl && bleedMarginEl.value ? this.readLengthInputMm(bleedMarginEl) : null;

        const bulkWidthEl = document.getElementById('bulkWidth');
        const bulkHeightEl = document.getElementById('bulkHeight');
        const bulkWidthMm = bulkWidthEl && bulkWidthEl.value ? this.readLengthInputMm(bulkWidthEl) : null;
        const bulkHeightMm = bulkHeightEl && bulkHeightEl.value ? this.readLengthInputMm(bulkHeightEl) : null;

        this.unit = normalized;

        try {
            localStorage.setItem('sheetbuilder_unit', normalized);
        } catch {
            // ignore
        }

        const unitSelect = document.getElementById('unitSelect');
        if (unitSelect) unitSelect.value = normalized;

        this.updateUnitLabels();
        this.updatePaperSizeOptionLabels();
        this.syncAllLengthInputsAttributes();

        // Write paper/bulk values back in the new unit.
        this.writeLengthInputFromMm(document.getElementById('paperWidth'), paperMm.paperWidth);
        this.writeLengthInputFromMm(document.getElementById('paperHeight'), paperMm.paperHeight);
        this.writeLengthInputFromMm(document.getElementById('outerMargin'), paperMm.outerMargin);
        this.writeLengthInputFromMm(document.getElementById('innerMargin'), paperMm.innerMargin);
        if (bleedMarginMm !== null) this.writeLengthInputFromMm(bleedMarginEl, bleedMarginMm);
        if (bulkWidthMm !== null) this.writeLengthInputFromMm(bulkWidthEl, bulkWidthMm);
        if (bulkHeightMm !== null) this.writeLengthInputFromMm(bulkHeightEl, bulkHeightMm);

        if (normalized !== current) {
            this.rerenderAllImageConfigs();
        } else {
            // Still ensure labels/inputs inside dynamic configs match.
            this.rerenderAllImageConfigs();
        }

        this.validateAllImages();
        this.checkForCustomSize();
    }

    ensureDefaultPaperSettings() {
        const paperSize = document.getElementById('paperSize');
        const paperWidthEl = document.getElementById('paperWidth');
        const paperHeightEl = document.getElementById('paperHeight');
        const outerMarginEl = document.getElementById('outerMargin');
        if (!paperSize || !paperWidthEl || !paperHeightEl || !outerMarginEl) return;

        // Default to A4 unless the user explicitly chose something else.
        if (!paperSize.value) paperSize.value = 'a4';

        const presets = this.getPaperSizePresetsMm();

        const selected = paperSize.value;
        if (selected === 'a4') {
            const { paperWidth: currentW, paperHeight: currentH } = this.getPaperSettingsMm();
            if (!Number.isFinite(currentW) || !Number.isFinite(currentH) || Math.abs(currentW - presets.a4.width) > 0.1 || Math.abs(currentH - presets.a4.height) > 0.1) {
                this.writeLengthInputFromMm(paperWidthEl, presets.a4.width);
                this.writeLengthInputFromMm(paperHeightEl, presets.a4.height);
            }
        }

        const { paperWidth: w, paperHeight: h, outerMargin: outer } = this.getPaperSettingsMm();
        const maxOuter = Number.isFinite(w) && Number.isFinite(h) ? Math.max(0, (Math.min(w, h) / 2) - 0.1) : 0;
        if (!Number.isFinite(outer) || outer < 0 || outer > maxOuter) {
            this.writeLengthInputFromMm(outerMarginEl, 10);
        }

        this.checkForCustomSize();
        this.validateAllImages();
    }

    async createPreviewDataUrl(file, options = {}) {
        const {
            maxDimension = 360,
            quality = 0.55,
            mimeType = 'image/jpeg'
        } = options;

        // If the browser doesn't support createImageBitmap, fall back to original.
        if (!('createImageBitmap' in window)) {
            return null;
        }

        try {
            const bitmap = await createImageBitmap(file);
            const scale = Math.min(1, maxDimension / Math.max(bitmap.width, bitmap.height));
            const width = Math.max(1, Math.round(bitmap.width * scale));
            const height = Math.max(1, Math.round(bitmap.height * scale));

            const canvas = document.createElement('canvas');
            canvas.width = width;
            canvas.height = height;
            const ctx = canvas.getContext('2d', { alpha: false });
            if (!ctx) return null;

            // JPEG doesn't support transparency; draw onto a white background
            // so transparent pixels don't become black in previews.
            ctx.fillStyle = '#ffffff';
            ctx.fillRect(0, 0, width, height);
            ctx.drawImage(bitmap, 0, 0, width, height);
            return canvas.toDataURL(mimeType, quality);
        } catch {
            return null;
        }
    }

    getPreviewSrcForPlacedImage(placedImage) {
        if (placedImage.previewDataUrl) return placedImage.previewDataUrl;
        if (placedImage.originalId) {
            const original = this.images.find(img => img.id === placedImage.originalId);
            if (original?.previewDataUrl) return original.previewDataUrl;
            if (original?.dataUrl) return original.dataUrl;
        }
        return placedImage.dataUrl;
    }

    scheduleLayoutPreviewRerender() {
        if (!this.lastPreviewParams || this.layout.length === 0) return;
        if (this._previewRerenderTimer) return;

        this._previewRerenderTimer = window.setTimeout(() => {
            this._previewRerenderTimer = null;
            const { paperWidth, paperHeight, outerMargin } = this.lastPreviewParams;
            this.renderLayoutPreview(paperWidth, paperHeight, outerMargin);
        }, 120);
    }

    drawImageContain(ctx, img, dx, dy, dw, dh) {
        const scale = Math.min(dw / img.width, dh / img.height);
        const drawW = img.width * scale;
        const drawH = img.height * scale;
        const x = dx + (dw - drawW) / 2;
        const y = dy + (dh - drawH) / 2;
        ctx.drawImage(img, x, y, drawW, drawH);
    }

    async drawPagePreviewToCanvas(canvas, page, paperWidth, paperHeight, outerMargin, scale) {
        const dpr = window.devicePixelRatio || 1;
        const cssWidth = canvas.clientWidth;
        const cssHeight = canvas.clientHeight;

        canvas.width = Math.max(1, Math.round(cssWidth * dpr));
        canvas.height = Math.max(1, Math.round(cssHeight * dpr));

        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

        // Background
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, cssWidth, cssHeight);

        // Optional outline of full page and printable area
        ctx.strokeStyle = 'rgba(220, 38, 38, 0.35)';
        ctx.lineWidth = 1;
        ctx.strokeRect(0.5, 0.5, cssWidth - 1, cssHeight - 1);

        const printableX = outerMargin * scale;
        const printableY = outerMargin * scale;
        const printableW = (paperWidth - 2 * outerMargin) * scale;
        const printableH = (paperHeight - 2 * outerMargin) * scale;
        ctx.strokeStyle = 'rgba(0, 0, 0, 0.15)';
        ctx.setLineDash([4, 3]);
        ctx.strokeRect(printableX + 0.5, printableY + 0.5, printableW - 1, printableH - 1);
        ctx.setLineDash([]);

        const { enabled: bleedEnabled } = this.getBleedSettingsMm();

        for (const placed of page.images) {
            const x = (outerMargin + placed.x) * scale;
            const y = (outerMargin + placed.y) * scale;
            const w = placed.width * scale;
            const h = placed.height * scale;

            const bleedMm = Number.isFinite(placed.bleedMarginMm) ? Math.max(0, placed.bleedMarginMm) : 0;
            const innerWmm = Math.max(0, placed.width - 2 * bleedMm);
            const innerHmm = Math.max(0, placed.height - 2 * bleedMm);
            const innerX = x + (bleedMm * scale);
            const innerY = y + (bleedMm * scale);
            const innerW = innerWmm * scale;
            const innerH = innerHmm * scale;

            // Bleed outline (dashed) or fallback outline
            ctx.strokeStyle = 'rgba(220, 38, 38, 0.75)';
            ctx.lineWidth = 1;
            if (bleedEnabled && bleedMm > 0) {
                ctx.setLineDash([5, 4]);
                ctx.strokeRect(x + 0.5, y + 0.5, Math.max(0, w - 1), Math.max(0, h - 1));
                ctx.setLineDash([]);
            } else {
                ctx.strokeRect(x + 0.5, y + 0.5, Math.max(0, w - 1), Math.max(0, h - 1));
            }

            const src = this.getPreviewSrcForPlacedImage(placed);
            if (!src) continue;

            const img = new Image();
            img.decoding = 'async';
            img.src = src;

            try {
                if (img.decode) {
                    await img.decode();
                } else {
                    await new Promise((resolve, reject) => {
                        img.onload = resolve;
                        img.onerror = reject;
                    });
                }
            } catch {
                continue;
            }

            // Draw image into the inner box (content area). For non-bleed layouts, inner==outer.
            const contentBoxX = (bleedEnabled && bleedMm > 0) ? innerX : x;
            const contentBoxY = (bleedEnabled && bleedMm > 0) ? innerY : y;
            const contentBoxW = (bleedEnabled && bleedMm > 0) ? innerW : w;
            const contentBoxH = (bleedEnabled && bleedMm > 0) ? innerH : h;

            if (placed.rotated) {
                ctx.save();
                ctx.translate(contentBoxX + contentBoxW / 2, contentBoxY + contentBoxH / 2);
                ctx.rotate(Math.PI / 2);
                // After 90° rotation, the available box dimensions swap.
                this.drawImageContain(ctx, img, -contentBoxH / 2, -contentBoxW / 2, contentBoxH, contentBoxW);
                ctx.restore();
            } else {
                this.drawImageContain(ctx, img, contentBoxX, contentBoxY, contentBoxW, contentBoxH);
            }
        }
    }

    initializeEventListeners() {
        const imageInput = document.getElementById('imageInput');
        const generateBtn = document.getElementById('generateLayout');
        const exportBtnBottom = document.getElementById('exportPDFBottom');
        const quickCropImagesBtn = document.getElementById('quickCropImages');
        const paperSize = document.getElementById('paperSize');
        const cancelExportBtn = document.getElementById('cancelExport');
        const fillUntilPagesEnabled = document.getElementById('fillUntilPagesEnabled');
        const fillUntilPagesInput = document.getElementById('fillUntilPages');
        
        // Paper setting inputs for real-time validation
        const paperWidth = document.getElementById('paperWidth');
        const paperHeight = document.getElementById('paperHeight');
        const outerMargin = document.getElementById('outerMargin');
        
        // Bulk edit controls
        const selectAllBtn = document.getElementById('selectAll');
        const selectNoneBtn = document.getElementById('selectNone');
        const removeSelectedBtn = document.getElementById('removeSelected');
        const applyBulkChangesBtn = document.getElementById('applyBulkChanges');
        const lockRatioBtn = document.getElementById('lockRatio');
        
        // Quick selection controls
        const quickSelectAllBtn = document.getElementById('quickSelectAll');
        const quickSelectNoneBtn = document.getElementById('quickSelectNone');
        
        // Bulk edit inputs
        const bulkWidth = document.getElementById('bulkWidth');
        const bulkHeight = document.getElementById('bulkHeight');
        const bulkCopies = document.getElementById('bulkCopies');

        imageInput.addEventListener('change', (e) => this.handleImageUpload(e));
        generateBtn.addEventListener('click', () => this.generateLayout());
        if (exportBtnBottom) exportBtnBottom.addEventListener('click', () => this.exportToPDF());

        const exportPNGBtn = document.getElementById('exportPNG');
        const exportPNGBtnBottom = document.getElementById('exportPNGBottom');
        if (exportPNGBtn) exportPNGBtn.addEventListener('click', () => this.exportToPNG());
        if (exportPNGBtnBottom) exportPNGBtnBottom.addEventListener('click', () => this.exportToPNG());
        paperSize.addEventListener('change', (e) => this.handlePaperSizeChange(e));

        if (quickCropImagesBtn) {
            quickCropImagesBtn.addEventListener('click', async () => {
                if (quickCropImagesBtn.disabled) return;
                const previous = quickCropImagesBtn.innerHTML;
                quickCropImagesBtn.disabled = true;
                quickCropImagesBtn.textContent = 'Cropping…';
                try {
                    await this.cropAllImagesTransparentPadding();
                } finally {
                    quickCropImagesBtn.disabled = false;
                    quickCropImagesBtn.innerHTML = previous;
                }
            });
        }

        if (fillUntilPagesInput) {
            fillUntilPagesInput.addEventListener('input', () => {
                // Do not auto-correct while typing.
            });
            fillUntilPagesInput.addEventListener('change', () => {
                // Normalize to an integer and clamp upward to the computed minimum.
                this.setFillUntilPagesInputValue(this.getFillUntilPages());
                this.setFillUntilPagesMin(this.computeMinimumPagesRequired());

                // Do not apply fill until the user regenerates the layout.
                this.markLayoutStale({ resetFillUntilPages: false });
            });
        }

        if (fillUntilPagesEnabled) {
            fillUntilPagesEnabled.addEventListener('change', () => {
                if (fillUntilPagesEnabled.checked && this.isInfiniteHeight()) {
                    fillUntilPagesEnabled.checked = false;
                    this.showInfoModal('Disable Auto Height before enabling Fill Until Pages.');
                    return;
                }
                this.setFillUntilPagesMin(this.computeMinimumPagesRequired());
                this.markLayoutStale({ resetFillUntilPages: false });
            });
        }

        if (cancelExportBtn) cancelExportBtn.addEventListener('click', () => this.cancelExport());
        
        // Bulk edit event listeners
        if (selectAllBtn) selectAllBtn.addEventListener('click', () => this.selectAllImages());
        if (selectNoneBtn) selectNoneBtn.addEventListener('click', () => this.selectNoneImages());
        if (removeSelectedBtn) removeSelectedBtn.addEventListener('click', () => this.removeSelectedImages());
        if (applyBulkChangesBtn) applyBulkChangesBtn.addEventListener('click', () => this.applyBulkChanges());
        if (lockRatioBtn) lockRatioBtn.addEventListener('click', () => this.toggleRatioLock());
        
        // Quick selection event listeners
        if (quickSelectAllBtn) quickSelectAllBtn.addEventListener('click', () => this.selectAllImages());
        if (quickSelectNoneBtn) quickSelectNoneBtn.addEventListener('click', () => this.selectNoneImages());

        // Footer action buttons
        const footerSelectAllBtn = document.getElementById('footerSelectAll');
        const footerDeleteAllBtn = document.getElementById('footerDeleteAll');
        if (footerSelectAllBtn) footerSelectAllBtn.addEventListener('click', () => this.selectAllImages());
        if (footerDeleteAllBtn) footerDeleteAllBtn.addEventListener('click', () => this.deleteAllImages());
        const footerSizeFromPixelsBtn = document.getElementById('footerSizeFromPixels');
        if (footerSizeFromPixelsBtn) footerSizeFromPixelsBtn.addEventListener('click', () => this.sizeImagesFromPixels());
        
        // Bulk input listeners for real-time ratio locking
        if (bulkWidth) bulkWidth.addEventListener('input', (e) => this.handleBulkWidthChange(e));
        if (bulkHeight) bulkHeight.addEventListener('input', (e) => this.handleBulkHeightChange(e));
        
        // Drag and drop functionality
        const fileUpload = document.querySelector('.file-upload');
        if (fileUpload) {
            fileUpload.addEventListener('dragover', (e) => this.handleDragOver(e));
            fileUpload.addEventListener('drop', (e) => this.handleDrop(e));
            fileUpload.addEventListener('dragenter', (e) => this.handleDragEnter(e));
            fileUpload.addEventListener('dragleave', (e) => this.handleDragLeave(e));
        }

        // Desktop-like selection (ctrl-click + box select)
        const imagesList = document.getElementById('imagesList');
        if (imagesList) {
            imagesList.addEventListener('click', (e) => this.handleImagesListClick(e));
            imagesList.addEventListener('dblclick', (e) => this.handleImagesListDblClick(e));
            imagesList.addEventListener('pointerdown', (e) => this.handleImagesListPointerDown(e));
        }
        
        // Clipboard paste functionality
        document.addEventListener('paste', (e) => this.handlePaste(e));
        
        // Add real-time validation when paper settings change
        paperWidth.addEventListener('input', () => {
            this.validateAllImages();
            this.checkForCustomSize();
            this.markLayoutStale({ resetFillUntilPages: false });
        });
        paperWidth.addEventListener('change', () => {
            this.markLayoutStale({ resetFillUntilPages: true });
        });
        paperHeight.addEventListener('input', () => {
            this.validateAllImages();
            this.checkForCustomSize();
            this.markLayoutStale({ resetFillUntilPages: false });
        });
        paperHeight.addEventListener('change', () => {
            this.markLayoutStale({ resetFillUntilPages: true });
        });

        const infiniteHeightCb = document.getElementById('infiniteHeight');
        if (infiniteHeightCb) {
            infiniteHeightCb.addEventListener('change', () => {
                const isInfinite = infiniteHeightCb.checked;
                if (isInfinite && this.isFillUntilEnabled()) {
                    infiniteHeightCb.checked = false;
                    this.showInfoModal('Disable Fill Until Pages before enabling Auto Height.');
                    return;
                }
                if (isInfinite) {
                    paperHeight._savedValue = paperHeight.value;
                    paperHeight.value = '';
                    paperHeight.placeholder = 'Auto';
                } else {
                    paperHeight.value = paperHeight._savedValue ?? '';
                    paperHeight.placeholder = '';
                }
                paperHeight.disabled = isInfinite;
                this.validateAllImages();
                this.markLayoutStale({ resetFillUntilPages: true });
            });
        }
        outerMargin.addEventListener('input', () => {
            this.validateAllImages();
            this.markLayoutStale({ resetFillUntilPages: false });
        });
        outerMargin.addEventListener('change', () => {
            this.markLayoutStale({ resetFillUntilPages: true });
        });

        const innerMargin = document.getElementById('innerMargin');
        if (innerMargin) {
            innerMargin.addEventListener('input', () => {
                this.markLayoutStale({ resetFillUntilPages: false });
            });
            innerMargin.addEventListener('change', () => {
                this.markLayoutStale({ resetFillUntilPages: true });
            });
        }

        const rotateImages = document.getElementById('rotateImages');
        if (rotateImages) {
            rotateImages.addEventListener('change', () => {
                this.markLayoutStale({ resetFillUntilPages: true });
            });
        }

        const bleedLinesEnabled = document.getElementById('bleedLinesEnabled');
        if (bleedLinesEnabled) {
            bleedLinesEnabled.addEventListener('change', () => {
                this.markLayoutStale({ resetFillUntilPages: true });
            });
        }

        const bleedMargin = document.getElementById('bleedMargin');
        if (bleedMargin) {
            bleedMargin.addEventListener('input', () => {
                this.markLayoutStale({ resetFillUntilPages: false });
            });
            bleedMargin.addEventListener('change', () => {
                this.markLayoutStale({ resetFillUntilPages: true });
            });
        }

        const separateByImageSize = document.getElementById('separateByImageSize');
        if (separateByImageSize) {
            separateByImageSize.addEventListener('change', () => {
                // Separating by size changes how pages are constructed.
                this.markLayoutStale({ resetFillUntilPages: true });
            });
        }
    }

    isSeparateByImageSizeEnabled() {
        return Boolean(document.getElementById('separateByImageSize')?.checked);
    }

    isInfiniteHeight() {
        return Boolean(document.getElementById('infiniteHeight')?.checked);
    }

    // In-page message box, used instead of the browser's blocking alert and confirm dialogs
    // so the page never freezes (people and AI agents driving the page both benefit).
    // With confirmLabel it asks a question and resolves to true (confirm) or false (cancel).
    showInfoModal(message, { confirmLabel = null, cancelLabel = 'Cancel', danger = false } = {}) {
        const modal = document.getElementById('infoModal');
        const msg = document.getElementById('infoModalMessage');
        const ok = document.getElementById('infoModalOk');
        const cancel = document.getElementById('infoModalCancel');
        const backdrop = modal?.querySelector('.info-modal-backdrop');
        if (!modal || !msg || !ok) {
            console.warn(message);
            return Promise.resolve(!confirmLabel);
        }
        // Only one message at a time: settle any open one first.
        if (this._closeInfoModal) this._closeInfoModal(false);

        msg.textContent = message;
        ok.textContent = confirmLabel || 'OK';
        ok.classList.toggle('danger', Boolean(danger));
        if (cancel) {
            cancel.textContent = cancelLabel;
            cancel.hidden = !confirmLabel;
        }
        modal.dataset.kind = confirmLabel ? 'confirm' : 'info';
        modal.classList.remove('hidden');
        const previousFocus = document.activeElement;
        ok.focus();

        return new Promise((resolve) => {
            const finish = (result) => {
                modal.classList.add('hidden');
                ok.removeEventListener('click', onOk);
                cancel?.removeEventListener('click', onCancel);
                backdrop?.removeEventListener('click', onCancel);
                document.removeEventListener('keydown', onKey, true);
                this._closeInfoModal = null;
                if (previousFocus && typeof previousFocus.focus === 'function') previousFocus.focus();
                resolve(result);
            };
            const onOk = () => finish(true);
            const onCancel = () => finish(!confirmLabel);
            const onKey = (e) => {
                if (e.key === 'Escape') { e.preventDefault(); onCancel(); }
                else if (e.key === 'Enter' && document.activeElement !== cancel) { e.preventDefault(); onOk(); }
            };
            ok.addEventListener('click', onOk);
            cancel?.addEventListener('click', onCancel);
            backdrop?.addEventListener('click', onCancel);
            document.addEventListener('keydown', onKey, true);
            this._closeInfoModal = finish;
        });
    }

    confirmAction(message, confirmLabel = 'OK') {
        return this.showInfoModal(message, { confirmLabel, danger: true });
    }

    computePageActualHeight(page, outerMargin) {
        let maxBottom = 0;
        for (const img of page.images) {
            maxBottom = Math.max(maxBottom, img.y + img.height);
        }
        return outerMargin + maxBottom + outerMargin;
    }

    getImageSizeKeyForGrouping(img) {
        const w = Number.isFinite(img?.contentWidth) ? img.contentWidth : img?.width;
        const h = Number.isFinite(img?.contentHeight) ? img.contentHeight : img?.height;
        const round = (v) => {
            const n = Number(v);
            if (!Number.isFinite(n)) return 'NaN';
            // Quantize to avoid float noise (especially when using inches).
            return String(Math.round(n * 100) / 100);
        };
        return `${round(w)}x${round(h)}`;
    }

    packImagesRespectingSizeGroups(images, pageWidth, pageHeight, margin, allowRotation = true) {
        if (!this.isSeparateByImageSizeEnabled()) {
            return this.packImages(images, pageWidth, pageHeight, margin, allowRotation);
        }

        // Keep group order by first appearance in the requested roster,
        // but still let the packer sort within each group for efficiency.
        const groups = new Map();
        const orderedKeys = [];
        for (const img of images) {
            const key = this.getImageSizeKeyForGrouping(img);
            if (!groups.has(key)) {
                groups.set(key, []);
                orderedKeys.push(key);
            }
            groups.get(key).push(img);
        }

        const combined = [];
        for (const key of orderedKeys) {
            const groupPages = this.packImages(groups.get(key), pageWidth, pageHeight, margin, allowRotation);
            for (const page of groupPages) {
                // Tag pages for potential future UI/debugging; existing code ignores unknown props.
                page.sizeGroupKey = key;
                combined.push(page);
            }
        }

        return combined;
    }

    handlePaperSizeChange(event) {
        const selectedSize = event.target.value;
        const paperSizes = this.getPaperSizePresetsMm();

        if (selectedSize !== 'custom' && paperSizes[selectedSize]) {
            const size = paperSizes[selectedSize];
            this.writeLengthInputFromMm(document.getElementById('paperWidth'), size.width);
            this.writeLengthInputFromMm(document.getElementById('paperHeight'), size.height);

            // If the current outer margin is invalid for this preset (or was set to something huge),
            // reset it to a sane default so users don't get negative printable areas.
            const outerMarginInput = document.getElementById('outerMargin');
            if (outerMarginInput) {
                const currentOuter = this.readLengthInputMm(outerMarginInput);
                const maxOuter = Math.max(0, (Math.min(size.width, size.height) / 2) - 0.1);
                if (!Number.isFinite(currentOuter) || currentOuter > maxOuter) {
                    this.writeLengthInputFromMm(outerMarginInput, 10);
                }
            }
            
            // Trigger validation after changing paper size
            this.validateAllImages();
            this.markLayoutStale();
        }
    }

    checkForCustomSize() {
        const { paperWidth: currentWidth, paperHeight: currentHeight } = this.getPaperSettingsMm();
        const paperSizeSelect = document.getElementById('paperSize');
        
        const paperSizes = this.getPaperSizePresetsMm();

        // Check if current dimensions match any preset
        let matchingSize = 'custom';
        for (const [sizeName, dimensions] of Object.entries(paperSizes)) {
            if (Math.abs(dimensions.width - currentWidth) < 0.1 && 
                Math.abs(dimensions.height - currentHeight) < 0.1) {
                matchingSize = sizeName;
                break;
            }
        }

        paperSizeSelect.value = matchingSize;
    }

    validateAllImages() {
        this.images.forEach(image => this.validateImageInRealTime(image));
    }

    handleImageUpload(event) {
        const files = Array.from(event.target.files);
        this.processFiles(files);
    }

    renderImageConfig(imageData) {
        const list = document.getElementById('imagesList');
        const config = document.createElement('div');
        config.className = 'image-config';
        config.dataset.id = imageData.id;
        config.innerHTML = `
            <div class="image-thumb" title="${imageData.name}">
                <img src="${imageData.dataUrl}" alt="${imageData.name}">
                <span class="size-note-badge" hidden></span>
                <span class="dpi-badge" hidden></span>
            </div>
            <div class="image-bar">
                <input data-field="width" type="number" value="${this.formatLengthValue(imageData.width)}" min="1" step="0.1" data-min-mm="1" data-step-mm="0.1"
                       onchange="sheetBuilder.updateImageSize(${imageData.id}, 'width', this.value)"
                       onkeydown="if(event.key==='Enter'){this.blur();}">
                <span class="size-sep">×</span>
                <input data-field="height" type="number" value="${this.formatLengthValue(imageData.height)}" min="1" step="0.1" data-min-mm="1" data-step-mm="0.1"
                       onchange="sheetBuilder.updateImageSize(${imageData.id}, 'height', this.value)"
                       onkeydown="if(event.key==='Enter'){this.blur();}">
            </div>
            <div class="image-bar image-bar-actions">
                <span class="copies-label">Copies</span>
                <input data-field="copies" type="number" value="${imageData.copies}" min="1"
                       onchange="sheetBuilder.updateImageSize(${imageData.id}, 'copies', this.value)"
                       onkeydown="if(event.key==='Enter'){this.blur();}">
                <button class="img-delete-btn" title="Remove image" onclick="event.stopPropagation(); sheetBuilder.removeImage(${imageData.id})"><i class="fa-solid fa-trash"></i></button>
            </div>
        `;
        list.appendChild(config);
        this.updateDpiBadge(imageData);

        this.syncAllLengthInputsAttributes();
        
        // Show quick selection controls and update selection count
        this.updateQuickSelectionControls();
        this.updateSelectionCount();
        this.updateImagesWindowState();
    }

    removeImage(id) {
        const applyMulti = this.selectedImages.size > 1 && this.selectedImages.has(id);
        const targetIds = applyMulti ? Array.from(this.selectedImages) : [id];

        targetIds.forEach(targetId => {
            this.images = this.images.filter(img => img.id !== targetId);
            this.selectedImages.delete(targetId);
            const config = document.querySelector(`[data-id="${targetId}"]`);
            if (config) config.remove();
        });

        // Update UI
        this.updateQuickSelectionControls();
        this.updateSelectionCount();
        this.updateImagesWindowState();

        this.markLayoutStale();
    }

    updateImageSize(id, property, value) {
        const numValue = property === 'copies' ? parseFloat(value) : this.parseLengthFromInputValue(value);

        const applyMulti = this.selectedImages.size > 1 && this.selectedImages.has(id);
        const targetIds = applyMulti ? Array.from(this.selectedImages) : [id];

        for (const targetId of targetIds) {
            const image = this.images.find(img => img.id === targetId);
            if (!image) continue;

            if (property === 'width') {
                image.width = numValue;
                image.height = numValue / image.aspectRatio;
                const config = document.querySelector(`[data-id="${targetId}"]`);
                if (config) {
                    config.querySelector('input[data-field="width"]').value = this.formatLengthValue(image.width);
                    config.querySelector('input[data-field="height"]').value = this.formatLengthValue(image.height);
                }
            } else if (property === 'height') {
                image.height = numValue;
                image.width = numValue * image.aspectRatio;
                const config = document.querySelector(`[data-id="${targetId}"]`);
                if (config) {
                    config.querySelector('input[data-field="height"]').value = this.formatLengthValue(image.height);
                    config.querySelector('input[data-field="width"]').value = this.formatLengthValue(image.width);
                }
            } else {
                image[property] = numValue;
                if (applyMulti && targetId !== id) {
                    const config = document.querySelector(`[data-id="${targetId}"]`);
                    if (config) config.querySelector(`input[data-field="${property}"]`).value = numValue;
                }
            }

            this.updateDpiBadge(image);
            this.validateImageInRealTime(image);
        }

        this.markLayoutStale();
    }

    validateImageInRealTime(image) {
        const { paperWidth, paperHeight, outerMargin } = this.getPaperSettingsMm();
        const { marginMm: bleedMm } = this.getBleedSettingsMm();
        const infiniteHeight = this.isInfiniteHeight();

        const paperIssue = this.getPaperSettingsIssue(paperWidth, paperHeight, outerMargin);

        const printableWidth = paperWidth - (2 * outerMargin);
        const printableHeight = infiniteHeight ? Infinity : (paperHeight - (2 * outerMargin));

        const config = document.querySelector(`[data-id="${image.id}"]`);
        if (!config) return;

        const existingWarning = config.querySelector('.size-warning');

        if (paperIssue) {
            if (existingWarning) existingWarning.remove();
            config.classList.add('oversized');
            const warning = document.createElement('div');
            warning.className = 'size-warning';
            warning.innerHTML = `<i class="fa-solid fa-triangle-exclamation" aria-hidden="true"></i> ${paperIssue}`;
            config.appendChild(warning);
            return;
        }

        const effectiveW = image.width + (2 * bleedMm);
        const effectiveH = image.height + (2 * bleedMm);

        const canFitNormal = effectiveW <= printableWidth && effectiveH <= printableHeight;
        const canFitRotated = effectiveH <= printableWidth && effectiveW <= printableHeight;
        
        if (!canFitNormal && !canFitRotated) {
            // Add warning if not exists
            if (!existingWarning) {
                config.classList.add('oversized');
                const warning = document.createElement('div');
                warning.className = 'size-warning';
                const maxW = Math.max(0, Math.max(printableWidth, printableHeight));
                const maxH = Math.max(0, Math.min(printableWidth, printableHeight));
                warning.innerHTML = `<i class="fa-solid fa-triangle-exclamation" aria-hidden="true"></i> Too large for paper! Max: ${this.formatSizePair(maxW, maxH)}`;
                config.appendChild(warning);
            }
        } else {
            // Remove warning if exists
            if (existingWarning) {
                existingWarning.remove();
                config.classList.remove('oversized');
            }
        }
    }

    getPaperSettingsIssue(paperWidth, paperHeight, outerMargin) {
        const infiniteHeight = this.isInfiniteHeight();
        if (!Number.isFinite(paperWidth) || (!infiniteHeight && !Number.isFinite(paperHeight)) || !Number.isFinite(outerMargin)) {
            return 'Invalid paper settings.';
        }
        if (paperWidth <= 0 || (!infiniteHeight && paperHeight <= 0)) {
            return 'Paper width/height must be greater than 0.';
        }
        if (outerMargin < 0) {
            return 'Outer margin cannot be negative.';
        }

        const printableWidth = paperWidth - (2 * outerMargin);
        const printableHeight = infiniteHeight ? INFINITE_HEIGHT_CAP_MM : (paperHeight - (2 * outerMargin));
        if (printableWidth <= 0 || printableHeight <= 0) {
            return `Outer margin is too large for the selected paper size (printable area would be ${this.formatSizePair(printableWidth, printableHeight)}). Reduce the outer margin or increase paper size.`;
        }

        return null;
    }

    // Selection and Bulk Edit Methods
    handleImagesListClick(event) {
        if (this._boxSelectState?.active) return;
        if (this.isInteractiveTarget(event.target)) return;

        const tile = event.target.closest('.image-config');
        if (!tile) return;

        const id = Number(tile.dataset.id);
        if (!Number.isFinite(id)) return;

        const multi = Boolean(event.ctrlKey || event.metaKey);
        if (multi) {
            const next = !this.selectedImages.has(id);
            this.setImageSelected(id, next);
        } else {
            // Desktop-like: click selects only this item.
            this.clearSelection();
            this.setImageSelected(id, true);
        }

        this.lastSelectedId = id;
        this.updateSelectionCount();
    }

    handleImagesListDblClick(event) {
        if (this.isInteractiveTarget(event.target)) return;
        const tile = event.target.closest('.image-config');
        if (!tile) return;
        const id = Number(tile.dataset.id);
        const img = this.images.find((x) => x.id === id);
        if (!img) return;
        this.showImageModal(img.dataUrl, img.name, `${img.originalWidth}x${img.originalHeight}`);
    }

    handleImagesListPointerDown(event) {
        if (event.button !== 0) return;
        if (this.isInteractiveTarget(event.target)) return;

        const imagesList = document.getElementById('imagesList');
        const box = document.getElementById('boxSelect');
        if (!imagesList || !box) return;

        // Only start box-select when clicking the background (not on a tile)
        const tile = event.target.closest('.image-config');
        if (tile) return;

        const listRect = imagesList.getBoundingClientRect();
        const startX = event.clientX;
        const startY = event.clientY;

        this._boxSelectState = {
            active: true,
            startX,
            startY,
            baseSelected: new Set(this.selectedImages),
            multi: Boolean(event.ctrlKey || event.metaKey),
            listRect
        };

        if (!this._boxSelectState.multi) {
            this.clearSelection();
            this.updateSelectionCount();
        }

        box.hidden = false;
        box.style.left = `${startX - listRect.left + imagesList.scrollLeft}px`;
        box.style.top = `${startY - listRect.top + imagesList.scrollTop}px`;
        box.style.width = '0px';
        box.style.height = '0px';

        imagesList.setPointerCapture(event.pointerId);
        imagesList.addEventListener('pointermove', this._handleBoxSelectMove);
        imagesList.addEventListener('pointerup', this._handleBoxSelectUp);
        imagesList.addEventListener('pointercancel', this._handleBoxSelectUp);

        event.preventDefault();
    }

    _handleBoxSelectMove = (event) => {
        const imagesList = document.getElementById('imagesList');
        const box = document.getElementById('boxSelect');
        if (!imagesList || !box || !this._boxSelectState?.active) return;

        const { startX, startY, listRect, baseSelected, multi } = this._boxSelectState;

        const currX = event.clientX;
        const currY = event.clientY;

        const left = Math.min(startX, currX);
        const right = Math.max(startX, currX);
        const top = Math.min(startY, currY);
        const bottom = Math.max(startY, currY);

        box.style.left = `${left - listRect.left + imagesList.scrollLeft}px`;
        box.style.top = `${top - listRect.top + imagesList.scrollTop}px`;
        box.style.width = `${right - left}px`;
        box.style.height = `${bottom - top}px`;

        const hit = new Set();
        document.querySelectorAll('#imagesList .image-config').forEach((tile) => {
            const r = tile.getBoundingClientRect();
            const intersects = !(r.right < left || r.left > right || r.bottom < top || r.top > bottom);
            if (intersects) {
                const id = Number(tile.dataset.id);
                if (Number.isFinite(id)) hit.add(id);
            }
        });

        const next = new Set(multi ? baseSelected : []);
        for (const id of hit) next.add(id);
        this.applySelectionSet(next);
        this.updateSelectionCount();
    };

    _handleBoxSelectUp = (event) => {
        const imagesList = document.getElementById('imagesList');
        const box = document.getElementById('boxSelect');
        if (box) box.hidden = true;

        if (imagesList) {
            imagesList.removeEventListener('pointermove', this._handleBoxSelectMove);
            imagesList.removeEventListener('pointerup', this._handleBoxSelectUp);
            imagesList.removeEventListener('pointercancel', this._handleBoxSelectUp);
        }

        if (this._boxSelectState) this._boxSelectState.active = false;
        this._boxSelectState = null;
    };

    selectAllImages() {
        this.selectedImages.clear();
        this.images.forEach(img => {
            this.setImageSelected(img.id, true);
        });
        this.updateSelectionCount();
    }

    selectNoneImages() {
        this.selectedImages.clear();
        this.images.forEach(img => {
            const config = document.querySelector(`[data-id="${img.id}"]`);
            if (config) config.classList.remove('selected');
        });
        this.updateSelectionCount();
    }

    async removeSelectedImages() {
        if (this.selectedImages.size === 0) {
            this.showInfoModal('No images are selected.');
            return;
        }

        if (await this.confirmAction(`Remove ${this.selectedImages.size} selected image(s)?`, 'Remove')) {
            const idsToRemove = Array.from(this.selectedImages);
            idsToRemove.forEach(id => this.removeImage(id));
        }
    }

    async deleteAllImages() {
        if (this.images.length === 0) return;
        if (await this.confirmAction(`Delete all ${this.images.length} image(s)?`, 'Delete all')) {
            const idsToRemove = this.images.map(img => img.id);
            idsToRemove.forEach(id => this.removeImage(id));
        }
    }

    updateSelectionCount() {
        const selectionCount = document.getElementById('selectionCount');
        if (selectionCount) {
            selectionCount.textContent = `${this.selectedImages.size} image(s) selected`;
        }
    }

    updateQuickSelectionControls() {
        const quickControls = document.getElementById('quickSelectionControls');
        if (quickControls) {
            if (this.images.length > 0) {
                quickControls.classList.remove('hidden');
            } else {
                quickControls.classList.add('hidden');
            }
        }
    }

    toggleBulkEdit() {
        const bulkControls = document.getElementById('bulkControls');
        const toggleIcon = document.getElementById('bulkToggleIcon');
        
        if (bulkControls.classList.contains('collapsed')) {
            bulkControls.classList.remove('collapsed');
            toggleIcon.classList.remove('collapsed');
        } else {
            bulkControls.classList.add('collapsed');
            toggleIcon.classList.add('collapsed');
        }
    }

    toggleRatioLock() {
        this.isRatioLocked = !this.isRatioLocked;
        const lockBtn = document.getElementById('lockRatio');
        if (!lockBtn) return;
        
        if (this.isRatioLocked) {
            lockBtn.classList.add('active');
            lockBtn.innerHTML = '<i class="fa-solid fa-lock" aria-hidden="true"></i>';
            lockBtn.title = 'Unlock aspect ratio';
        } else {
            lockBtn.classList.remove('active');
            lockBtn.innerHTML = '<i class="fa-solid fa-lock-open" aria-hidden="true"></i>';
            lockBtn.title = 'Lock aspect ratio';
        }
    }

    handleBulkWidthChange(event) {
        if (!this.isRatioLocked) return;
        
        const width = this.parseLengthFromInputValue(event.target.value);
        if (isNaN(width) || width <= 0) return;
        
        // Use average aspect ratio of selected images or a default ratio
        let aspectRatio = this.getAverageSelectedAspectRatio();
        if (!aspectRatio) aspectRatio = 1.5; // Default aspect ratio
        
        const height = width / aspectRatio;
        this.writeLengthInputFromMm(document.getElementById('bulkHeight'), height);
    }

    handleBulkHeightChange(event) {
        if (!this.isRatioLocked) return;
        
        const height = this.parseLengthFromInputValue(event.target.value);
        if (isNaN(height) || height <= 0) return;
        
        // Use average aspect ratio of selected images or a default ratio
        let aspectRatio = this.getAverageSelectedAspectRatio();
        if (!aspectRatio) aspectRatio = 1.5; // Default aspect ratio
        
        const width = height * aspectRatio;
        this.writeLengthInputFromMm(document.getElementById('bulkWidth'), width);
    }

    getAverageSelectedAspectRatio() {
        const selectedImages = this.images.filter(img => this.selectedImages.has(img.id));
        if (selectedImages.length === 0) return null;
        
        const totalAspectRatio = selectedImages.reduce((sum, img) => sum + img.aspectRatio, 0);
        return totalAspectRatio / selectedImages.length;
    }

    applyBulkChanges() {
        console.log('Apply bulk changes called');
        console.log('Selected images:', this.selectedImages);
        
        if (this.selectedImages.size === 0) {
            this.showInfoModal('No images are selected.');
            return;
        }

        const bulkWidth = document.getElementById('bulkWidth').value;
        const bulkHeight = document.getElementById('bulkHeight').value;
        const bulkCopies = document.getElementById('bulkCopies').value;

        console.log('Bulk values:', { bulkWidth, bulkHeight, bulkCopies });

        const selectedImageData = this.images.filter(img => this.selectedImages.has(img.id));
        console.log('Selected image data:', selectedImageData.length, 'images');
        
        selectedImageData.forEach((img, index) => {
            console.log(`Processing image ${index + 1}:`, img.name);
            
            const oldValues = { width: img.width, height: img.height, copies: img.copies };
            
            if (bulkWidth) {
                img.width = this.parseLengthFromInputValue(bulkWidth);
                if (this.isRatioLocked) {
                    // Use the original image aspect ratio, not bulk aspect ratio
                    img.height = img.width / img.aspectRatio;
                }
            }
            
            if (bulkHeight) {
                if (this.isRatioLocked) {
                    // If ratio locked and height is provided, adjust width to maintain ratio
                    img.height = this.parseLengthFromInputValue(bulkHeight);
                    img.width = img.height * img.aspectRatio;
                } else {
                    // If ratio not locked, just set height
                    img.height = this.parseLengthFromInputValue(bulkHeight);
                }
            }
            
            if (bulkCopies) {
                img.copies = parseInt(bulkCopies);
            }

            console.log(`Image ${img.name} changed from:`, oldValues, 'to:', 
                       { width: img.width, height: img.height, copies: img.copies });

            // Update the individual controls
            this.updateImageConfigDisplay(img);
            this.validateImageInRealTime(img);
        });

        // Clear bulk inputs after successful application
        document.getElementById('bulkWidth').value = '';
        document.getElementById('bulkHeight').value = '';
        document.getElementById('bulkCopies').value = '';
        
        // Show success message
        this.showInfoModal(`Changed ${selectedImageData.length} image(s).`);

        this.markLayoutStale();
    }

    updateImageConfigDisplay(imageData) {
        const config = document.querySelector(`[data-id="${imageData.id}"]`);
        if (!config) return;

        const widthInput = config.querySelector('input[onchange*="width"]');
        const heightInput = config.querySelector('input[onchange*="height"]');
        const copiesInput = config.querySelector('input[onchange*="copies"]');

        if (widthInput) widthInput.value = this.formatLengthValue(imageData.width);
        if (heightInput) heightInput.value = this.formatLengthValue(imageData.height);
        if (copiesInput) copiesInput.value = imageData.copies;
        this.updateDpiBadge(imageData);
    }

    showImageModal(dataUrl, name, dimensions) {
        const modal = document.getElementById('imageModal');
        const modalImage = document.getElementById('modalImage');
        const modalImageName = document.getElementById('modalImageName');
        const modalImageSize = document.getElementById('modalImageSize');
        
        modalImage.src = dataUrl;
        modalImageName.textContent = name;
        modalImageSize.textContent = dimensions;
        
        modal.classList.remove('hidden');
        
        // Close modal on background click or ESC key
        const closeModal = () => {
            modal.classList.add('hidden');
            document.removeEventListener('keydown', handleKeydown);
        };
        
        const handleKeydown = (e) => {
            if (e.key === 'Escape') closeModal();
        };
        
        modal.querySelector('.modal-backdrop').onclick = closeModal;
        modal.querySelector('.modal-close').onclick = closeModal;
        document.addEventListener('keydown', handleKeydown);
    }

    // Drag and Drop Methods
    handleDragOver(e) {
        e.preventDefault();
        e.stopPropagation();
    }

    handleDragEnter(e) {
        e.preventDefault();
        e.stopPropagation();
        e.currentTarget.classList.add('drag-over');
    }

    handleDragLeave(e) {
        e.preventDefault();
        e.stopPropagation();
        if (!e.currentTarget.contains(e.relatedTarget)) {
            e.currentTarget.classList.remove('drag-over');
        }
    }

    handleDrop(e) {
        e.preventDefault();
        e.stopPropagation();
        e.currentTarget.classList.remove('drag-over');
        
        const files = Array.from(e.dataTransfer.files);
        this.processFiles(files);
    }

    // Clipboard Paste Method
    handlePaste(e) {
        const items = Array.from(e.clipboardData.items);
        const imageItems = items.filter(item => item.type.startsWith('image/'));
        
        if (imageItems.length > 0) {
            e.preventDefault();
            imageItems.forEach(item => {
                const file = item.getAsFile();
                if (file) {
                    this.processFiles([file]);
                }
            });
        }
    }

    processFiles(files) {
        const imageFiles = files.filter(file => file.type.startsWith('image/'));
        
        if (imageFiles.length === 0) {
            this.showInfoModal('Those files aren\'t images. Add PNG, JPG, GIF or WEBP files.');
            return;
        }

        // Upload feedback: show progress so users know the app is working.
        this._uploadFeedback.token += 1;
        const uploadToken = this._uploadFeedback.token;
        if (this._uploadFeedback.hideTimer) {
            window.clearTimeout(this._uploadFeedback.hideTimer);
            this._uploadFeedback.hideTimer = null;
        }
        const total = imageFiles.length;
        let completed = 0;
        let failed = 0;
        let fitted = 0;
        const updateStatus = (final = false) => {
            if (this._uploadFeedback.token !== uploadToken) return;
            if (final) {
                if (failed > 0) {
                    this.setUploadStatus(`Added ${total - failed}/${total} images (some failed).`, { visible: true });
                } else {
                    this.setUploadStatus(`Added ${total} image${total === 1 ? '' : 's'}.`, { visible: true });
                }
                if (fitted > 0) {
                    const el = this.getUploadStatusEl();
                    if (el) el.textContent += ` ${fitted} scaled down to fit the sheet.`;
                }
                this._uploadFeedback.hideTimer = window.setTimeout(() => {
                    if (this._uploadFeedback.token !== uploadToken) return;
                    this.setUploadStatus('', { visible: false });
                }, 1400);
                return;
            }
            this.setUploadStatus(`Loading ${completed}/${total} image${total === 1 ? '' : 's'}…`, { visible: true });
        };

        updateStatus(false);

        this.markLayoutStale({ resetFillUntilPages: false });

        imageFiles.forEach((file, index) => {
            const dpiPromise = this.readEmbeddedDpi(file);
            const reader = new FileReader();
            reader.onload = (e) => {
                // Create an image element to get original dimensions
                const img = new Image();
                img.onload = async () => {
                    const aspectRatio = img.width / img.height;
                    const fileDpi = await dpiPromise;

                    const imageData = {
                        id: Date.now() + index + Math.random() * 1000,
                        file: file,
                        dataUrl: e.target.result,
                        previewDataUrl: null,
                        width: 0,
                        height: 0,
                        copies: 1,
                        name: file.name,
                        originalWidth: img.width,
                        originalHeight: img.height,
                        aspectRatio: aspectRatio,
                        fileDpi: fileDpi
                    };

                    // Start at real print size: pixels ÷ DPI, scaled down if it can't fit the sheet.
                    const size = this.computeSizeFromPixels(imageData);
                    imageData.width = size.width;
                    imageData.height = size.height;
                    if (size.fitted) fitted += 1;

                    this.images.push(imageData);
                    this.renderImageConfig(imageData);
                    this.validateImageInRealTime(imageData);
                    this.updateImagesWindowState();

                    // Keep Fill-until-pages synced to the new minimum requirement.
                    this.setFillUntilPagesMin(this.computeMinimumPagesRequired());

                    // Generate a lightweight preview in the background for layout preview.
                    this.createPreviewDataUrl(file).then((previewDataUrl) => {
                        if (previewDataUrl) {
                            imageData.previewDataUrl = previewDataUrl;
                            this.scheduleLayoutPreviewRerender();
                        }
                    });

                    completed += 1;
                    updateStatus(completed >= total);
                };
                img.onerror = () => {
                    failed += 1;
                    completed += 1;
                    updateStatus(completed >= total);
                };
                img.src = e.target.result;
            };
            reader.onerror = () => {
                failed += 1;
                completed += 1;
                updateStatus(completed >= total);
            };
            reader.readAsDataURL(file);
        });
    }

    async loadImageElement(src) {
        const img = new Image();
        img.decoding = 'async';
        img.src = src;
        try {
            if (img.decode) {
                await img.decode();
            } else {
                await new Promise((resolve, reject) => {
                    img.onload = resolve;
                    img.onerror = reject;
                });
            }
        } catch (e) {
            throw e;
        }
        return img;
    }

    computeTransparentPaddingCropBounds(imageData, width, height, options = {}) {
        const {
            alphaThreshold = 8,
            maxNonTransparentRatio = 0.01
        } = options;

        if (!imageData || width <= 0 || height <= 0) return null;
        const data = imageData.data;
        if (!data || data.length < width * height * 4) return null;

        const maxNonTransparentPerRow = Math.max(0, Math.floor(width * maxNonTransparentRatio));
        const maxNonTransparentPerCol = Math.max(0, Math.floor(height * maxNonTransparentRatio));

        const rowIsMostlyTransparent = (y) => {
            let nonTransparent = 0;
            let idx = (y * width * 4) + 3;
            for (let x = 0; x < width; x++) {
                if (data[idx] > alphaThreshold) {
                    nonTransparent++;
                    if (nonTransparent > maxNonTransparentPerRow) return false;
                }
                idx += 4;
            }
            return true;
        };

        const colIsMostlyTransparent = (x, top, bottom) => {
            let nonTransparent = 0;
            for (let y = top; y <= bottom; y++) {
                const idx = ((y * width + x) * 4) + 3;
                if (data[idx] > alphaThreshold) {
                    nonTransparent++;
                    if (nonTransparent > maxNonTransparentPerCol) return false;
                }
            }
            return true;
        };

        let top = 0;
        while (top < height && rowIsMostlyTransparent(top)) top++;
        if (top >= height) return null; // fully transparent

        let bottom = height - 1;
        while (bottom >= top && rowIsMostlyTransparent(bottom)) bottom--;

        let left = 0;
        while (left < width && colIsMostlyTransparent(left, top, bottom)) left++;

        let right = width - 1;
        while (right >= left && colIsMostlyTransparent(right, top, bottom)) right--;

        const cropW = right - left + 1;
        const cropH = bottom - top + 1;
        if (cropW <= 0 || cropH <= 0) return null;

        // No-op crop.
        if (left === 0 && top === 0 && cropW === width && cropH === height) return null;

        return { x: left, y: top, width: cropW, height: cropH };
    }

    async cropImageDataUrlTransparentPadding(dataUrl, options = {}) {
        const img = await this.loadImageElement(dataUrl);

        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, img.naturalWidth || img.width || 1);
        canvas.height = Math.max(1, img.naturalHeight || img.height || 1);

        const ctx = canvas.getContext('2d', { willReadFrequently: true });
        if (!ctx) return null;
        ctx.clearRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0);

        const imageData = ctx.getImageData(0, 0, canvas.width, canvas.height);
        const bounds = this.computeTransparentPaddingCropBounds(imageData, canvas.width, canvas.height, options);
        if (!bounds) return null;

        const out = document.createElement('canvas');
        out.width = bounds.width;
        out.height = bounds.height;
        const outCtx = out.getContext('2d');
        if (!outCtx) return null;

        outCtx.clearRect(0, 0, out.width, out.height);
        outCtx.drawImage(canvas, bounds.x, bounds.y, bounds.width, bounds.height, 0, 0, bounds.width, bounds.height);

        return {
            dataUrl: out.toDataURL('image/png'),
            width: bounds.width,
            height: bounds.height
        };
    }

    async cropAllImagesTransparentPadding() {
        if (!this.images || this.images.length === 0) {
            this.showInfoModal('Add some images first.');
            return;
        }

        const options = {
            // Treat alpha <= 8 as transparent.
            alphaThreshold: 8,
            // Allow a small amount of noise: rows/cols with <= 1% non-transparent pixels are trimmed.
            maxNonTransparentRatio: 0.01
        };

        let changed = 0;

        for (const img of this.images) {
            if (!img?.dataUrl) continue;

            const originalPixelW = Number(img.originalWidth) || 0;
            const originalPixelH = Number(img.originalHeight) || 0;

            let result = null;
            try {
                result = await this.cropImageDataUrlTransparentPadding(img.dataUrl, options);
            } catch {
                result = null;
            }

            if (!result) continue;

            // Preserve the physical scale of the actual artwork: shrink mm size proportionally
            // to the pixel crop so the visible content doesn't get enlarged.
            const widthMmPerPx = (Number.isFinite(img.width) && originalPixelW > 0) ? (img.width / originalPixelW) : null;
            const heightMmPerPx = (Number.isFinite(img.height) && originalPixelH > 0) ? (img.height / originalPixelH) : null;

            img.dataUrl = result.dataUrl;
            img.previewDataUrl = null;
            img.originalWidth = result.width;
            img.originalHeight = result.height;
            img.aspectRatio = result.width / result.height;

            if (widthMmPerPx !== null) {
                img.width = widthMmPerPx * result.width;
            }
            if (heightMmPerPx !== null) {
                img.height = heightMmPerPx * result.height;
            } else if (widthMmPerPx !== null) {
                img.height = img.width / img.aspectRatio;
            }

            changed += 1;
        }

        if (changed > 0) {
            this.rerenderAllImageConfigs();
            this.validateAllImages();
            this.markLayoutStale({ resetFillUntilPages: true });
        }
    }

    generateLayout() {
        if (this.images.length === 0) {
            this.showInfoModal('Add some images first.');
            return;
        }

        const { paperWidth, paperHeight, outerMargin, innerMargin } = this.getPaperSettingsMm();
        const { marginMm: bleedMm } = this.getBleedSettingsMm();
        const allowRotation = Boolean(document.getElementById('rotateImages')?.checked);
        const infiniteHeight = this.isInfiniteHeight();

        const paperIssue = this.getPaperSettingsIssue(paperWidth, paperHeight, outerMargin);
        if (paperIssue) {
            this.showInfoModal(paperIssue);
            return;
        }

        // Calculate printable area (infinite mode uses cap for packing)
        const printableWidth = paperWidth - (2 * outerMargin);
        const packingPrintableHeight = infiniteHeight
            ? (INFINITE_HEIGHT_CAP_MM - (2 * outerMargin))
            : (paperHeight - (2 * outerMargin));

        // Validate that all images can fit on the paper
        // (If rotation is disabled, they must fit in their current orientation.)
        const oversizedImages = this.validateImageSizes(printableWidth, packingPrintableHeight, bleedMm);
        if (oversizedImages.length > 0) {
            this.showOversizedWarning(oversizedImages, printableWidth, packingPrintableHeight);
            return;
        }

        if (!allowRotation) {
            const requiresRotation = this.images.filter(img =>
                (img.width + (2 * bleedMm)) > printableWidth ||
                (!infiniteHeight && (img.height + (2 * bleedMm)) > packingPrintableHeight)
            );
            if (requiresRotation.length > 0) {
                let warningMessage = `WARNING: Rotation is disabled, but some images only fit when rotated:\n\n`;
                warningMessage += `Printable area: ${this.formatLengthValue(printableWidth)}${this.getUnitLabel()} × ${infiniteHeight ? '∞' : this.formatLengthValue(packingPrintableHeight)}${this.getUnitLabel()}\n\n`;
                requiresRotation.forEach(img => {
                    warningMessage += `• ${img.name}: ${this.formatLengthValue(img.width)}${this.getUnitLabel()} × ${this.formatLengthValue(img.height)}${this.getUnitLabel()}\n`;
                });
                warningMessage += `\nEnable “Allow Rotation” or reduce the size.`;
                this.showInfoModal(warningMessage);
                return;
            }
        }

        // Expand images based on copies (this is the "requested" set)
        const requestedImages = [];
        this.images.forEach(img => {
            const copies = Math.max(1, Math.floor(Number(img.copies) || 1));
            for (let i = 0; i < copies; i++) {
                const safeBleed = Number.isFinite(bleedMm) ? Math.max(0, bleedMm) : 0;
                const packedW = img.width + (2 * safeBleed);
                const packedH = img.height + (2 * safeBleed);
                requestedImages.push({
                    ...img,
                    // Preserve the original artwork size (content), but pack/draw using the bleed box.
                    contentWidth: img.width,
                    contentHeight: img.height,
                    bleedMarginMm: safeBleed,
                    width: packedW,
                    height: packedH,
                    isRequired: true,
                    copyIndex: i,
                    originalId: img.id
                });
            }
        });

        // 1) Pack the requested set to find the true minimum pages.
        const baseLayout = this.packImagesRespectingSizeGroups(requestedImages, printableWidth, packingPrintableHeight, innerMargin, allowRotation);
        const minPages = Math.max(1, baseLayout.length);

        // Keep the input's minimum synced, without overwriting larger user-entered values.
        this.setFillUntilPagesMin(minPages);

        // If fill is not enabled, just use the minimum required layout.
        if (!this.isFillUntilEnabled()) {
            this.layout = baseLayout;
        } else {
            const targetPages = Math.max(minPages, this.getFillUntilPages());

            // Goal: duplicate the *entire required roster* as many whole times as will fit
            // within <= targetPages. Never add a partial roster.
            const buildExpanded = (duplicateSets) => {
                const expanded = [];
                for (const img of requestedImages) expanded.push(img);
                for (let batch = 0; batch < duplicateSets; batch++) {
                    for (const img of requestedImages) {
                        expanded.push({
                            ...img,
                            isRequired: false,
                            duplicateSetIndex: batch
                        });
                    }
                }
                return expanded;
            };

            const packWithDuplicateSets = (duplicateSets) => {
                const expanded = buildExpanded(duplicateSets);
                return this.packImagesRespectingSizeGroups(expanded, printableWidth, packingPrintableHeight, innerMargin, allowRotation);
            };

            // Heuristic cap to avoid runaway loops on extremely tiny items.
            const estimatedRosterArea = requestedImages.reduce((sum, img) => {
                const w = Number.isFinite(img.width) ? Math.max(0, img.width) : 0;
                const h = Number.isFinite(img.height) ? Math.max(0, img.height) : 0;
                const a = (w + innerMargin) * (h + innerMargin);
                return sum + (Number.isFinite(a) ? a : 0);
            }, 0);
            const pageArea = (Number.isFinite(printableWidth) && Number.isFinite(packingPrintableHeight)) ? (printableWidth * packingPrintableHeight) : NaN;
            const maxDuplicateSetsCap = (() => {
                if (!Number.isFinite(pageArea) || pageArea <= 0) return 5000;
                if (!Number.isFinite(estimatedRosterArea) || estimatedRosterArea <= 0) return 5000;
                const est = Math.ceil((targetPages * pageArea) / estimatedRosterArea) + 20;
                return Math.min(50000, Math.max(1, est));
            })();

            let bestDuplicateSets = 0;
            let bestLayout = baseLayout;

            // Exponential search for an upper bound that exceeds targetPages.
            let low = 0;
            let high = 1;
            while (high <= maxDuplicateSetsCap) {
                const layout = packWithDuplicateSets(high);
                if (layout.length <= targetPages) {
                    bestDuplicateSets = high;
                    bestLayout = layout;
                    low = high;
                    high = high * 2;
                } else {
                    break;
                }
            }
            high = Math.min(high, maxDuplicateSetsCap);

            // Binary search for the maximum duplicateSets that still fits.
            let left = low + 1;
            let right = high;
            while (left <= right) {
                const mid = Math.floor((left + right) / 2);
                const layout = packWithDuplicateSets(mid);
                if (layout.length <= targetPages) {
                    bestDuplicateSets = mid;
                    bestLayout = layout;
                    left = mid + 1;
                } else {
                    right = mid - 1;
                }
            }

            // Greedy partial-fill: after finding the maximum complete duplicate sets,
            // try adding individual images from the roster one at a time to fill
            // remaining space, so gaps don't go to waste.
            let partialFill = buildExpanded(bestDuplicateSets);
            for (const img of requestedImages) {
                const candidate = [...partialFill, { ...img, isRequired: false, duplicateSetIndex: bestDuplicateSets }];
                const trialLayout = this.packImagesRespectingSizeGroups(candidate, printableWidth, packingPrintableHeight, innerMargin, allowRotation);
                if (trialLayout.length <= targetPages) {
                    partialFill = candidate;
                    bestLayout = trialLayout;
                }
            }

            this.layout = bestLayout;
        }

        // For infinite height, compute and store the actual tight height per page.
        if (infiniteHeight) {
            for (const page of this.layout) {
                page.computedPaperHeight = Math.min(
                    INFINITE_HEIGHT_CAP_MM,
                    Math.max(this.computePageActualHeight(page, outerMargin), outerMargin * 2 + 1)
                );
            }
        } else {
            for (const page of this.layout) {
                delete page.computedPaperHeight;
            }
        }

        const effectiveDisplayHeight = infiniteHeight
            ? (this.layout[0]?.computedPaperHeight ?? paperHeight)
            : paperHeight;

        const previewSection = document.getElementById('preview');
        previewSection?.classList.remove('hidden');

        this.renderLayoutPreview(paperWidth, effectiveDisplayHeight, outerMargin);
        this.lastPreviewParams = { paperWidth, paperHeight: effectiveDisplayHeight, outerMargin };
        this.updateLayoutStats();

        this.setExportButtonsDisabled(false);
        previewSection?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }

    validateImageSizes(printableWidth, printableHeight, bleedMm = 0) {
        const infiniteHeight = this.isInfiniteHeight();
        const oversizedImages = [];

        // If printable area is invalid, treat all images as oversized.
        if (!Number.isFinite(printableWidth) || (!infiniteHeight && !Number.isFinite(printableHeight)) || printableWidth <= 0 || (!infiniteHeight && printableHeight <= 0)) {
            return this.images.map(img => ({
                ...img,
                maxWidth: 0,
                maxHeight: 0
            }));
        }

        const safeBleed = Number.isFinite(bleedMm) ? Math.max(0, bleedMm) : 0;
        const effectivePrintableH = infiniteHeight ? Infinity : printableHeight;

        this.images.forEach(img => {
            const effectiveW = img.width + (2 * safeBleed);
            const effectiveH = img.height + (2 * safeBleed);
            const canFitNormal = effectiveW <= printableWidth && effectiveH <= effectivePrintableH;
            const canFitRotated = effectiveH <= printableWidth && effectiveW <= effectivePrintableH;

            if (!canFitNormal && !canFitRotated) {
                // Largest size that fits in any orientation (long side × short side), minus bleed.
                const longSide = infiniteHeight ? Infinity : Math.max(printableWidth, printableHeight);
                const shortSide = infiniteHeight ? printableWidth : Math.min(printableWidth, printableHeight);
                oversizedImages.push({
                    ...img,
                    maxWidth: Number.isFinite(longSide) ? Math.max(0, longSide - (2 * safeBleed)) : Infinity,
                    maxHeight: Math.max(0, shortSide - (2 * safeBleed))
                });
            }
        });

        return oversizedImages;
    }

    showOversizedWarning(oversizedImages, printableWidth, printableHeight) {
        let warningMessage = `WARNING: The following images are too large to fit on the paper:\n\n`;
        warningMessage += `Printable area: ${this.formatLengthValue(Math.max(0, printableWidth))}${this.getUnitLabel()} × ${this.formatLengthValue(Math.max(0, printableHeight))}${this.getUnitLabel()}\n\n`;
        
        oversizedImages.forEach(img => {
            warningMessage += `• ${img.name}: ${this.formatLengthValue(img.width)}${this.getUnitLabel()} × ${this.formatLengthValue(img.height)}${this.getUnitLabel()}\n`;
            const maxW = Math.max(0, Math.max(printableWidth, printableHeight));
            const maxH = Math.max(0, Math.min(printableWidth, printableHeight));
            warningMessage += `  Max size (any orientation): ${this.formatLengthValue(maxW)}${this.getUnitLabel()} × ${this.formatLengthValue(maxH)}${this.getUnitLabel()}\n\n`;
        });
        
        warningMessage += `Please reduce the size of these images or increase the paper size/reduce margins.`;
        
        this.showInfoModal(warningMessage);
        
        // Highlight oversized images in the UI
        this.highlightOversizedImages(oversizedImages);
    }

    highlightOversizedImages(oversizedImages) {
        // Remove existing warnings
        document.querySelectorAll('.size-warning').forEach(el => el.remove());
        document.querySelectorAll('.image-config').forEach(el => el.classList.remove('oversized'));
        
        oversizedImages.forEach(img => {
            const config = document.querySelector(`[data-id="${img.id}"]`);
            if (config) {
                config.classList.add('oversized');
                
                const warning = document.createElement('div');
                warning.className = 'size-warning';
                warning.innerHTML = `<i class="fa-solid fa-triangle-exclamation" aria-hidden="true"></i> Too large for paper! Max: ${Number.isFinite(img.maxWidth) ? this.formatSizePair(img.maxWidth, img.maxHeight) : `${this.formatLengthValue(img.maxHeight)}${this.getUnitLabel()} on the short side`}`;
                config.appendChild(warning);
            }
        });
    }

    // Deterministic 2D rectangle packing (Skyline Bottom-Left).
    // Why Skyline:
    // - Much simpler than MaxRects
    // - Produces very "tidy" looking rows/columns
    // - Efficient for gang-sheet style layouts
    // Rotation is used only when it improves fit (and is never random).
    packImages(images, pageWidth, pageHeight, margin, allowRotation = true) {
        const eps = 1e-6;

        // Sort for packing efficiency and stability (deterministic)
        const sorted = [...images].sort((a, b) => {
            const aRequired = Boolean(a.isRequired);
            const bRequired = Boolean(b.isRequired);
            if (aRequired !== bRequired) return aRequired ? -1 : 1;
            const aArea = a.width * a.height;
            const bArea = b.width * b.height;
            if (bArea !== aArea) return bArea - aArea;
            const aMax = Math.max(a.width, a.height);
            const bMax = Math.max(b.width, b.height);
            if (bMax !== aMax) return bMax - aMax;
            return String(a.name).localeCompare(String(b.name));
        });

        const createPage = () => ({
            images: [],
            _skyline: [{ x: 0, y: 0, width: pageWidth }]
        });

        const pages = [];
        const tryPlaceOnPage = (page, img, rotationAllowed) => {
            const placement = this.skylineFindBestPosition(page._skyline, img, pageWidth, pageHeight, margin, rotationAllowed);
            if (!placement) return false;

            this.skylineAddLevel(page._skyline, placement.x, placement.y, placement.reserveWidth, placement.reserveHeight, eps);
            page.images.push({
                ...img,
                x: placement.x,
                y: placement.y,
                width: placement.placedWidth,
                height: placement.placedHeight,
                rotated: placement.rotated
            });
            return true;
        };

        const tryPlaceOnExistingPages = (img, rotationAllowed) => {
            for (const page of pages) {
                if (tryPlaceOnPage(page, img, rotationAllowed)) return true;
            }
            return false;
        };

        const placeOnNewPage = (img, rotationAllowed) => {
            const page = createPage();
            if (!tryPlaceOnPage(page, img, rotationAllowed)) return false;
            pages.push(page);
            return true;
        };

        for (const img of sorted) {
            // 1) Prefer unrotated on existing pages.
            if (tryPlaceOnExistingPages(img, false)) continue;

            // 2) If rotation is enabled, try rotated ONLY to avoid starting a new page.
            if (allowRotation && tryPlaceOnExistingPages(img, true)) continue;

            // 3) Start a new page (unrotated).
            if (placeOnNewPage(img, false)) continue;

            // 4) If unrotated won't even fit on an empty page, allow rotation on a new page.
            if (allowRotation && placeOnNewPage(img, true)) continue;

            console.error('Image too large to fit on page:', img);
        }

        // Strip internal packing state
        for (const page of pages) {
            delete page._skyline;
        }

        return pages;
    }

    skylineFindBestPosition(skyline, image, pageWidth, pageHeight, margin, allowRotation) {
        const eps = 1e-6;
        const orientations = [
            { w: image.width, h: image.height, rotated: false }
        ];
        if (allowRotation) orientations.push({ w: image.height, h: image.width, rotated: true });

        let best = null;
        for (const o of orientations) {
            for (let i = 0; i < skyline.length; i++) {
                const x = skyline[i].x;

                // Default: reserve trailing spacing on right/bottom.
                // If we are up against an edge, we allow dropping the trailing margin.
                let reserveW = o.w + margin;
                if (x + reserveW > pageWidth + eps && x + o.w <= pageWidth + eps) {
                    reserveW = o.w;
                }

                const fit = this.skylineFindMinY(skyline, i, reserveW, pageWidth, eps);
                if (!fit) continue;

                let reserveH = o.h + margin;
                if (fit.y + reserveH > pageHeight + eps && fit.y + o.h <= pageHeight + eps) {
                    reserveH = o.h;
                }

                if (fit.y + reserveH > pageHeight + eps) continue;

                const rotationPenalty = o.rotated ? 1 : 0;
                const bottom = fit.y + reserveH;

                const candidate = {
                    x,
                    y: fit.y,
                    placedWidth: o.w,
                    placedHeight: o.h,
                    reserveWidth: reserveW,
                    reserveHeight: reserveH,
                    rotated: o.rotated,
                    scoreY: fit.y,
                    scoreX: x,
                    scoreRot: rotationPenalty,
                    scoreBottom: bottom
                };

                if (!best) {
                    best = candidate;
                    continue;
                }

                // Bottom-left: minimize y, then x.
                if (candidate.scoreY !== best.scoreY) {
                    if (candidate.scoreY < best.scoreY) best = candidate;
                    continue;
                }
                if (candidate.scoreX !== best.scoreX) {
                    if (candidate.scoreX < best.scoreX) best = candidate;
                    continue;
                }
                if (candidate.scoreRot !== best.scoreRot) {
                    if (candidate.scoreRot < best.scoreRot) best = candidate;
                    continue;
                }
                if (candidate.scoreBottom !== best.scoreBottom) {
                    if (candidate.scoreBottom < best.scoreBottom) best = candidate;
                    continue;
                }
            }
        }

        return best;
    }

    skylineFindMinY(skyline, startIndex, width, pageWidth, eps) {
        const startX = skyline[startIndex].x;
        if (startX + width > pageWidth + eps) return null;

        let y = skyline[startIndex].y;
        let widthLeft = width;
        let i = startIndex;
        while (widthLeft > eps) {
            y = Math.max(y, skyline[i].y);
            widthLeft -= skyline[i].width;
            i += 1;
            if (i >= skyline.length && widthLeft > eps) return null;
        }

        return { x: startX, y };
    }

    skylineAddLevel(skyline, x, y, width, height, eps) {
        // Insert new node
        const newNode = { x, y: y + height, width };

        // Find insertion index
        let index = 0;
        while (index < skyline.length && skyline[index].x < x - eps) index++;
        skyline.splice(index, 0, newNode);

        // Remove/trim any nodes that overlap the new node horizontally
        for (let i = index + 1; i < skyline.length; i++) {
            const node = skyline[i];
            const prev = skyline[i - 1];
            const prevRight = prev.x + prev.width;

            if (node.x >= prevRight - eps) break;

            const shrink = prevRight - node.x;
            node.x += shrink;
            node.width -= shrink;
            if (node.width <= eps) {
                skyline.splice(i, 1);
                i--;
            }
        }

        // Merge adjacent nodes with the same y
        for (let i = 0; i < skyline.length - 1; i++) {
            if (Math.abs(skyline[i].y - skyline[i + 1].y) <= eps) {
                skyline[i].width += skyline[i + 1].width;
                skyline.splice(i + 1, 1);
                i--;
            }
        }
    }

    maxRectsPlace(page, image, margin, allowRotation) {
        if (!page._freeRects) page._freeRects = [{ x: 0, y: 0, width: Infinity, height: Infinity }];

        const binW = Number.isFinite(page._binWidth) ? page._binWidth : Infinity;
        const binH = Number.isFinite(page._binHeight) ? page._binHeight : Infinity;
        const best = this.maxRectsFindPosition(page._freeRects, image, margin, allowRotation, binW, binH);
        if (!best) return false;

        // Reserve margin on right/bottom by packing with inflated dimensions.
        const packedRect = {
            x: best.x,
            y: best.y,
            width: best.packedWidth,
            height: best.packedHeight
        };

        // Update free rects by splitting any nodes that intersect the placed rect
        const newFree = [];
        for (const free of page._freeRects) {
            if (!this.rectanglesOverlap(packedRect, free)) {
                newFree.push(free);
                continue;
            }

            // Split free rect into up to 4 rects around the placed rect
            // Above
            if (packedRect.y > free.y) {
                newFree.push({
                    x: free.x,
                    y: free.y,
                    width: free.width,
                    height: packedRect.y - free.y
                });
            }
            // Below
            const freeBottom = free.y + free.height;
            const placedBottom = packedRect.y + packedRect.height;
            if (placedBottom < freeBottom) {
                newFree.push({
                    x: free.x,
                    y: placedBottom,
                    width: free.width,
                    height: freeBottom - placedBottom
                });
            }
            // Left
            if (packedRect.x > free.x) {
                const leftWidth = packedRect.x - free.x;
                const top = Math.max(free.y, packedRect.y);
                const bottom = Math.min(free.y + free.height, packedRect.y + packedRect.height);
                const h = bottom - top;
                if (h > 0 && leftWidth > 0) {
                    newFree.push({ x: free.x, y: top, width: leftWidth, height: h });
                }
            }
            // Right
            const freeRight = free.x + free.width;
            const placedRight = packedRect.x + packedRect.width;
            if (placedRight < freeRight) {
                const rightWidth = freeRight - placedRight;
                const top = Math.max(free.y, packedRect.y);
                const bottom = Math.min(free.y + free.height, packedRect.y + packedRect.height);
                const h = bottom - top;
                if (h > 0 && rightWidth > 0) {
                    newFree.push({ x: placedRight, y: top, width: rightWidth, height: h });
                }
            }
        }

        page._freeRects = this.maxRectsPruneFreeList(newFree);

        page.images.push({
            ...image,
            x: best.x,
            y: best.y,
            width: best.placedWidth,
            height: best.placedHeight,
            rotated: best.rotated
        });

        return true;
    }

    maxRectsFindPosition(freeRects, image, margin, allowRotation, binWidth, binHeight) {
        const orientations = [];
        orientations.push({
            placedWidth: image.width,
            placedHeight: image.height,
            packedWidth: image.width + margin,
            packedHeight: image.height + margin,
            rotated: false
        });
        if (allowRotation) {
            orientations.push({
                placedWidth: image.height,
                placedHeight: image.width,
                packedWidth: image.height + margin,
                packedHeight: image.width + margin,
                rotated: true
            });
        }

        let best = null;
        for (const free of freeRects) {
            for (const o of orientations) {
                // Allow placements that fit exactly at the edge without forcing a trailing margin.
                // If there's not enough remaining space for the margin, drop the trailing margin.
                let packedW = o.packedWidth;
                let packedH = o.packedHeight;

                // If width fits but width+margin doesn't, allow packing without the trailing margin.
                if (o.placedWidth <= free.width && packedW > free.width) {
                    packedW = o.placedWidth;
                }
                if (o.placedHeight <= free.height && packedH > free.height) {
                    packedH = o.placedHeight;
                }

                if (packedW > free.width || packedH > free.height) continue;

                const leftoverH = free.width - packedW;
                const leftoverV = free.height - packedH;
                const shortSide = Math.min(leftoverH, leftoverV);
                const longSide = Math.max(leftoverH, leftoverV);

                // Rotation penalty keeps things visually consistent when both fit.
                const rotationPenalty = o.rotated ? 1 : 0;

                const candidate = {
                    x: free.x,
                    y: free.y,
                    placedWidth: o.placedWidth,
                    placedHeight: o.placedHeight,
                    packedWidth: packedW,
                    packedHeight: packedH,
                    rotated: o.rotated,
                    scoreShortSide: shortSide,
                    scoreLongSide: longSide,
                    scoreRotation: rotationPenalty
                };

                if (!best) {
                    best = candidate;
                    continue;
                }

                if (candidate.scoreShortSide !== best.scoreShortSide) {
                    if (candidate.scoreShortSide < best.scoreShortSide) best = candidate;
                    continue;
                }
                if (candidate.scoreLongSide !== best.scoreLongSide) {
                    if (candidate.scoreLongSide < best.scoreLongSide) best = candidate;
                    continue;
                }
                if (candidate.scoreRotation !== best.scoreRotation) {
                    if (candidate.scoreRotation < best.scoreRotation) best = candidate;
                    continue;
                }
                // Stable tie-break for an organized look: top-left first
                if (candidate.y !== best.y) {
                    if (candidate.y < best.y) best = candidate;
                    continue;
                }
                if (candidate.x !== best.x) {
                    if (candidate.x < best.x) best = candidate;
                    continue;
                }
            }
        }

        return best;
    }

    maxRectsPruneFreeList(freeRects) {
        // Remove empty/invalid rects
        const list = freeRects.filter(r => r.width > 0 && r.height > 0);

        // Remove rects that are fully contained in another rect
        const pruned = [];
        for (let i = 0; i < list.length; i++) {
            const a = list[i];
            let contained = false;
            for (let j = 0; j < list.length; j++) {
                if (i === j) continue;
                const b = list[j];
                if (this.rectContains(b, a)) {
                    contained = true;
                    break;
                }
            }
            if (!contained) pruned.push(a);
        }

        // Deterministic order to keep behavior stable
        pruned.sort((r1, r2) => {
            if (r1.y !== r2.y) return r1.y - r2.y;
            if (r1.x !== r2.x) return r1.x - r2.x;
            if (r1.width !== r2.width) return r1.width - r2.width;
            return r1.height - r2.height;
        });

        return pruned;
    }

    rectContains(outer, inner) {
        return (
            inner.x >= outer.x &&
            inner.y >= outer.y &&
            inner.x + inner.width <= outer.x + outer.width &&
            inner.y + inner.height <= outer.y + outer.height
        );
    }

    findBestPlacementOnPage(image, page, pageWidth, pageHeight, margin) {
        const placements = this.getAllPossiblePlacements(image, page, pageWidth, pageHeight, margin);
        
        console.log(`Finding placement for image ${image.name} (${this.formatLengthValue(image.width)}x${this.formatLengthValue(image.height)}${this.getUnitLabel()})`);
        console.log(`Page has ${page.images.length} existing images`);
        console.log(`Found ${placements.length} possible placements`);
        
        if (placements.length === 0) {
            return null;
        }
        
        // Sort placements by preference:
        // 1. Orientation that leaves more usable space for future items
        // 2. Bottom-left positioning (y first, then x)
        // 3. Least wasted space
        const occupied = this.getOccupiedRectangles(page, margin);
        placements.sort((a, b) => {
            // Calculate remaining space efficiency for each placement
            const aRemainingSpace = this.calculateRemainingUsableSpace(a, pageWidth, pageHeight, occupied);
            const bRemainingSpace = this.calculateRemainingUsableSpace(b, pageWidth, pageHeight, occupied);
            
            // Strongly prefer placements that leave more usable space
            const spaceDiff = bRemainingSpace - aRemainingSpace;
            if (Math.abs(spaceDiff) > pageWidth * pageHeight * 0.05) { // 5% difference threshold
                return spaceDiff;
            }
            
            // If space efficiency is similar, prefer bottom-left positioning
            const aY = a.y;
            const bY = b.y;
            if (Math.abs(aY - bY) > 1) {
                return aY - bY; // Prefer lower y position
            }
            
            const aX = a.x;
            const bX = b.x;
            if (Math.abs(aX - bX) > 1) {
                return aX - bX; // Prefer left x position
            }

            return a.wastedSpace - b.wastedSpace;
        });        
        
        const bestPlacement = placements[0];
        console.log(`Best placement: (${bestPlacement.x}, ${bestPlacement.y}) ${bestPlacement.width}x${bestPlacement.height} rotated: ${bestPlacement.rotated}`);
        
        return bestPlacement;
    }

    getAllPossiblePlacements(image, page, pageWidth, pageHeight, margin) {
        const placements = [];
        const occupied = this.getOccupiedRectangles(page, margin);
        
        // Try both orientations
        const orientations = [
            { width: image.width, height: image.height, rotated: false },
            { width: image.height, height: image.width, rotated: true }
        ];
        
        for (const orientation of orientations) {
            // Generate candidate positions
            const candidates = this.generateCandidatePositions(occupied, pageWidth, pageHeight, orientation.width, orientation.height);
            
            for (const pos of candidates) {
                if (this.canPlaceAt(pos.x, pos.y, orientation.width, orientation.height, occupied, pageWidth, pageHeight)) {
                    placements.push({
                        x: pos.x,
                        y: pos.y,
                        width: orientation.width,
                        height: orientation.height,
                        rotated: orientation.rotated,
                        wastedSpace: this.calculateWastedSpace(pos.x, pos.y, orientation.width, orientation.height, occupied, pageWidth, pageHeight)
                    });
                }
            }
        }
        
        return placements;
    }

    getOccupiedRectangles(page, margin) {
        return page.images.map(img => ({
            x: img.x,
            y: img.y,
            width: img.width + margin, // Only add margin to the right and bottom
            height: img.height + margin
        }));
    }

    generateCandidatePositions(occupied, pageWidth, pageHeight, itemWidth, itemHeight) {
        const candidates = new Set();
        
        // Add corner positions
        candidates.add(`0,0`);
        
        // Add positions adjacent to existing items
        for (const rect of occupied) {
            // Right edge - this is key for horizontal placement
            const rightX = rect.x + rect.width;
            if (rightX + itemWidth <= pageWidth) {
                candidates.add(`${rightX},${rect.y}`);
                // Also try aligning with the bottom of the existing item
                const bottomAlignY = rect.y + rect.height - itemHeight;
                if (bottomAlignY >= 0) {
                    candidates.add(`${rightX},${bottomAlignY}`);
                }
            }
            
            // Bottom edge
            const bottomY = rect.y + rect.height;
            if (bottomY + itemHeight <= pageHeight) {
                candidates.add(`${rect.x},${bottomY}`);
                // Also try aligning with the right edge of the existing item
                const rightAlignX = rect.x + rect.width - itemWidth;
                if (rightAlignX >= 0) {
                    candidates.add(`${rightAlignX},${bottomY}`);
                }
            }
            
            // Top edge (for items that might fit above)
            const topY = rect.y - itemHeight;
            if (topY >= 0) {
                candidates.add(`${rect.x},${topY}`);
            }
            
            // Left edge (for items that might fit to the left)
            const leftX = rect.x - itemWidth;
            if (leftX >= 0) {
                candidates.add(`${leftX},${rect.y}`);
            }
        }
        
        // Convert to array of position objects and filter valid positions
        return Array.from(candidates).map(pos => {
            const [x, y] = pos.split(',').map(Number);
            return { x, y };
        }).filter(pos => 
            pos.x >= 0 && pos.y >= 0 && 
            pos.x + itemWidth <= pageWidth && 
            pos.y + itemHeight <= pageHeight
        );
    }

    canPlaceAt(x, y, width, height, occupied, pageWidth, pageHeight) {
        // Check bounds
        if (x < 0 || y < 0 || x + width > pageWidth || y + height > pageHeight) {
            return false;
        }
        
        // Check overlap with existing items
        const newRect = { x, y, width, height };
        for (const rect of occupied) {
            if (this.rectanglesOverlap(newRect, rect)) {
                return false;
            }
        }
        
        return true;
    }

    rectanglesOverlap(rect1, rect2) {
        return !(rect1.x >= rect2.x + rect2.width ||
                rect2.x >= rect1.x + rect1.width ||
                rect1.y >= rect2.y + rect2.height ||
                rect2.y >= rect1.y + rect1.height);
    }

    calculateWastedSpace(x, y, width, height, occupied, pageWidth, pageHeight) {
        // Simple heuristic: calculate unused space around the placement
        const rightSpace = pageWidth - (x + width);
        const bottomSpace = pageHeight - (y + height);
        return rightSpace * bottomSpace;
    }

    calculateRemainingUsableSpace(placement, pageWidth, pageHeight, occupied) {
        // Create a temporary occupied list with this placement added
        const newOccupied = [...occupied, {
            x: placement.x,
            y: placement.y,
            width: placement.width,
            height: placement.height
        }];
        
        // Calculate the largest rectangular space that remains free
        let maxRemainingRect = 0;
        
        // Check right side
        const rightX = placement.x + placement.width;
        if (rightX < pageWidth) {
            const rightWidth = pageWidth - rightX;
            const rightHeight = Math.min(pageHeight - placement.y, placement.height);
            maxRemainingRect = Math.max(maxRemainingRect, rightWidth * rightHeight);
        }
        
        // Check bottom side
        const bottomY = placement.y + placement.height;
        if (bottomY < pageHeight) {
            const bottomHeight = pageHeight - bottomY;
            const bottomWidth = Math.min(pageWidth - placement.x, placement.width);
            maxRemainingRect = Math.max(maxRemainingRect, bottomWidth * bottomHeight);
        }
        
        // Check bottom-right corner
        if (rightX < pageWidth && bottomY < pageHeight) {
            const cornerWidth = pageWidth - rightX;
            const cornerHeight = pageHeight - bottomY;
            maxRemainingRect = Math.max(maxRemainingRect, cornerWidth * cornerHeight);
        }
        
        return maxRemainingRect;
    }

    renderLayoutPreview(paperWidth, paperHeight, outerMargin) {
        const preview = document.getElementById('layoutPreview');
        preview.innerHTML = '';

        this.layout.forEach((page, index) => {
            const effectivePaperHeight = page.computedPaperHeight ?? paperHeight;
            const pageDiv = document.createElement('div');
            pageDiv.className = 'page-preview';

            const aspectRatio = paperWidth / effectivePaperHeight;
            const isMobile = window.innerWidth < 640;
            const containerWidth = isMobile
                ? Math.min(300, window.innerWidth - 72)
                : Math.min(300, window.innerWidth * 0.25);
            const previewWidth = containerWidth;
            const previewHeight = previewWidth / aspectRatio;
            const scale = previewWidth / paperWidth;

            pageDiv.innerHTML = `
                <div class="page-content" style="width: ${previewWidth}px; height: ${previewHeight}px; overflow: hidden; position: relative;">
                </div>
            `;

            const pageContent = pageDiv.querySelector('.page-content');

            const canvas = document.createElement('canvas');
            canvas.style.width = `${previewWidth}px`;
            canvas.style.height = `${previewHeight}px`;
            canvas.style.display = 'block';
            pageContent.appendChild(canvas);

            preview.appendChild(pageDiv);

            this.drawPagePreviewToCanvas(canvas, page, paperWidth, effectivePaperHeight, outerMargin, scale);
        });
    }

    updateLayoutStats() {
        const totalImages = this.layout.reduce((sum, page) => sum + (page.images?.length || 0), 0);
        const totalPages = this.layout.length;
        const infiniteHeight = this.isInfiniteHeight();

        const secondStat = (() => {
            if (infiniteHeight && totalPages === 1) {
                const h = this.layout[0]?.computedPaperHeight;
                const value = Number.isFinite(h) ? this.formatLengthValue(h) + this.getUnitLabel() : '—';
                return `<div class="stat-value">${value}</div><div class="stat-label">Sheet Height</div>`;
            }
            return `<div class="stat-value">${totalPages}</div><div class="stat-label">Pages Required</div>`;
        })();

        const stats = document.getElementById('layoutStats');
        stats.innerHTML = `
            <div class="stats-grid">
                <div class="stat-item">
                    <div class="stat-value">${totalImages}</div>
                    <div class="stat-label">Total Images</div>
                </div>
                <div class="stat-item">
                    ${secondStat}
                </div>
            </div>
        `;
    }

    getFillUntilPages() {
        const el = document.getElementById('fillUntilPages');
        const raw = el ? String(el.value).trim() : '';
        const parsed = Number.parseInt(raw, 10);
        if (!Number.isFinite(parsed) || parsed < 1) return 1;
        return parsed;
    }

    isFillUntilEnabled() {
        return Boolean(document.getElementById('fillUntilPagesEnabled')?.checked);
    }

    setFillUntilPagesMin(minPages) {
        const el = document.getElementById('fillUntilPages');
        if (!el) return;

        const safeMin = Math.max(1, Math.floor(Number(minPages) || 1));
        el.min = String(safeMin);

        const current = this.getFillUntilPages();
        if (current < safeMin) {
            this.setFillUntilPagesInputValue(safeMin);
        }
    }

    getPdfCompressionSetting() {
        const el = document.getElementById('pdfCompression');
        const v = el ? String(el.value || '').trim() : '';
        return v || 'perfect';
    }

    getPdfCompressionOptions() {
        const setting = this.getPdfCompressionSetting();

        // jsPDF's addImage supports an optional compression mode for PNG (Flate) and JPEG.
        // For lossless modes we keep PNG; for tiers we convert to JPEG at varying quality.
        switch (setting) {
            case 'high':
                return { outputFormat: 'JPEG', jsPdfCompression: 'MEDIUM', jpegQuality: 0.9 };
            case 'medium':
                return { outputFormat: 'JPEG', jsPdfCompression: 'MEDIUM', jpegQuality: 0.8 };
            case 'low':
                return { outputFormat: 'JPEG', jsPdfCompression: 'FAST', jpegQuality: 0.65 };
            case 'perfect':
            default:
                return { outputFormat: 'PNG', jsPdfCompression: 'NONE', jpegQuality: null };
        }
    }

    setFillUntilPagesInputValue(value) {
        const el = document.getElementById('fillUntilPages');
        if (!el) return;
        const v = Math.max(1, Math.floor(Number(value)));
        el.value = String(Number.isFinite(v) ? v : 1);
    }

    computeMinimumPagesRequired() {
        if (!this.images || this.images.length === 0) return 1;

        const { paperWidth, paperHeight, outerMargin, innerMargin } = this.getPaperSettingsMm();
        const { marginMm: bleedMm } = this.getBleedSettingsMm();
        const allowRotation = Boolean(document.getElementById('rotateImages')?.checked);
        const infiniteHeight = this.isInfiniteHeight();
        const paperIssue = this.getPaperSettingsIssue(paperWidth, paperHeight, outerMargin);
        if (paperIssue) return 1;

        const printableWidth = paperWidth - (2 * outerMargin);
        const packingPrintableHeight = infiniteHeight
            ? (INFINITE_HEIGHT_CAP_MM - (2 * outerMargin))
            : (paperHeight - (2 * outerMargin));
        if (!Number.isFinite(printableWidth) || !Number.isFinite(packingPrintableHeight) || printableWidth <= 0 || packingPrintableHeight <= 0) return 1;

        const oversizedImages = this.validateImageSizes(printableWidth, packingPrintableHeight, bleedMm);
        if (oversizedImages.length > 0) return 1;

        if (!allowRotation) {
            const requiresRotation = this.images.filter(img =>
                (img.width + (2 * bleedMm)) > printableWidth ||
                (!infiniteHeight && (img.height + (2 * bleedMm)) > packingPrintableHeight)
            );
            if (requiresRotation.length > 0) return 1;
        }

        const requestedImages = [];
        this.images.forEach(img => {
            const copies = Math.max(1, Math.floor(Number(img.copies) || 1));
            for (let i = 0; i < copies; i++) {
                const safeBleed = Number.isFinite(bleedMm) ? Math.max(0, bleedMm) : 0;
                requestedImages.push({
                    ...img,
                    contentWidth: img.width,
                    contentHeight: img.height,
                    bleedMarginMm: safeBleed,
                    width: img.width + (2 * safeBleed),
                    height: img.height + (2 * safeBleed),
                    copyIndex: i,
                    originalId: img.id
                });
            }
        });

        const layout = this.packImagesRespectingSizeGroups(requestedImages, printableWidth, packingPrintableHeight, innerMargin, allowRotation);
        return Math.max(1, layout.length);
    }

    markLayoutStale({ resetFillUntilPages = true } = {}) {
        this.layout = [];
        this.lastPreviewParams = null;

        this.setExportButtonsDisabled(true);

        const preview = document.getElementById('layoutPreview');
        if (preview) preview.innerHTML = '';

        const stats = document.getElementById('layoutStats');
        if (stats) stats.innerHTML = '';

        if (resetFillUntilPages) {
            this.setFillUntilPagesMin(this.computeMinimumPagesRequired());
        }
    }

    setExportButtonsDisabled(disabled) {
        const btns = [
            document.getElementById('exportPDFBottom'),
            document.getElementById('exportPNGBottom')
        ].filter(Boolean);

        for (const btn of btns) {
            btn.disabled = Boolean(disabled);
        }
    }

    async exportToPDF() {
        if (this._exportState?.inProgress) {
            return;
        }
        if (this.layout.length === 0) {
            this.showInfoModal('Press Generate Layout first.');
            return;
        }

        const { cancelBtn } = this.getExportUi();
        const abortController = new AbortController();
        this._exportState = {
            inProgress: true,
            abortController
        };

        this.setExportButtonsDisabled(true);
        if (cancelBtn) {
            cancelBtn.disabled = false;
            cancelBtn.textContent = 'Cancel';
        }

        this.setExportOverlayVisible(true);

        const { jsPDF } = window.jspdf;
        const { paperWidth, paperHeight, outerMargin } = this.getPaperSettingsMm();
        const { enabled: bleedEnabled } = this.getBleedSettingsMm();
        const { outputFormat, jsPdfCompression, jpegQuality } = this.getPdfCompressionOptions();

        const getPageHeight = (page) => page.computedPaperHeight ?? paperHeight;
        const firstPageHeight = getPageHeight(this.layout[0]);

        const pdf = new jsPDF({
            orientation: paperWidth > firstPageHeight ? 'landscape' : 'portrait',
            unit: 'mm',
            format: [paperWidth, firstPageHeight]
        });

        const totalImages = this.layout.reduce((sum, page) => sum + (page.images?.length || 0), 0);
        let completed = 0;

        // Copies share one encoded image: encode once per image and orientation, embed once per alias.
        const encodedImages = new Map();
        const getEncodedImage = async (img) => {
            const key = `${img.originalId ?? img.id}-${img.rotated ? 'r' : 'u'}`;
            if (!encodedImages.has(key)) {
                encodedImages.set(key, this.loadImageForPDF(img, abortController.signal, { outputFormat, jpegQuality }));
            }
            return { alias: `sb-${key}`, data: await encodedImages.get(key) };
        };

        const throwIfAborted = () => {
            if (abortController.signal.aborted) {
                throw new DOMException('Export canceled', 'AbortError');
            }
        };

        try {
            this.setExportProgress(0, totalImages, 'Preparing…');
            throwIfAborted();

            for (let pageIndex = 0; pageIndex < this.layout.length; pageIndex++) {
                throwIfAborted();
                const page = this.layout[pageIndex];
                if (pageIndex > 0) {
                    pdf.addPage([paperWidth, getPageHeight(page)]);
                }

                this.setExportProgress(completed, totalImages, `Rendering page ${pageIndex + 1}/${this.layout.length}…`);

                for (const img of page.images) {
                    throwIfAborted();
                    try {
                        const { alias, data: imageData } = await getEncodedImage(img);
                        throwIfAborted();

                        const bleedMm = Number.isFinite(img.bleedMarginMm) ? Math.max(0, img.bleedMarginMm) : 0;
                        const innerW = Math.max(0, img.width - 2 * bleedMm);
                        const innerH = Math.max(0, img.height - 2 * bleedMm);

                        // Draw dashed bleed border (outer box).
                        if (bleedEnabled && bleedMm > 0) {
                            pdf.setDrawColor(220, 38, 38);
                            pdf.setLineWidth(0.2);
                            if (typeof pdf.setLineDashPattern === 'function') {
                                pdf.setLineDashPattern([2, 2], 0);
                            } else if (typeof pdf.setLineDash === 'function') {
                                pdf.setLineDash([2, 2], 0);
                            }
                            pdf.rect(
                                outerMargin + img.x,
                                outerMargin + img.y,
                                img.width,
                                img.height
                            );
                            if (typeof pdf.setLineDashPattern === 'function') {
                                pdf.setLineDashPattern([], 0);
                            } else if (typeof pdf.setLineDash === 'function') {
                                pdf.setLineDash([], 0);
                            }
                        }

                        pdf.addImage(
                            imageData,
                            outputFormat,
                            outerMargin + img.x + bleedMm,
                            outerMargin + img.y + bleedMm,
                            innerW,
                            innerH,
                            alias,
                            jsPdfCompression
                        );
                    } catch (error) {
                        if (error && (error.name === 'AbortError' || error.message === 'Export canceled')) {
                            throw error;
                        }
                        console.error('Error adding image to PDF:', error);
                    } finally {
                        completed += 1;
                        this.setExportProgress(completed, totalImages, `Rendering page ${pageIndex + 1}/${this.layout.length}…`);
                    }
                }
            }

            throwIfAborted();
            this.setExportProgress(totalImages, totalImages, 'Saving PDF…');
            pdf.save('sheetbuilder-layout.pdf');
            this.setExportProgress(totalImages, totalImages, 'Done');
        } catch (error) {
            if (error && error.name === 'AbortError') {
                this.setExportProgress(completed, totalImages, 'Canceled');
                return;
            }
            console.error('Export failed:', error);
            this.showInfoModal('PDF export failed. Please try again. If it keeps failing, try a lower PDF quality or fewer images.');
        } finally {
            window.setTimeout(() => {
                this.setExportOverlayVisible(false);
            }, 150);

            this.setExportButtonsDisabled(false);
            this._exportState = {
                inProgress: false,
                abortController: null
            };
        }
    }

    loadImageForPDF(imgData, abortSignal, options = {}) {
        const {
            outputFormat = 'PNG',
            jpegQuality = 0.85
        } = options;

        return new Promise((resolve, reject) => {
            const img = new Image();

            const abort = () => {
                try {
                    img.onload = null;
                    img.onerror = null;
                    img.src = '';
                } catch {
                    // ignore
                }
                reject(new DOMException('Export canceled', 'AbortError'));
            };

            if (abortSignal?.aborted) {
                abort();
                return;
            }

            const onAbort = () => abort();
            if (abortSignal) {
                abortSignal.addEventListener('abort', onAbort, { once: true });
            }

            img.onload = () => {
                const canvas = document.createElement('canvas');
                const ctx = canvas.getContext('2d');

                if (abortSignal) {
                    abortSignal.removeEventListener('abort', onAbort);
                }

                if (abortSignal?.aborted) {
                    reject(new DOMException('Export canceled', 'AbortError'));
                    return;
                }
                
                const isJpeg = String(outputFormat).toUpperCase() === 'JPEG';
                canvas.width = imgData.rotated ? img.height : img.width;
                canvas.height = imgData.rotated ? img.width : img.height;

                // JPEG has no transparency, so it gets a white background. PNG keeps the
                // transparent areas (needed for DTF transfers).
                if (isJpeg) {
                    ctx.fillStyle = 'white';
                    ctx.fillRect(0, 0, canvas.width, canvas.height);
                }

                if (imgData.rotated) {
                    ctx.translate(canvas.width / 2, canvas.height / 2);
                    ctx.rotate(Math.PI / 2);
                    ctx.drawImage(img, -img.width / 2, -img.height / 2);
                } else {
                    ctx.drawImage(img, 0, 0);
                }

                if (isJpeg) {
                    // JPEG is lossy; keep the white background fill above.
                    const q = Number.isFinite(jpegQuality) ? Math.min(1, Math.max(0.1, jpegQuality)) : 0.85;
                    resolve(canvas.toDataURL('image/jpeg', q));
                    return;
                }

                // Default: lossless PNG.
                resolve(canvas.toDataURL('image/png'));
            };
            img.onerror = (e) => {
                if (abortSignal) {
                    abortSignal.removeEventListener('abort', onAbort);
                }
                reject(e);
            };
            img.src = imgData.dataUrl;
        });
    }

    // Browsers write PNGs without a resolution, so other software assumes 72 DPI and opens them
    // at the wrong physical size. Insert a pHYs chunk (pixels per metre) right after IHDR.
    async addPngDpi(blob, dpi) {
        try {
            const bytes = new Uint8Array(await blob.arrayBuffer());
            const view = new DataView(bytes.buffer);
            const isPng = bytes.length > 33 && view.getUint32(0) === 0x89504E47 && view.getUint32(12) === 0x49484452; // IHDR
            if (!isPng || this.parsePngDpi(view)) return blob; // not a PNG, or it already has a resolution
            const ppm = Math.round(dpi / 0.0254);
            const chunk = new Uint8Array(21);
            const c = new DataView(chunk.buffer);
            c.setUint32(0, 9);
            chunk.set([0x70, 0x48, 0x59, 0x73], 4); // "pHYs"
            c.setUint32(8, ppm);
            c.setUint32(12, ppm);
            chunk[16] = 1; // unit: metre
            c.setUint32(17, this.crc32(chunk.subarray(4, 17)));
            const ihdrEnd = 8 + 12 + view.getUint32(8);
            return new Blob([bytes.subarray(0, ihdrEnd), chunk, bytes.subarray(ihdrEnd)], { type: 'image/png' });
        } catch (error) {
            console.warn('Could not add DPI to PNG:', error);
            return blob;
        }
    }

    crc32(data) {
        if (!SheetBuilder._crcTable) {
            const table = new Uint32Array(256);
            for (let n = 0; n < 256; n++) {
                let c = n;
                for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
                table[n] = c >>> 0;
            }
            SheetBuilder._crcTable = table;
        }
        let crc = 0xFFFFFFFF;
        for (let i = 0; i < data.length; i++) crc = SheetBuilder._crcTable[(crc ^ data[i]) & 0xFF] ^ (crc >>> 8);
        return (crc ^ 0xFFFFFFFF) >>> 0;
    }

    getPngResolutionDpi() {
        const el = document.getElementById('pngResolution');
        const val = parseInt(el?.value || '300', 10);
        return Number.isFinite(val) && val > 0 ? val : 300;
    }

    async exportToPNG() {
        if (this._exportState?.inProgress) return;
        if (this.layout.length === 0) {
            this.showInfoModal('Press Generate Layout first.');
            return;
        }

        const abortController = new AbortController();
        this._exportState = { inProgress: true, abortController };

        this.setExportButtonsDisabled(true);
        const { cancelBtn } = this.getExportUi();
        if (cancelBtn) {
            cancelBtn.disabled = false;
            cancelBtn.textContent = 'Cancel';
        }

        const exportTitle = document.getElementById('exportTitle');
        if (exportTitle) exportTitle.textContent = 'Exporting to PNG…';
        this.setExportOverlayVisible(true);

        const DPI = this.getPngResolutionDpi();
        const PX_PER_MM = DPI / 25.4;
        const { paperWidth, paperHeight, outerMargin } = this.getPaperSettingsMm();
        const { enabled: bleedEnabled } = this.getBleedSettingsMm();
        const getPageHeightPNG = (page) => page.computedPaperHeight ?? paperHeight;

        const totalImages = this.layout.reduce((sum, page) => sum + (page.images?.length || 0), 0);
        let completed = 0;

        const throwIfAborted = () => {
            if (abortController.signal.aborted) throw new DOMException('Export canceled', 'AbortError');
        };

        try {
            this.setExportProgress(0, totalImages, 'Preparing…');
            throwIfAborted();

            const zip = window.JSZip ? new window.JSZip() : null;
            const blobs = [];

            for (let pageIndex = 0; pageIndex < this.layout.length; pageIndex++) {
                throwIfAborted();
                const page = this.layout[pageIndex];
                this.setExportProgress(completed, totalImages, `Rendering page ${pageIndex + 1}/${this.layout.length}…`);

                const canvas = document.createElement('canvas');
                canvas.width = Math.round(paperWidth * PX_PER_MM);
                canvas.height = Math.round(getPageHeightPNG(page) * PX_PER_MM);
                const ctx = canvas.getContext('2d');

                for (const img of page.images) {
                    throwIfAborted();
                    try {
                        const imgEl = await this.loadImageElement(img.dataUrl);
                        throwIfAborted();

                        const bleedMm = Number.isFinite(img.bleedMarginMm) ? Math.max(0, img.bleedMarginMm) : 0;
                        const innerW = Math.max(0, img.width - 2 * bleedMm);
                        const innerH = Math.max(0, img.height - 2 * bleedMm);
                        const destX = (outerMargin + img.x + bleedMm) * PX_PER_MM;
                        const destY = (outerMargin + img.y + bleedMm) * PX_PER_MM;
                        const destW = innerW * PX_PER_MM;
                        const destH = innerH * PX_PER_MM;

                        if (img.rotated) {
                            ctx.save();
                            ctx.translate(destX + destW / 2, destY + destH / 2);
                            ctx.rotate(Math.PI / 2);
                            ctx.drawImage(imgEl, -destH / 2, -destW / 2, destH, destW);
                            ctx.restore();
                        } else {
                            ctx.drawImage(imgEl, destX, destY, destW, destH);
                        }
                    } catch (error) {
                        if (error?.name === 'AbortError') throw error;
                        console.error('Error drawing image to PNG canvas:', error);
                    } finally {
                        completed += 1;
                        this.setExportProgress(completed, totalImages, `Rendering page ${pageIndex + 1}/${this.layout.length}…`);
                    }
                }

                throwIfAborted();
                const filename = this.layout.length === 1
                    ? 'sheetbuilder-layout.png'
                    : `sheetbuilder-layout-page${pageIndex + 1}.png`;

                const rawBlob = await new Promise((resolve, reject) => {
                    canvas.toBlob(b => b ? resolve(b) : reject(new Error('Failed to create PNG blob')), 'image/png');
                });
                const blob = await this.addPngDpi(rawBlob, DPI);

                blobs.push({ filename, blob });
            }

            throwIfAborted();

            if (blobs.length === 1) {
                // Single page — download directly
                const url = URL.createObjectURL(blobs[0].blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = blobs[0].filename;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            } else if (zip) {
                this.setExportProgress(totalImages, totalImages, 'Creating ZIP…');
                for (const { filename, blob } of blobs) {
                    zip.file(filename, blob);
                }
                const zipBlob = await zip.generateAsync({ type: 'blob' });
                const url = URL.createObjectURL(zipBlob);
                const a = document.createElement('a');
                a.href = url;
                a.download = 'sheetbuilder-layout.zip';
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            } else {
                // JSZip not available, fall back to individual downloads
                for (const { filename, blob } of blobs) {
                    const url = URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = filename;
                    document.body.appendChild(a);
                    a.click();
                    document.body.removeChild(a);
                    URL.revokeObjectURL(url);
                }
            }

            this.setExportProgress(totalImages, totalImages, 'Done');
        } catch (error) {
            if (error?.name === 'AbortError') {
                this.setExportProgress(completed, totalImages, 'Canceled');
                return;
            }
            console.error('PNG export failed:', error);
            this.showInfoModal('PNG export failed. Please try again. If it keeps failing, try a lower PNG resolution.');
        } finally {
            if (exportTitle) exportTitle.textContent = 'Exporting to PDF…';
            window.setTimeout(() => { this.setExportOverlayVisible(false); }, 150);
            this.setExportButtonsDisabled(false);
            this._exportState = { inProgress: false, abortController: null };
        }
    }
}

// Initialize the application
const sheetBuilder = new SheetBuilder();