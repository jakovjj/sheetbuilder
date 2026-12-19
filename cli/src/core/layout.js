import { packRespectingSizeGroups } from './pack.js';
import { MM_PER_INCH } from './units.js';

// Auto-height sheets pack into this tall a column, then shrink to fit (same cap as the website).
export const INFINITE_HEIGHT_CAP_MM = 20000;

export class LayoutError extends Error {
    constructor(code, message, details = {}) {
        super(message);
        this.name = 'LayoutError';
        this.code = code;
        this.details = details;
    }
}

// settings: { paperWidth, paperHeight (null = auto height), outerMargin, spacing, bleed, allowRotation }
export function printableArea(settings) {
    const { paperWidth, paperHeight, outerMargin } = settings;
    const auto = paperHeight == null;
    if (!Number.isFinite(paperWidth) || paperWidth <= 0) throw new LayoutError('invalid_sheet', 'Sheet width must be greater than 0.');
    if (!auto && (!Number.isFinite(paperHeight) || paperHeight <= 0)) throw new LayoutError('invalid_sheet', 'Sheet height must be greater than 0.');
    if (!Number.isFinite(outerMargin) || outerMargin < 0) throw new LayoutError('invalid_sheet', 'Outer margin cannot be negative.');
    const width = paperWidth - 2 * outerMargin;
    const height = auto ? INFINITE_HEIGHT_CAP_MM - 2 * outerMargin : paperHeight - 2 * outerMargin;
    if (width <= 0 || height <= 0) {
        throw new LayoutError('margin_too_large', 'Outer margin is too large for the sheet: nothing is left to print on.');
    }
    return { width, height, auto };
}

// Largest box (mm) one image may occupy, used when sizing images automatically.
export function maxImageBox(settings) {
    const area = printableArea(settings);
    const bleed = Math.max(0, settings.bleed || 0);
    const w = area.width - 2 * bleed;
    const h = area.auto ? Infinity : area.height - 2 * bleed;
    if (!(w > 0) || !(h > 0)) return null;
    return { w, h, allowRotation: settings.allowRotation !== false };
}

// Print size from pixels: saved file DPI (sizeMode "file") or the fallback DPI, scaled down to fit the sheet.
// Mirrors computeSizeFromPixels() on the website.
export function autoSize({ pixelWidth, pixelHeight, fileDpi }, { sizeMode = 'file', dpi = 300 } = {}, box = null) {
    const fromFile = sizeMode === 'file' && Number.isFinite(fileDpi) && fileDpi > 0;
    const useDpi = fromFile ? fileDpi : dpi;
    let width = (pixelWidth / useDpi) * MM_PER_INCH;
    let height = (pixelHeight / useDpi) * MM_PER_INCH;
    let fitted = false;
    if (box) {
        const scaleFor = (bw, bh) => Math.min(1, bw / width, bh / height);
        let scale = scaleFor(box.w, box.h);
        if (box.allowRotation) scale = Math.max(scale, scaleFor(box.h, box.w));
        if (scale < 1) {
            scale *= 0.99999; // float safety so the oversize check never trips
            width *= scale;
            height *= scale;
            fitted = true;
        }
    }
    return { width, height, fitted, guessed: sizeMode === 'file' && !fromFile, dpiUsed: useDpi };
}

// Resolve the final size for an image from what was asked for.
// Both sides given: exact box (art is stretched if the aspect ratio differs). One side: keep aspect ratio.
export function resolveSize(img, requested, sizing, box) {
    const aspect = img.pixelWidth / img.pixelHeight;
    const w = requested?.width ?? null;
    const h = requested?.height ?? null;
    if (w != null && h != null) {
        const stretch = Math.abs((w / h) / aspect - 1);
        return { width: w, height: h, source: 'requested', stretched: stretch > 0.02 ? stretch : 0 };
    }
    if (w != null) return { width: w, height: w / aspect, source: 'requested' };
    if (h != null) return { width: h * aspect, height: h, source: 'requested' };
    const a = autoSize(img, sizing, box);
    return { width: a.width, height: a.height, source: a.guessed ? 'fallback-dpi' : (sizing.sizeMode === 'file' ? 'file-dpi' : 'pixels'), fitted: a.fitted, guessed: a.guessed };
}

// DPI the image prints at in its final size (worst axis).
export function effectiveDpi(img) {
    if (!(img.pixelWidth > 0) || !(img.width > 0)) return null;
    return Math.min(img.pixelWidth / (img.width / MM_PER_INCH), img.pixelHeight / (img.height / MM_PER_INCH));
}

function checkFits(images, area, settings) {
    const bleed = Math.max(0, settings.bleed || 0);
    const maxH = area.auto ? Infinity : area.height;
    const oversized = [];
    const needRotation = [];
    for (const img of images) {
        const w = img.width + 2 * bleed;
        const h = img.height + 2 * bleed;
        const normal = w <= area.width && h <= maxH;
        const rotated = h <= area.width && w <= maxH;
        if (!normal && !rotated) oversized.push(img);
        else if (!normal && settings.allowRotation === false) needRotation.push(img);
    }
    if (oversized.length) {
        throw new LayoutError('image_too_large',
            `${oversized.length} image(s) are too large for the printable area (${fmt(area.width)} × ${area.auto ? 'auto' : fmt(area.height)} mm${bleed ? `, minus ${fmt(bleed)} mm bleed on each side` : ''}). Make them smaller, use a bigger sheet or reduce the margins.`,
            { images: oversized.map(i => ({ name: i.name, width: i.width, height: i.height })), printableWidth: area.width, printableHeight: area.auto ? null : area.height });
    }
    if (needRotation.length) {
        throw new LayoutError('rotation_required',
            `${needRotation.length} image(s) only fit when rotated, but rotation is off. Allow rotation or make them smaller.`,
            { images: needRotation.map(i => ({ name: i.name, width: i.width, height: i.height })) });
    }
}

const fmt = (n) => (Math.round(n * 10) / 10).toString();

/**
 * Build the page layout. Mirrors generateLayout() on the website.
 * images: [{ id, name, width, height, copies, ... }] sized in mm.
 * settings: { paperWidth, paperHeight|null, outerMargin, spacing, bleed, allowRotation, separateBySize, fillPages }
 * Returns { pages: [{ width, height, images: [{ ...img, x, y, width, height, rotated, bleed }] }], minPages, ... }
 */
export function buildLayout(images, settings) {
    if (!images.length) throw new LayoutError('no_images', 'No images to lay out.');
    const area = printableArea(settings);
    const bleed = Math.max(0, settings.bleed || 0);
    const spacing = Math.max(0, settings.spacing || 0);
    const allowRotation = settings.allowRotation !== false;
    const separate = Boolean(settings.separateBySize);
    checkFits(images, area, { ...settings, allowRotation });

    const requested = [];
    for (const img of images) {
        const copies = Math.max(1, Math.floor(Number(img.copies) || 1));
        for (let i = 0; i < copies; i++) {
            requested.push({
                ...img,
                contentWidth: img.width,
                contentHeight: img.height,
                bleed,
                width: img.width + 2 * bleed,
                height: img.height + 2 * bleed,
                isRequired: true,
                copyIndex: i
            });
        }
    }

    const pack = (list) => packRespectingSizeGroups(list, area.width, area.height, spacing, allowRotation, separate);
    const base = pack(requested);
    if (base.unplaced.length) {
        throw new LayoutError('pack_failed', `${base.unplaced.length} item(s) could not be placed.`, { images: base.unplaced.map(i => i.name) });
    }
    const minPages = Math.max(1, base.length);
    let layout = base;
    let extraCopies = 0;

    const fillPages = Number.isFinite(settings.fillPages) && settings.fillPages > 0 ? Math.floor(settings.fillPages) : null;
    if (fillPages) {
        // Repeat the whole roster as many whole times as fits in the target pages, then top up single items.
        const targetPages = Math.max(minPages, fillPages);
        const expand = (sets) => {
            const out = [...requested];
            for (let s = 0; s < sets; s++) for (const img of requested) out.push({ ...img, isRequired: false, duplicateSetIndex: s });
            return out;
        };
        const rosterArea = requested.reduce((sum, img) => sum + (img.width + spacing) * (img.height + spacing), 0);
        const pageArea = area.width * area.height;
        const cap = (pageArea > 0 && rosterArea > 0) ? Math.min(50000, Math.max(1, Math.ceil(targetPages * pageArea / rosterArea) + 20)) : 5000;

        let bestSets = 0;
        let best = base;
        let low = 0;
        let high = 1;
        while (high <= cap) {
            const l = pack(expand(high));
            if (l.length <= targetPages && !l.unplaced.length) { bestSets = high; best = l; low = high; high *= 2; } else break;
        }
        high = Math.min(high, cap);
        let left = low + 1;
        let right = high;
        while (left <= right) {
            const mid = Math.floor((left + right) / 2);
            const l = pack(expand(mid));
            if (l.length <= targetPages && !l.unplaced.length) { bestSets = mid; best = l; left = mid + 1; } else right = mid - 1;
        }
        let partial = expand(bestSets);
        for (const img of requested) {
            const candidate = [...partial, { ...img, isRequired: false, duplicateSetIndex: bestSets }];
            const l = pack(candidate);
            if (l.length <= targetPages && !l.unplaced.length) { partial = candidate; best = l; }
        }
        layout = best;
        extraCopies = layout.reduce((n, p) => n + p.images.length, 0) - requested.length;
    }

    const pages = layout.map((page) => {
        let height = settings.paperHeight;
        if (area.auto) {
            const bottom = page.images.reduce((m, im) => Math.max(m, im.y + im.height), 0);
            height = Math.min(INFINITE_HEIGHT_CAP_MM, Math.max(settings.outerMargin * 2 + bottom, settings.outerMargin * 2 + 1));
        }
        const usedArea = page.images.reduce((s, im) => s + im.contentWidth * im.contentHeight, 0);
        return {
            width: settings.paperWidth,
            height,
            sizeGroupKey: page.sizeGroupKey,
            coverage: usedArea / (settings.paperWidth * height),
            images: page.images
        };
    });

    return { pages, minPages, requestedCount: requested.length, extraCopies, printable: area };
}
