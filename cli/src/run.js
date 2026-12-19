import fs from 'node:fs/promises';
import path from 'node:path';
import { parseLength, parseSize, parseSheet, normalizeUnit, mmTo, round } from './core/units.js';
import { buildLayout, maxImageBox, resolveSize, effectiveDpi, LayoutError } from './core/layout.js';
import { expandInput, loadImage } from './io/load.js';
import { renderPdf, PDF_QUALITY } from './io/render-pdf.js';
import { renderPng, pngPageFiles } from './io/render-png.js';
import { renderPreview } from './io/render-preview.js';

export const LICENSE_NOTICE = 'SheetBuilder is free for personal and non-commercial use. Commercial use (e.g. a print shop or selling the prints) needs a one-time $29 license: https://buy.stripe.com/9B600j5Rb4jagK25Hjcwg0f';

// Website defaults.
export const DEFAULTS = {
    units: 'mm',
    sheet: 'a4',
    margin: 10,
    spacing: 5,
    bleed: 0,
    rotate: true,
    separateBySize: false,
    fillPages: null,
    sizeMode: 'file',
    dpi: 300,
    copies: 1,
    quality: 'perfect',
    pngDpi: 300,
    output: 'sheetbuilder-layout.pdf'
};

const has = (v) => v !== undefined && v !== null && v !== '';

/**
 * Normalise a job (from JSON or CLI flags) into engine settings.
 * Lengths may be numbers (in job.units) or strings with a unit ("63mm", "2.5in").
 */
export function normalizeJob(job, baseDir = process.cwd()) {
    const j = { ...DEFAULTS, ...Object.fromEntries(Object.entries(job).filter(([, v]) => has(v))) };
    const units = normalizeUnit(j.units);
    const len = (v, name) => {
        try { return parseLength(v, units); } catch (e) { throw new UsageError(`${name}: ${e.message}`); }
    };

    let sheet;
    try {
        sheet = typeof j.sheet === 'object'
            ? { width: len(j.sheet.width, 'sheet.width'), height: (j.sheet.height == null || j.sheet.height === 'auto') ? null : len(j.sheet.height, 'sheet.height') }
            : parseSheet(j.sheet, units);
    } catch (e) { throw new UsageError(`sheet: ${e.message}`); }
    if (j.autoHeight) sheet.height = null;

    const quality = String(j.quality).toLowerCase();
    if (!(quality in PDF_QUALITY)) throw new UsageError(`quality must be one of: ${Object.keys(PDF_QUALITY).join(', ')}`);
    const sizeMode = String(j.sizeMode).toLowerCase();
    if (!['file', 'pixels'].includes(sizeMode)) throw new UsageError('sizeMode must be "file" or "pixels"');
    const dpi = Number(j.dpi);
    if (!(dpi >= 50 && dpi <= 2400)) throw new UsageError('dpi must be between 50 and 2400');
    const pngDpi = Number(j.pngDpi);
    if (!(pngDpi >= 10 && pngDpi <= 2400)) throw new UsageError('pngDpi must be between 10 and 2400');

    const outPath = path.resolve(baseDir, typeof j.output === 'object' ? j.output.path : j.output);
    const ext = path.extname(outPath).toLowerCase();
    const format = String(j.format || (ext === '.png' ? 'png' : 'pdf')).toLowerCase();
    if (!['pdf', 'png'].includes(format)) throw new UsageError('format must be pdf or png');

    const defaultsForImages = {
        width: has(j.width) ? len(j.width, 'width') : null,
        height: has(j.height) ? len(j.height, 'height') : null,
        copies: j.copies
    };
    if (has(j.size)) Object.assign(defaultsForImages, sizeSpec(j.size, units));

    const images = (j.images || []).map((entry, i) => {
        const e = typeof entry === 'string' ? { path: entry } : { ...entry };
        if (!has(e.path)) throw new UsageError(`images[${i}] needs a "path"`);
        let size = { width: has(e.width) ? len(e.width, `images[${i}].width`) : null, height: has(e.height) ? len(e.height, `images[${i}].height`) : null };
        if (has(e.size)) size = sizeSpec(e.size, units);
        if (size.width == null && size.height == null) size = { width: defaultsForImages.width, height: defaultsForImages.height };
        const copies = Math.floor(Number(has(e.copies) ? e.copies : defaultsForImages.copies));
        if (!(copies >= 1)) throw new UsageError(`images[${i}].copies must be 1 or more`);
        return { path: e.path, width: size.width, height: size.height, copies };
    });
    if (!images.length) throw new UsageError('No images given. Pass image files or folders, or a job file with "images".');

    const fillPages = has(j.fillPages) ? Math.floor(Number(j.fillPages)) : null;
    if (fillPages !== null && !(fillPages >= 1)) throw new UsageError('fillPages must be 1 or more');

    return {
        units,
        settings: {
            paperWidth: sheet.width,
            paperHeight: sheet.height,
            outerMargin: len(j.margin, 'margin'),
            spacing: len(j.spacing, 'spacing'),
            bleed: len(j.bleed, 'bleed'),
            allowRotation: j.rotate !== false && j.rotate !== 'false',
            separateBySize: j.separateBySize === true || j.separateBySize === 'true',
            fillPages
        },
        sizing: { sizeMode, dpi },
        images,
        output: { path: outPath, format, quality, pngDpi },
        baseDir
    };
}

function sizeSpec(spec, units) {
    try { return parseSize(spec, units); } catch (e) { throw new UsageError(e.message); }
}

export class UsageError extends Error {
    constructor(message) { super(message); this.name = 'UsageError'; this.code = 'usage'; }
}

/**
 * Run a normalised job: load images, size them, lay them out and (unless dryRun) write the output.
 * Returns a summary object for people and agents.
 */
export async function runJob(norm, { dryRun = false, preview = null } = {}) {
    const { settings, sizing, units, output } = norm;
    const box = maxImageBox(settings);
    const sources = new Map();
    const entries = [];

    for (const spec of norm.images) {
        for (const file of await expandInput(spec.path, norm.baseDir)) {
            if (!sources.has(file)) sources.set(file, await loadImage(file));
            const src = sources.get(file);
            const size = resolveSize(src, { width: spec.width, height: spec.height }, sizing, box);
            entries.push({ src, size, copies: spec.copies });
        }
    }

    const images = entries.map(({ src, size, copies }, i) => ({
        id: i + 1,
        name: src.name,
        path: src.path,
        width: size.width,
        height: size.height,
        copies,
        pixelWidth: src.pixelWidth,
        pixelHeight: src.pixelHeight
    }));

    const layout = buildLayout(images, settings);

    const warnings = [];
    const imageReport = entries.map(({ src, size, copies }, i) => {
        const dpi = effectiveDpi(images[i]);
        const notes = [];
        if (size.guessed) notes.push(`no size saved in file: sized at ${sizing.dpi} DPI`);
        if (size.fitted) notes.push('larger than the sheet: scaled down to fit');
        if (size.stretched) notes.push(`width and height both set: art stretched ${round(size.stretched * 100, 1)}% from its own aspect ratio`);
        if (dpi != null && dpi < 150) notes.push('under 150 DPI at this size: may print blurry');
        else if (dpi != null && dpi < 200) notes.push('150-199 DPI at this size: acceptable, may look soft up close');
        for (const n of notes) warnings.push(`${src.name}: ${n}`);
        return {
            file: src.path,
            pixels: [src.pixelWidth, src.pixelHeight],
            fileDpi: src.fileDpi ? round(src.fileDpi, 1) : null,
            size: [round(mmTo(size.width, units), 3), round(mmTo(size.height, units), 3)],
            sizeSource: size.source,
            copies,
            effectiveDpi: dpi ? Math.round(dpi) : null,
            notes
        };
    });

    let files = [];
    if (!dryRun) {
        try {
            await fs.mkdir(path.dirname(output.path), { recursive: true });
        } catch (e) {
            throw new Error(`Cannot create output folder ${path.dirname(output.path)}: ${e.message}`);
        }
        if (output.format === 'pdf') files = await renderPdf(layout, settings, sources, output.path, { quality: output.quality });
        else files = await renderPng(layout, settings, sources, output.path, { dpi: output.pngDpi });
    }

    let previewInfo;
    if (preview) {
        await fs.mkdir(path.dirname(preview), { recursive: true });
        previewInfo = await renderPreview(layout, settings, sources, preview);
    }

    const u = (mm) => (mm == null ? null : round(mmTo(mm, units), 3));
    return {
        ok: true,
        dryRun,
        units,
        output: {
            format: output.format,
            files: dryRun ? [] : files,
            wouldWrite: dryRun ? (output.format === 'png' ? pngPageFiles(output.path, layout.pages.length) : [output.path]) : undefined,
            preview: previewInfo ? previewInfo.file : undefined,
            ...(output.format === 'pdf' ? { quality: output.quality } : { dpi: output.pngDpi })
        },
        sheet: {
            width: u(settings.paperWidth),
            height: settings.paperHeight == null ? null : u(settings.paperHeight),
            autoHeight: settings.paperHeight == null,
            margin: u(settings.outerMargin),
            spacing: u(settings.spacing),
            bleed: u(settings.bleed),
            rotation: settings.allowRotation,
            separateBySize: settings.separateBySize,
            fillPages: settings.fillPages
        },
        totals: {
            pages: layout.pages.length,
            minPages: layout.minPages,
            requestedItems: layout.requestedCount,
            placedItems: layout.pages.reduce((n, p) => n + p.images.length, 0),
            extraCopiesFromFill: layout.extraCopies
        },
        pages: layout.pages.map((p, i) => ({
            page: i + 1,
            width: u(p.width),
            height: u(p.height),
            items: p.images.length,
            rotatedItems: p.images.filter(im => im.rotated).length,
            coveragePercent: round(p.coverage * 100, 1)
        })),
        images: imageReport,
        warnings,
        license: LICENSE_NOTICE,
        _layout: layout
    };
}

export { LayoutError };
