import sharp from 'sharp';
import { MM_PER_INCH } from '../core/units.js';

/**
 * Small preview image of the whole layout, all pages side by side on grey, so a person or an agent
 * can check it at a glance. Pages are white, art keeps its colours, and each item gets a thin outline.
 * The longest side is at most maxPx pixels.
 */
export async function renderPreview(layout, settings, sources, outFile, { maxPx = 1600 } = {}) {
    const gapMm = 10;
    const totalWmm = layout.pages.reduce((s, p) => s + p.width, 0) + gapMm * (layout.pages.length + 1);
    const maxHmm = Math.max(...layout.pages.map(p => p.height)) + gapMm * 2;
    const pxPerMm = Math.min(maxPx / totalWmm, maxPx / maxHmm, 150 / MM_PER_INCH);
    const W = Math.max(1, Math.round(totalWmm * pxPerMm));
    const H = Math.max(1, Math.round(maxHmm * pxPerMm));
    const m = settings.outerMargin;
    const tiles = new Map();
    const composites = [];
    const outlines = [];

    let offsetMm = gapMm;
    for (const page of layout.pages) {
        const px = (mm) => Math.round(mm * pxPerMm);
        const pageLeft = px(offsetMm);
        const pageTop = px(gapMm);
        const pw = Math.max(1, px(page.width));
        const ph = Math.max(1, px(page.height));
        composites.push({ input: { create: { width: pw, height: ph, channels: 4, background: '#ffffff' } }, left: pageLeft, top: pageTop });
        for (const item of page.images) {
            const b = item.bleed || 0;
            const left = pageLeft + px(m + item.x + b);
            const top = pageTop + px(m + item.y + b);
            const w = Math.max(1, Math.min(pageLeft + pw, pageLeft + px(m + item.x + item.width - b)) - left);
            const h = Math.max(1, Math.min(pageTop + ph, pageTop + px(m + item.y + item.height - b)) - top);
            const key = `${item.path}|${w}|${h}|${item.rotated ? 1 : 0}`;
            if (!tiles.has(key)) {
                let img = sharp(sources.get(item.path).buffer, { limitInputPixels: false, animated: false }).autoOrient();
                if (item.rotated) img = sharp(await img.rotate(90).png().toBuffer());
                tiles.set(key, await img.resize(w, h, { fit: 'fill' }).ensureAlpha().png().toBuffer());
            }
            composites.push({ input: tiles.get(key), left, top });
            outlines.push(`<rect x="${left + 0.5}" y="${top + 0.5}" width="${Math.max(0, w - 1)}" height="${Math.max(0, h - 1)}" fill="none" stroke="#2563eb" stroke-opacity="0.55" stroke-width="1"/>`);
        }
        outlines.push(`<rect x="${pageLeft + 0.5}" y="${pageTop + 0.5}" width="${pw - 1}" height="${ph - 1}" fill="none" stroke="#9ca3af" stroke-width="1"/>`);
        offsetMm += page.width + gapMm;
    }
    composites.push({ input: Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}">${outlines.join('')}</svg>`), left: 0, top: 0 });

    await sharp({ create: { width: W, height: H, channels: 4, background: '#d1d5db' } })
        .composite(composites)
        .flatten({ background: '#d1d5db' })
        .png()
        .toFile(outFile);
    return { file: outFile, width: W, height: H };
}
