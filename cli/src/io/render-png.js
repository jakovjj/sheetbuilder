import path from 'node:path';
import sharp from 'sharp';
import { MM_PER_INCH } from '../core/units.js';

export const PNG_DPI_CHOICES = [72, 150, 300, 600, 1200];

export function pngPageFiles(outFile, pageCount) {
    if (pageCount === 1) return [outFile];
    const ext = path.extname(outFile);
    const stem = outFile.slice(0, outFile.length - ext.length);
    return Array.from({ length: pageCount }, (_, i) => `${stem}-page${i + 1}${ext || '.png'}`);
}

/**
 * Write one transparent PNG per page at the given DPI, with the DPI saved in the file
 * so RIP and design software open it at the right physical size.
 */
export async function renderPng(layout, settings, sources, outFile, { dpi = 300 } = {}) {
    const pxPerMm = dpi / MM_PER_INCH;
    const m = settings.outerMargin;
    const files = pngPageFiles(outFile, layout.pages.length);
    const tiles = new Map();

    const getTile = async (src, wPx, hPx, rotated) => {
        const key = `${src.path}|${wPx}|${hPx}|${rotated ? 1 : 0}`;
        if (!tiles.has(key)) {
            let img = sharp(src.buffer, { limitInputPixels: false, animated: false }).autoOrient();
            if (rotated) img = sharp(await img.rotate(90).png().toBuffer(), { limitInputPixels: false });
            tiles.set(key, await img.resize(wPx, hPx, { fit: 'fill' }).ensureAlpha().png({ compressionLevel: 1 }).toBuffer());
        }
        return tiles.get(key);
    };

    for (let i = 0; i < layout.pages.length; i++) {
        const page = layout.pages[i];
        const width = Math.round(page.width * pxPerMm);
        const height = Math.round(page.height * pxPerMm);
        const composites = [];
        for (const item of page.images) {
            const b = item.bleed || 0;
            const x0 = (m + item.x + b) * pxPerMm;
            const y0 = (m + item.y + b) * pxPerMm;
            const x1 = x0 + Math.max(0, item.width - 2 * b) * pxPerMm;
            const y1 = y0 + Math.max(0, item.height - 2 * b) * pxPerMm;
            const left = Math.round(x0);
            const top = Math.round(y0);
            const w = Math.max(1, Math.min(width, Math.round(x1)) - left);
            const h = Math.max(1, Math.min(height, Math.round(y1)) - top);
            composites.push({ input: await getTile(sources.get(item.path), w, h, item.rotated), left, top });
        }
        try {
            await sharp({ create: { width, height, channels: 4, background: { r: 0, g: 0, b: 0, alpha: 0 } }, limitInputPixels: false })
                .composite(composites)
                .withMetadata({ density: dpi })
                .png({ compressionLevel: 6 })
                .toFile(files[i]);
        } catch (e) {
            const first = String(e.message).split('\n')[0];
            throw new Error(`Could not write ${files[i]} (${width} × ${height} px): ${first}`);
        }
    }
    return files;
}
