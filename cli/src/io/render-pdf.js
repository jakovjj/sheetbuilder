import fs from 'node:fs/promises';
import sharp from 'sharp';
import { PDFDocument, degrees, rgb } from 'pdf-lib';
import { MM_PER_INCH } from '../core/units.js';

const PT_PER_MM = 72 / MM_PER_INCH;

// Same tiers as the website. "perfect" keeps the original pixels (and transparency).
export const PDF_QUALITY = {
    perfect: null,
    high: 90,
    medium: 80,
    low: 65
};

// Bytes pdf-lib can embed for this source image, plus the embed method.
async function prepareForPdf(src, quality) {
    const pipeline = () => sharp(src.buffer, { limitInputPixels: false, animated: false }).autoOrient();
    if (quality !== 'perfect') {
        // Lossy tiers flatten onto white, like the website (JPEG has no transparency).
        const q = PDF_QUALITY[quality];
        const data = await pipeline().flatten({ background: '#ffffff' }).toColourspace('srgb').jpeg({ quality: q, chromaSubsampling: q >= 90 ? '4:4:4' : '4:2:0' }).toBuffer();
        return { kind: 'jpg', data };
    }
    const upright = src.orientation <= 1;
    const srgb = src.space === 'srgb' || src.space === 'b-w';
    if (upright && srgb && src.format === 'jpeg') return { kind: 'jpg', data: src.buffer };
    if (upright && srgb && src.format === 'png' && src.depth === 'uchar') return { kind: 'png', data: src.buffer };
    // Anything else (WEBP, GIF, TIFF, 16-bit, CMYK, rotated EXIF): convert losslessly to 8-bit sRGB PNG.
    const data = await pipeline().toColourspace(src.hasAlpha ? 'srgb' : 'srgb').png({ compressionLevel: 6 }).toBuffer();
    return { kind: 'png', data };
}

/**
 * Write a PDF. Each source image is embedded once and reused for every copy.
 * layout: result of buildLayout(); settings: { outerMargin }; sources: Map(path -> loaded image)
 */
export async function renderPdf(layout, settings, sources, outFile, { quality = 'perfect', title = 'SheetBuilder layout' } = {}) {
    const pdf = await PDFDocument.create();
    pdf.setTitle(title);
    pdf.setCreator('SheetBuilder (sheetbuilder.net)');
    pdf.setProducer('SheetBuilder CLI');

    const embedded = new Map();
    const getEmbedded = async (src) => {
        if (!embedded.has(src.path)) {
            const prepared = await prepareForPdf(src, quality);
            let img;
            try {
                img = prepared.kind === 'jpg' ? await pdf.embedJpg(prepared.data) : await pdf.embedPng(prepared.data);
            } catch {
                // Fall back to a clean re-encode if pdf-lib rejects the original bytes.
                const data = await sharp(src.buffer, { limitInputPixels: false }).autoOrient().toColourspace('srgb').png().toBuffer();
                img = await pdf.embedPng(data);
            }
            embedded.set(src.path, img);
        }
        return embedded.get(src.path);
    };

    const m = settings.outerMargin;
    const red = rgb(220 / 255, 38 / 255, 38 / 255);
    for (const page of layout.pages) {
        const pageH = page.height;
        const p = pdf.addPage([page.width * PT_PER_MM, pageH * PT_PER_MM]);
        for (const item of page.images) {
            const img = await getEmbedded(sources.get(item.path));
            const b = item.bleed || 0;
            const boxX = m + item.x + b;
            const boxY = m + item.y + b;
            const boxW = Math.max(0, item.width - 2 * b);
            const boxH = Math.max(0, item.height - 2 * b);

            if (b > 0) {
                p.drawRectangle({
                    x: (m + item.x) * PT_PER_MM,
                    y: (pageH - m - item.y - item.height) * PT_PER_MM,
                    width: item.width * PT_PER_MM,
                    height: item.height * PT_PER_MM,
                    borderColor: red,
                    borderWidth: 0.2 * PT_PER_MM,
                    borderDashArray: [2 * PT_PER_MM, 2 * PT_PER_MM]
                });
            }

            if (item.rotated) {
                // Turned 90° clockwise, as on the website: anchor at the box's top-left, rotate -90°.
                p.drawImage(img, {
                    x: boxX * PT_PER_MM,
                    y: (pageH - boxY) * PT_PER_MM,
                    width: boxH * PT_PER_MM,
                    height: boxW * PT_PER_MM,
                    rotate: degrees(-90)
                });
            } else {
                p.drawImage(img, {
                    x: boxX * PT_PER_MM,
                    y: (pageH - boxY - boxH) * PT_PER_MM,
                    width: boxW * PT_PER_MM,
                    height: boxH * PT_PER_MM
                });
            }
        }
    }
    const bytes = await pdf.save();
    await fs.writeFile(outFile, bytes);
    return [outFile];
}
