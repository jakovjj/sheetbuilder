// Read the print resolution saved in an image file (PNG pHYs, JPEG JFIF / EXIF / Photoshop).
// Ported from the website so a file gets the same physical size in both.

// bytes: Uint8Array (or Buffer) holding at least the start of the file.
export function readEmbeddedDpi(bytes) {
    try {
        const view = new DataView(bytes.buffer, bytes.byteOffset, Math.min(bytes.byteLength, 512 * 1024));
        const dpi = parsePngDpi(view) ?? parseJpegDpi(view);
        if (!Number.isFinite(dpi) || dpi < 1 || dpi > 10000) return null;
        return dpi;
    } catch {
        return null;
    }
}

export function parsePngDpi(view) {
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

export function parseJpegDpi(view) {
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
            exifDpi = parseExifDpi(view, seg + 6, segEnd);
        } else if (marker === 0xED && psDpi === null) {
            psDpi = parsePhotoshopDpi(view, seg, segEnd);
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

function parseExifDpi(view, tiff, end) {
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
function parsePhotoshopDpi(view, seg, end) {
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
