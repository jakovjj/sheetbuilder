import fs from 'node:fs/promises';
import path from 'node:path';
import sharp from 'sharp';
import { readEmbeddedDpi } from '../core/dpi.js';

export const IMAGE_EXTENSIONS = ['.png', '.jpg', '.jpeg', '.webp', '.gif', '.tif', '.tiff', '.avif'];

sharp.cache(false);

function wildcardToRegExp(pattern) {
    const esc = pattern.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
    return new RegExp(`^${esc}$`, process.platform === 'win32' ? 'i' : '');
}

const isImageFile = (p) => IMAGE_EXTENSIONS.includes(path.extname(p).toLowerCase());

// Expand an input to image file paths: a file, a folder (its images, sorted), or a name with * / ? wildcards.
export async function expandInput(input, baseDir = process.cwd()) {
    const abs = path.resolve(baseDir, input);
    const base = path.basename(abs);
    if (/[*?]/.test(base)) {
        const dir = path.dirname(abs);
        const re = wildcardToRegExp(base);
        let entries;
        try { entries = await fs.readdir(dir, { withFileTypes: true }); } catch { entries = []; }
        const hits = entries.filter(e => e.isFile() && re.test(e.name) && isImageFile(e.name)).map(e => path.join(dir, e.name)).sort();
        if (!hits.length) throw new Error(`No image files match "${input}".`);
        return hits;
    }
    let stat;
    try { stat = await fs.stat(abs); } catch { throw new Error(`File not found: ${input}`); }
    if (stat.isDirectory()) {
        const entries = await fs.readdir(abs, { withFileTypes: true });
        const hits = entries.filter(e => e.isFile() && isImageFile(e.name)).map(e => path.join(abs, e.name)).sort();
        if (!hits.length) throw new Error(`No image files in folder: ${input}`);
        return hits;
    }
    return [abs];
}

// Read an image: pixel size (after EXIF orientation), saved DPI and format.
export async function loadImage(file) {
    const buffer = await fs.readFile(file);
    let meta;
    try {
        meta = await sharp(buffer, { limitInputPixels: false, animated: false }).metadata();
    } catch (e) {
        throw new Error(`Cannot read image ${path.basename(file)}: ${e.message}`);
    }
    const oriented = meta.autoOrient ?? ((meta.orientation ?? 1) >= 5
        ? { width: meta.height, height: meta.width }
        : { width: meta.width, height: meta.height });
    if (!(oriented.width > 0) || !(oriented.height > 0)) throw new Error(`Image has no pixel size: ${path.basename(file)}`);
    return {
        path: file,
        name: path.basename(file),
        buffer,
        format: meta.format,
        space: meta.space,
        depth: meta.depth,
        isProgressive: meta.isProgressive,
        orientation: meta.orientation ?? 1,
        hasAlpha: Boolean(meta.hasAlpha),
        pixelWidth: oriented.width,
        pixelHeight: oriented.height,
        fileDpi: readEmbeddedDpi(buffer)
    };
}
