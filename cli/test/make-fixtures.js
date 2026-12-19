// Creates small test images in test/fixtures (run: node test/make-fixtures.js).
import sharp from 'sharp';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
const dir = path.join(path.dirname(fileURLToPath(import.meta.url)), 'fixtures');
const solid = (w, h, c, alpha = 1) => sharp({ create: { width: w, height: h, channels: 4, background: { ...c, alpha } } });
// Poker card art at 300 DPI saved in the file (63 x 88 mm).
await solid(744, 1039, { r: 200, g: 40, b: 40 }).png().withMetadata({ density: 300 }).toFile(path.join(dir, 'card-300dpi.png'));
// Transparent logo saved at 72 DPI (common for web exports): a circle on a clear background.
const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="600" height="600"><circle cx="300" cy="300" r="280" fill="#2563eb"/></svg>');
await sharp(svg).png().toFile(path.join(dir, 'logo-72dpi.png'));
// JPEG photo at 150 DPI (JFIF), landscape 1200 x 800.
await solid(1200, 800, { r: 30, g: 160, b: 90 }).flatten().jpeg().withMetadata({ density: 150 }).toFile(path.join(dir, 'photo-150dpi.jpg'));
// JPEG stored landscape 400 x 200 with EXIF orientation 6: displays as portrait 200 x 400.
await solid(400, 200, { r: 240, g: 180, b: 20 }).flatten().jpeg().withMetadata({ orientation: 6, density: 300 }).toFile(path.join(dir, 'rotated-exif.jpg'));
// WEBP token.
await solid(300, 300, { r: 120, g: 60, b: 200 }).webp({ lossless: true }).toFile(path.join(dir, 'token.webp'));
console.log('fixtures written to', dir);
// Asymmetric landscape image (red square in the top-left corner) to check rotation direction.
const arrow = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="900" height="600"><rect width="900" height="600" fill="#e5e7eb"/><rect width="200" height="200" fill="#dc2626"/><text x="450" y="380" font-size="160" text-anchor="middle" font-family="Arial" fill="#111">TOP</text></svg>');
await sharp(arrow).png().withMetadata({ density: 100 }).toFile(path.join(dir, 'marker.png'));
