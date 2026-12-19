import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseLength, parseSize, parseSheet, readEmbeddedDpi, buildLayout, autoSize, LayoutError } from '../src/core/index.js';
import { parityHashes } from './parity-node.js';

const fixtures = path.join(path.dirname(fileURLToPath(import.meta.url)), 'fixtures');
const fnv = (str) => { let h = 0x811c9dc5; for (let i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; } return h.toString(16); };

test('lengths and sizes parse with units', () => {
    assert.equal(parseLength('63mm'), 63);
    assert.equal(parseLength('2.5in'), 63.5);
    assert.equal(parseLength('2.5"'), 63.5);
    assert.equal(parseLength('1cm'), 10);
    assert.equal(parseLength(2, 'in'), 50.8);
    assert.throws(() => parseLength('abc'));
    assert.deepEqual(parseSize('63x88mm'), { width: 63, height: 88 });
    const s = parseSize('2 × 3 in');
    assert.ok(Math.abs(s.width - 50.8) < 1e-9 && Math.abs(s.height - 76.2) < 1e-9);
    const a = parseSize('3inxauto');
    assert.ok(Math.abs(a.width - 76.2) < 1e-9 && a.height === null);
});

test('sheets: presets, WxH, and width alone means auto height', () => {
    assert.deepEqual(parseSheet('A4'), { width: 210, height: 297, preset: 'a4' });
    assert.deepEqual(parseSheet('22x60in'), { width: 558.8, height: 1524 });
    assert.deepEqual(parseSheet('22in'), { width: 558.8, height: null });
    assert.deepEqual(parseSheet('600xauto', 'mm'), { width: 600, height: null });
});

test('saved DPI is read from PNG and JPEG files', () => {
    const dpi = (f) => readEmbeddedDpi(fs.readFileSync(path.join(fixtures, f)));
    assert.equal(Math.round(dpi('card-300dpi.png')), 300);
    assert.equal(Math.round(dpi('photo-150dpi.jpg')), 150);
    assert.equal(dpi('token.webp'), null);
});

test('auto size uses saved DPI, falls back, and shrinks to fit', () => {
    const card = autoSize({ pixelWidth: 744, pixelHeight: 1039, fileDpi: 300 }, { sizeMode: 'file', dpi: 300 });
    assert.ok(Math.abs(card.width - 62.992) < 0.01);
    const guessed = autoSize({ pixelWidth: 300, pixelHeight: 300, fileDpi: null }, { sizeMode: 'file', dpi: 300 });
    assert.equal(guessed.guessed, true);
    assert.ok(Math.abs(guessed.width - 25.4) < 1e-9);
    const big = autoSize({ pixelWidth: 9000, pixelHeight: 3000, fileDpi: 72 }, { sizeMode: 'file' }, { w: 190, h: 277, allowRotation: true });
    assert.equal(big.fitted, true);
    assert.ok(big.width <= 277 && big.height <= 190);
});

test('poker cards: 9 per A4 page with 5 mm margin and 2 mm spacing', () => {
    const layout = buildLayout([{ name: 'card', width: 63, height: 88, copies: 12 }],
        { paperWidth: 210, paperHeight: 297, outerMargin: 5, spacing: 2, bleed: 0, allowRotation: true });
    assert.deepEqual(layout.pages.map(p => p.images.length), [9, 3]);
});

test('errors: too large, and rotation required but off', () => {
    const sheet = { paperWidth: 210, paperHeight: 297, outerMargin: 10, spacing: 5, bleed: 0 };
    assert.throws(() => buildLayout([{ name: 'big', width: 300, height: 300, copies: 1 }], sheet),
        (e) => e instanceof LayoutError && e.code === 'image_too_large');
    assert.throws(() => buildLayout([{ name: 'wide', width: 250, height: 150, copies: 1 }], { ...sheet, allowRotation: false }),
        (e) => e instanceof LayoutError && e.code === 'rotation_required');
});

test('auto-height sheet shrinks to the content', () => {
    const layout = buildLayout([{ name: 'a', width: 100, height: 50, copies: 2 }],
        { paperWidth: 558.8, paperHeight: null, outerMargin: 5, spacing: 5, bleed: 0, allowRotation: true });
    assert.equal(layout.pages.length, 1);
    assert.equal(layout.pages[0].height, 60);
});

// Fingerprint of 200 random jobs laid out by sheetbuilder.net's own generateLayout() (builder.html,
// 2026-12-19). If this fails, the CLI no longer makes the same layouts as the website.
test('layouts match the website exactly (200 random jobs)', () => {
    assert.equal(fnv(parityHashes().join('|')), 'd3372225');
});
