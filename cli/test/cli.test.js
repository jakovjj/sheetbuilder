import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { Writable } from 'node:stream';
import sharp from 'sharp';
import { main } from '../src/cli.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const fixtures = path.join(here, 'fixtures');
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'sheetbuilder-test-'));

function sink() {
    const chunks = [];
    const s = new Writable({ write(c, _e, cb) { chunks.push(c); cb(); } });
    s.text = () => Buffer.concat(chunks).toString('utf8');
    return s;
}
async function run(args) {
    const stdout = sink();
    const stderr = sink();
    const code = await main(args, { stdout, stderr });
    return { code, out: stdout.text(), err: stderr.text() };
}

test('pack cards to PDF, JSON summary', async () => {
    const out = path.join(tmp, 'cards.pdf');
    const r = await run(['pack', path.join(fixtures, 'card-300dpi.png'), '--copies', '12', '--margin', '5', '--spacing', '2', '-o', out, '--json', '-q']);
    assert.equal(r.code, 0, r.err);
    const j = JSON.parse(r.out);
    assert.equal(j.ok, true);
    assert.deepEqual(j.pages.map(p => p.items), [9, 3]);
    assert.equal(j.images[0].effectiveDpi, 300);
    const pdf = fs.readFileSync(out);
    assert.equal(pdf.subarray(0, 5).toString(), '%PDF-');
    assert.ok(pdf.length < 20000, 'art should be embedded once, not per copy');
});

test('roll PNG keeps transparency and saves its DPI', async () => {
    const out = path.join(tmp, 'roll.png');
    const r = await run(['pack', path.join(fixtures, 'logo-72dpi.png'), '--width', '2in', '--units', 'in', '--sheet', '10in', '--margin', '0.25', '--spacing', '0.25', '--copies', '3', '--png-dpi', '100', '-o', out, '-q']);
    assert.equal(r.code, 0, r.err);
    const meta = await sharp(out).metadata();
    assert.equal(meta.width, 1000);
    assert.equal(meta.density, 100);
    assert.equal(meta.hasAlpha, true);
    assert.equal(meta.height, 250); // auto height: 0.25 + 2 + 0.25 in
});

test('multi-page PNG writes one file per page', async () => {
    const out = path.join(tmp, 'multi.png');
    const r = await run(['pack', path.join(fixtures, 'card-300dpi.png'), '--copies', '12', '--png-dpi', '30', '-o', out, '--json', '-q']);
    assert.equal(r.code, 0, r.err);
    const j = JSON.parse(r.out);
    assert.equal(j.output.files.length, j.totals.pages);
    for (const f of j.output.files) assert.ok(fs.existsSync(path.resolve(f)), f);
});

test('job file with per-image sizes, paths relative to the job', async () => {
    const job = {
        sheet: 'letter', units: 'in', margin: 0.25, spacing: 0.1,
        images: [
            { path: path.relative(tmp, path.join(fixtures, 'card-300dpi.png')), size: '2.5x3.5in', copies: 2 },
            { path: path.relative(tmp, path.join(fixtures, 'token.webp')), width: 1, copies: 5 }
        ],
        output: 'job-out.pdf'
    };
    const jobFile = path.join(tmp, 'job.json');
    fs.writeFileSync(jobFile, JSON.stringify(job));
    const r = await run(['pack', '--job', jobFile, '--json', '-q']);
    assert.equal(r.code, 0, r.err);
    const j = JSON.parse(r.out);
    assert.deepEqual(j.images.map(i => i.size), [[2.5, 3.5], [1, 1]]);
    assert.equal(j.totals.requestedItems, 7);
    assert.ok(fs.existsSync(path.join(tmp, 'job-out.pdf')));
});

test('too large: exit code 2 and a JSON error', async () => {
    const r = await run(['pack', path.join(fixtures, 'photo-150dpi.jpg'), '--width', '400mm', '--json', '--dry-run', '-q']);
    assert.equal(r.code, 2);
    const j = JSON.parse(r.out);
    assert.equal(j.ok, false);
    assert.equal(j.error.code, 'image_too_large');
});

test('bad flag: exit code 1', async () => {
    const r = await run(['pack', '--nope']);
    assert.equal(r.code, 1);
    const missing = await run(['pack', path.join(fixtures, 'missing.png'), '-q']);
    assert.equal(missing.code, 1);
    assert.match(missing.err, /File not found/);
});

test('dry run writes nothing and lists what it would write', async () => {
    const out = path.join(tmp, 'dry.pdf');
    const r = await run(['pack', fixtures, '--dry-run', '--json', '-o', out, '-q']);
    assert.equal(r.code, 0, r.err);
    assert.equal(fs.existsSync(out), false);
    assert.equal(JSON.parse(r.out).output.wouldWrite.length, 1);
});

test('info reports pixels and saved DPI', async () => {
    const r = await run(['info', path.join(fixtures, 'card-300dpi.png'), '--json']);
    assert.equal(r.code, 0);
    const j = JSON.parse(r.out);
    assert.deepEqual(j.images[0].pixels, [744, 1039]);
    assert.equal(j.images[0].fileDpi, 300);
});

test('preview works with a dry run and paths in JSON are absolute', async () => {
    const prev = path.join(tmp, 'preview.png');
    const r = await run(['pack', path.join(fixtures, 'card-300dpi.png'), '--copies', '12', '--dry-run', '--preview', prev, '--json', '-q']);
    assert.equal(r.code, 0, r.err);
    const j = JSON.parse(r.out);
    assert.equal(j.output.preview, prev);
    assert.ok(path.isAbsolute(j.output.wouldWrite[0]));
    assert.ok(path.isAbsolute(j.images[0].file));
    const meta = await sharp(prev).metadata();
    assert.ok(Math.max(meta.width, meta.height) <= 1600);
});
