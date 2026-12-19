import fs from 'node:fs/promises';
import path from 'node:path';
import { parseArgs } from 'node:util';
import { createRequire } from 'node:module';
import { normalizeJob, runJob, UsageError, LICENSE_NOTICE, DEFAULTS } from './run.js';
import { LayoutError } from './core/layout.js';
import { expandInput, loadImage } from './io/load.js';
import { MM_PER_INCH, PAPER_PRESETS, round, mmTo, normalizeUnit } from './core/units.js';

const { version } = createRequire(import.meta.url)('../package.json');

export const HELP = `sheetbuilder ${version}: pack images onto print sheets and export a PDF or PNG.
Command-line version of https://sheetbuilder.net (DTF gang sheets, print-and-play, stickers).

USAGE
  sheetbuilder pack <images or folders...> [options]
  sheetbuilder pack --job job.json            (or --job - to read JSON from stdin)
  sheetbuilder info <images or folders...>    pixel size, saved DPI and natural print size
                                              (honours --units and --dpi)

SHEET
  -s, --sheet <spec>       Preset (${Object.keys(PAPER_PRESETS).join(', ')}),
                           WIDTHxHEIGHT (22x60in, 600x1000mm) or a width alone
                           for one auto-height roll sheet (22in). Default: a4
      --auto-height        Grow one sheet as tall as needed (roll printing)
  -u, --units <mm|in>      Unit for numbers written without one. Default: mm
  -m, --margin <len>       Empty border around each page. Default: 10mm
  -g, --spacing <len>      Gap between images. Default: 5mm
      --bleed <len>        Extra space around each image, with a dashed cut line (PDF)
      --no-rotate          Never turn images 90°
      --separate-sizes     Put each image size on its own pages
      --fill-pages <n>     Repeat the layout until there are n pages

IMAGE SIZE (applies to every image without its own size in the job file)
      --size <WxH>         Exact size, e.g. 63x88mm (art is stretched if the ratio differs)
  -w, --width <len>        Width, height follows the aspect ratio
      --height <len>       Height, width follows the aspect ratio
  -c, --copies <n>         Copies of each image. Default: 1
      --size-mode <mode>   No size given: "file" = size saved in the file (default),
                           "pixels" = pixels ÷ --dpi
      --dpi <n>            DPI for files with no saved size, or for pixels mode. Default: 300

OUTPUT
  -o, --output <file>      .pdf or .png. Default: sheetbuilder-layout.pdf
                           Several PNG pages are written as name-page1.png, name-page2.png...
      --quality <q>        PDF: perfect (lossless, keeps transparency), high, medium, low
      --png-dpi <n>        PNG resolution, saved in the file. Default: 300
      --preview <file.png> Also write a small preview of the whole layout (works with --dry-run)
      --dry-run            Lay out only, write no print files
      --json               Print the result as JSON (for scripts and AI agents). File paths
                           in it are absolute. coveragePercent = share of the page covered
                           by art; minPages = pages needed before --fill-pages.
      --placements         With --json: include every item's position
  -q, --quiet              No licence notice on stderr
  -v, --version
      --help

LENGTHS
  63mm, 6.3cm, 2.5in, 2.5", 18pt, or a bare number in --units.

JOB FILE (JSON; flags given on the command line override it)
  {
    "units": "mm", "sheet": "a4", "margin": 5, "spacing": 2, "bleed": 0,
    "rotate": true, "separateBySize": false, "fillPages": null,
    "sizeMode": "file", "dpi": 300,
    "images": [
      { "path": "cards/", "size": "63x88mm", "copies": 2 },
      { "path": "logo.png", "width": "3in", "copies": 10 },
      "token.png"
    ],
    "output": "sheet.pdf", "quality": "perfect", "pngDpi": 300
  }

EXAMPLES
  sheetbuilder pack designs/ --sheet 22in --units in --margin 0.25 --spacing 0.25 -o gang.png
  sheetbuilder pack cards/*.png --size 63x88mm --copies 3 --margin 5 --spacing 2 -o cards.pdf
  sheetbuilder pack art.png --width 4in --sheet letter --fill-pages 1 --json

EXIT CODES
  0 done   1 bad arguments or unreadable file   2 the images do not fit the sheet

${LICENSE_NOTICE}
`;

const OPTIONS = {
    output: { type: 'string', short: 'o' },
    sheet: { type: 'string', short: 's' },
    'auto-height': { type: 'boolean' },
    units: { type: 'string', short: 'u' },
    margin: { type: 'string', short: 'm' },
    spacing: { type: 'string', short: 'g' },
    bleed: { type: 'string' },
    'no-rotate': { type: 'boolean' },
    'separate-sizes': { type: 'boolean' },
    'fill-pages': { type: 'string' },
    size: { type: 'string' },
    width: { type: 'string', short: 'w' },
    height: { type: 'string' },
    copies: { type: 'string', short: 'c' },
    'size-mode': { type: 'string' },
    dpi: { type: 'string' },
    quality: { type: 'string' },
    'png-dpi': { type: 'string' },
    job: { type: 'string' },
    'dry-run': { type: 'boolean' },
    preview: { type: 'string' },
    json: { type: 'boolean' },
    placements: { type: 'boolean' },
    quiet: { type: 'boolean', short: 'q' },
    version: { type: 'boolean', short: 'v' },
    help: { type: 'boolean' }
};

async function readJob(spec) {
    let text;
    if (spec === '-') {
        const chunks = [];
        for await (const c of process.stdin) chunks.push(c);
        text = Buffer.concat(chunks).toString('utf8');
    } else {
        try { text = await fs.readFile(spec, 'utf8'); } catch { throw new UsageError(`Job file not found: ${spec}`); }
    }
    try { return JSON.parse(text); } catch (e) { throw new UsageError(`Job file is not valid JSON: ${e.message}`); }
}

function flagsToJob(v) {
    const job = {
        output: v.output,
        sheet: v.sheet,
        autoHeight: v['auto-height'] || undefined,
        units: v.units,
        margin: v.margin,
        spacing: v.spacing,
        bleed: v.bleed,
        rotate: v['no-rotate'] ? false : undefined,
        separateBySize: v['separate-sizes'] || undefined,
        fillPages: v['fill-pages'],
        size: v.size,
        width: v.width,
        height: v.height,
        copies: v.copies,
        sizeMode: v['size-mode'],
        dpi: v.dpi,
        quality: v.quality,
        pngDpi: v['png-dpi']
    };
    return Object.fromEntries(Object.entries(job).filter(([, x]) => x !== undefined));
}

// Paths inside the current folder are shown relative, for readability. JSON output keeps them absolute.
const shown = (p) => { const rel = path.relative(process.cwd(), p); return rel && !rel.startsWith('..') && !path.isAbsolute(rel) ? rel : p; };

function printHuman(r, out) {
    const unit = r.units;
    const lines = [];
    const sheetH = r.sheet.autoHeight ? 'auto height' : `${r.sheet.height}`;
    lines.push(`Sheet ${r.sheet.width} × ${sheetH} ${unit}, margin ${r.sheet.margin}, spacing ${r.sheet.spacing}${r.sheet.bleed ? `, bleed ${r.sheet.bleed}` : ''}${r.sheet.rotation ? '' : ', no rotation'}`);
    lines.push(`${r.totals.placedItems} item(s) on ${r.totals.pages} page(s)${r.totals.extraCopiesFromFill ? ` (${r.totals.extraCopiesFromFill} extra copies to fill ${r.totals.pages} pages)` : ''}`);
    for (const p of r.pages) {
        lines.push(`  page ${p.page}: ${p.width} × ${p.height} ${unit}, ${p.items} item(s), ${p.coveragePercent}% covered`);
    }
    lines.push('Images:');
    for (const im of r.images) {
        lines.push(`  ${shown(im.file)}: ${im.size[0]} × ${im.size[1]} ${unit} × ${im.copies}, ${im.pixels[0]}×${im.pixels[1]} px, ${im.effectiveDpi ?? '?'} DPI`);
    }
    if (r.warnings.length) {
        lines.push('Warnings:');
        for (const w of r.warnings) lines.push(`  ! ${w}`);
    }
    if (r.output.preview) lines.push(`Preview: ${shown(r.output.preview)}`);
    if (r.dryRun) lines.push(`Dry run: would write ${r.output.wouldWrite.map(shown).join(', ')}`);
    else lines.push(`Wrote ${r.output.files.map(shown).join(', ')}`);
    out.write(lines.join('\n') + '\n');
}

async function info(paths, asJson, out, units, dpiDefault) {
    const unit = normalizeUnit(units);
    const results = [];
    for (const p of paths) {
        for (const file of await expandInput(p)) {
            const img = await loadImage(file);
            const dpi = img.fileDpi || null;
            const natural = (d) => [round(mmTo(img.pixelWidth / d * MM_PER_INCH, unit), 2), round(mmTo(img.pixelHeight / d * MM_PER_INCH, unit), 2)];
            results.push({
                file,
                format: img.format,
                pixels: [img.pixelWidth, img.pixelHeight],
                hasAlpha: img.hasAlpha,
                fileDpi: dpi ? round(dpi, 1) : null,
                sizeFromFile: dpi ? natural(dpi) : null,
                [`sizeAt${dpiDefault}Dpi`]: natural(dpiDefault)
            });
        }
    }
    const dpis = results.map(r => r.fileDpi).filter(Boolean);
    const summary = {
        files: results.length,
        units: unit,
        withoutTransparency: results.filter(r => !r.hasAlpha).map(r => path.basename(r.file)),
        withoutSavedDpi: results.filter(r => !r.fileDpi).map(r => path.basename(r.file)),
        savedAtWebDpi: results.filter(r => r.fileDpi && r.fileDpi <= 96).map(r => path.basename(r.file)),
        savedDpiRange: dpis.length ? [Math.min(...dpis), Math.max(...dpis)] : null
    };
    if (asJson) {
        // One image per line keeps large folders compact.
        out.write('{"ok":true,"summary":' + JSON.stringify(summary) + ',"images":[\n' + results.map(r => JSON.stringify(r)).join(',\n') + '\n]}\n');
        return;
    }
    for (const r of results) {
        out.write(`${path.relative(process.cwd(), r.file) || r.file}: ${r.format}, ${r.pixels[0]}×${r.pixels[1]} px${r.hasAlpha ? ', transparent' : ''}, ` +
            (r.fileDpi ? `${r.fileDpi} DPI saved = ${r.sizeFromFile[0]} × ${r.sizeFromFile[1]} ${unit}` : 'no DPI saved') +
            `; at ${dpiDefault} DPI: ${r[`sizeAt${dpiDefault}Dpi`][0]} × ${r[`sizeAt${dpiDefault}Dpi`][1]} ${unit}\n`);
    }
    if (summary.savedAtWebDpi.length) out.write(`Saved at 72-96 DPI (probably web exports, check the size): ${summary.savedAtWebDpi.join(', ')}\n`);
    if (summary.withoutTransparency.length && results.length > 1) out.write(`No transparency: ${summary.withoutTransparency.join(', ')}\n`);
}

export async function main(argv = process.argv.slice(2), { stdout = process.stdout, stderr = process.stderr } = {}) {
    const commands = ['pack', 'info', 'help'];
    let command = 'pack';
    if (argv[0] && commands.includes(argv[0])) command = argv.shift();
    let parsed;
    const wantsJson = argv.includes('--json');
    try {
        parsed = parseArgs({ args: argv, options: OPTIONS, allowPositionals: true, strict: true });
    } catch (e) {
        return fail(new UsageError(e.message), wantsJson, stdout, stderr);
    }
    const v = parsed.values;
    if (v.version) { stdout.write(`${version}\n`); return 0; }
    if (v.help || command === 'help' || (argv.length === 0)) { stdout.write(HELP); return 0; }

    try {
        if (command === 'info') {
            if (!parsed.positionals.length) throw new UsageError('info needs at least one image or folder.');
            await info(parsed.positionals, v.json, stdout, v.units || 'mm', Number(v.dpi) || 300);
            return 0;
        }

        let job = {};
        let baseDir = process.cwd();
        if (v.job) {
            job = await readJob(v.job);
            if (v.job !== '-') baseDir = path.dirname(path.resolve(v.job));
        }
        const flagJob = flagsToJob(v);
        // Command-line paths are relative to the current folder, job-file paths to the job file.
        const images = [
            ...(job.images || []).map(e => typeof e === 'string' ? path.resolve(baseDir, e) : { ...e, path: path.resolve(baseDir, e.path) }),
            ...parsed.positionals.map(p => path.resolve(process.cwd(), p))
        ];
        if (flagJob.output) flagJob.output = path.resolve(process.cwd(), flagJob.output);
        else if (job.output) job.output = path.resolve(baseDir, typeof job.output === 'object' ? job.output.path : job.output);
        else job.output = path.resolve(process.cwd(), DEFAULTS.output);
        const norm = normalizeJob({ ...job, ...flagJob, images }, process.cwd());

        const result = await runJob(norm, { dryRun: Boolean(v['dry-run']), preview: v.preview ? path.resolve(process.cwd(), v.preview) : null });
        const { _layout, ...summary } = result;
        if (v.placements) {
            summary.placements = _layout.pages.map((p, i) => ({
                page: i + 1,
                items: p.images.map(im => ({
                    file: im.name,
                    x: round(norm.settings.outerMargin + im.x + (im.bleed || 0), 3),
                    y: round(norm.settings.outerMargin + im.y + (im.bleed || 0), 3),
                    width: round(im.width - 2 * (im.bleed || 0), 3),
                    height: round(im.height - 2 * (im.bleed || 0), 3),
                    rotated: im.rotated,
                    unit: 'mm'
                }))
            }));
        }
        if (v.json) stdout.write(JSON.stringify(summary, null, 2) + '\n');
        else printHuman(summary, stdout);
        if (!v.quiet && !process.env.SHEETBUILDER_LICENSED) stderr.write(`\n${LICENSE_NOTICE}\n`);
        return 0;
    } catch (e) {
        return fail(e, v.json, stdout, stderr);
    }
}

function fail(e, asJson, stdout, stderr) {
    const code = e instanceof LayoutError ? 2 : 1;
    if (asJson) {
        stdout.write(JSON.stringify({ ok: false, error: { code: e.code || 'error', message: e.message, details: e.details } }, null, 2) + '\n');
    } else {
        stderr.write(`sheetbuilder: ${e.message}\n`);
        if (e.details?.images) for (const im of e.details.images) stderr.write(`  - ${typeof im === 'string' ? im : `${im.name}: ${round(im.width, 1)} × ${round(im.height, 1)} mm`}\n`);
        if (e instanceof UsageError) stderr.write('Run "sheetbuilder --help" for usage.\n');
    }
    if (!(e instanceof UsageError) && !(e instanceof LayoutError) && !/not found|Cannot read|No image/.test(e.message) && process.env.SHEETBUILDER_DEBUG) stderr.write(`${e.stack}\n`);
    return code;
}
