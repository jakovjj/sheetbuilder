# SheetBuilder CLI

**Pack images onto print sheets and rolls, then export a print-ready PDF or PNG: DTF gang sheets, print-and-play cards, sticker sheets.**

This is the command-line version of [sheetbuilder.net](https://sheetbuilder.net). It uses the same packing engine, so it makes the same layouts as the website, and it runs locally on your machine. It also comes as a Claude plugin, so Claude (and other AI agents with a shell) can build sheets for you.

## Quick start

Requires Node.js 20.9 or later.

```sh
# DTF gang sheet: every image in designs/ on a 22-inch roll that grows as tall as needed
npx sheetbuilder pack designs/ --units in --sheet 22in --margin 0.25 --spacing 0.25 -o gang-sheet.png

# Print-and-play: poker cards on A4, 3 copies each
npx sheetbuilder pack cards/ --size 63x88mm --copies 3 --sheet a4 --margin 5 --spacing 2 -o cards.pdf

# What size will these print at?
npx sheetbuilder info designs/
```

Install it globally with `npm install -g sheetbuilder` to drop the `npx`.

## What it does

- Packs rectangles with the website's skyline bottom-left packer, rotating images 90° when that avoids a new page.
- Sizes each image from the physical size saved in the file (PNG pHYs, JPEG JFIF, EXIF or Photoshop resolution), or from pixels ÷ DPI, or from the size you give.
- Sheets: A4, A3, A5, Letter, Legal, Tabloid, photo sizes, any `WIDTHxHEIGHT`, or a width alone for one auto-height roll sheet.
- Margin, spacing, bleed with dashed cut lines, rotation on or off, a separate page per image size, and filling up to N pages.
- **PDF**: each image is embedded once however many copies there are. `--quality perfect` keeps the original pixels and transparency.
- **PNG**: transparent, at the DPI you choose, with that DPI saved in the file so RIP and design software open it at the right size.
- Reads PNG, JPEG, WEBP, GIF, TIFF and AVIF, and respects EXIF rotation.
- `--json` output for scripts and agents, `--preview` for a small overview image, and `--dry-run` to plan without writing. Exit code 2 when images don't fit.

Run `npx sheetbuilder --help` for every option, the job file format and examples. Full documentation: [sheetbuilder.net/docs.html#cli](https://sheetbuilder.net/docs.html#cli).

## Job files

For mixed sizes and copy counts, describe the job in JSON:

```json
{
  "units": "in",
  "sheet": "22in",
  "margin": 0.25,
  "spacing": 0.25,
  "images": [
    { "path": "front-logo.png", "width": 11, "copies": 6 },
    { "path": "pocket-logo.png", "width": 3.5, "copies": 12 },
    { "path": "sleeves/", "height": 2, "copies": 6 }
  ],
  "output": "order-1234.png"
}
```

```sh
npx sheetbuilder pack --job order-1234.json --json
```

## Claude plugin

The [`plugin/`](https://github.com/jakovjj/sheetbuilder/tree/main/plugin) folder of the repository is a Claude Code plugin with a `gang-sheet-layout` skill. The skill teaches Claude when to use the CLI, how to settle print sizes, how to run a dry run first, and what to report back.

In Claude Code:

```
/plugin marketplace add jakovjj/sheetbuilder
/plugin install sheetbuilder@sheetbuilder
```

or from a terminal:

```sh
claude plugin marketplace add jakovjj/sheetbuilder
claude plugin install sheetbuilder@sheetbuilder
```

Then ask Claude something like "make a 22-inch DTF gang sheet from the PNGs in ./order-1234, logos 11 inches wide, 6 of each".

## Programmatic use

```js
import { normalizeJob, runJob } from 'sheetbuilder';

const job = normalizeJob({ sheet: 'a4', images: [{ path: 'card.png', size: '63x88mm', copies: 9 }], output: 'cards.pdf' });
const result = await runJob(job);
console.log(result.totals.pages);
```

The layout engine alone, with no Node or browser dependencies, is in `sheetbuilder/core`.

## Development

```sh
cd cli
npm install
node test/make-fixtures.js   # test images
npm test
```

The test suite includes a parity check that 200 random jobs produce exactly the same layout as the website's own `generateLayout()`.

## License

Free for personal and non-commercial use. Commercial use, such as a print shop or selling the printed output, needs a one-time [$29 commercial license](https://buy.stripe.com/9B600j5Rb4jagK25Hjcwg0f). The source is public but not open source; see [LICENSE](LICENSE). Enterprise licensing: jakov@jandric.com.

© 2025 Glare Studios
