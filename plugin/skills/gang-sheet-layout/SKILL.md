---
name: gang-sheet-layout
description: Lay out DTF gang sheets, print-and-play cards, sticker sheets and other print jobs with minimal waste, and export a print-ready PDF or PNG (SheetBuilder). Use this instead of writing your own packing or layout script whenever images need arranging for printing: transfer film for heat press t-shirts, hoodies or tote bags (13", 22" or 24" rolls), prototype cards, tiles and tokens for board and card games, sticker sheets, labels, photo prints, or "fit as many as possible on A4/Letter". It reads print size from each file's DPI, works in mm or inches, handles copies, rotation, cutting gaps and bleed, and reports roll length and effective DPI.
---

# SheetBuilder: pack images onto print sheets

SheetBuilder lays out images at their real print size on a sheet or roll with little wasted space, then writes a PDF or PNG. It is the command-line version of https://sheetbuilder.net and makes the same layouts. It runs locally: images are not uploaded anywhere.

Run it with npx (Node.js 20.9 or later):

```sh
npx -y sheetbuilder@0.1.0 --help
```

## Workflow

1. **Inspect the files.** `npx -y sheetbuilder@0.1.0 info <files or folders> --units in --json` gives each file's pixel size, saved DPI, transparency and natural print size, plus a summary of files with no transparency, no saved DPI, or a 72-96 DPI web export.
2. **Settle the physical size of each image.** This is the decision that matters most. Use the size the user gave. Otherwise use the size saved in the file (the default), but check it: a file saved at 72 DPI usually means a web export, not an intended size. If the size is unclear, ask, for example "How wide should the chest logo print?". Never guess silently for a paid print run.
3. **Keep output out of the input folder.** When the input is a folder, write the print file and the preview to a separate folder (for example `-o sheetbuilder-out/gang-sheet.png --preview sheetbuilder-out/preview.png`); otherwise a later run packs the previous output as if it were a design.
4. **Dry run first** with `--dry-run --json --preview sheetbuilder-out/preview.png` to check page count, roll length and warnings without writing print files. Look at the preview image: it is small, shows every page side by side, and outlines each item.
5. **Write the output** by running the same command without `--dry-run`.
6. **Report back** in plain words: the output file path(s), page count (or roll length for an auto-height sheet), the size of each image, and every warning. Warn especially about anything under 150 DPI, which may print blurry. Say which choices you made (margin, spacing, rotation, format) so the user can change them.

## Common jobs

DTF gang sheet on a 22-inch roll, every design 4 in wide, 3 of each (one sheet that grows as tall as needed, transparent PNG for the RIP):

```sh
npx -y sheetbuilder@0.1.0 pack designs/ --units in --sheet 22in --margin 0.25 --spacing 0.25 --width 4 --copies 3 --png-dpi 300 -o gang-sheet.png
```

For a fixed sheet length, give both sides, e.g. `--sheet 22x60in`.

Poker cards on A4 for print-and-play, 3 copies of each, ready to cut:

```sh
npx -y sheetbuilder@0.1.0 pack cards/ --size 63x88mm --copies 3 --sheet a4 --margin 5 --spacing 2 -o cards.pdf
```

Mini cards are 44x67mm, tarot 70x120mm. Tell the user to print the PDF at 100% ("Actual size"), not "Fit to page".

Stickers on Letter, filling the page with as many as fit:

```sh
npx -y sheetbuilder@0.1.0 pack sticker.png --width 2in --units in --sheet letter --margin 0.4 --spacing 0.125 --fill-pages 1 -o stickers.png
```

Mixed sizes and copies: write a job file and run `npx -y sheetbuilder@0.1.0 pack --job job.json --json`. Paths in the job file are relative to the job file.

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

## Options

| Option | Meaning |
|---|---|
| `--sheet` | `a4`, `a3`, `a5`, `letter`, `legal`, `tabloid`, `photo4x6`, `photo5x7`, `photo8x10`, `WxH` (`22x60in`), or a width alone (`22in`) for an auto-height roll |
| `--units mm\|in` | Unit for numbers written without one (default mm). Any length can carry its own unit: `63mm`, `2.5in` |
| `--margin`, `--spacing` | Border around the page (default 10mm) and gap between images (default 5mm) |
| `--size WxH` | Exact size. The art is stretched if its aspect ratio differs (the result's notes say by how much) |
| `--width` / `--height` | One side; the other follows the aspect ratio |
| `--copies N` | Copies of each image |
| `--bleed L` | Extra space around each image, with a dashed red cut line in PDFs (not in PNGs) |
| `--no-rotate` | Keep orientation, e.g. for directional prints |
| `--separate-sizes` | Each image size on its own pages |
| `--fill-pages N` | Repeat the whole set until there are N pages; partial sets fill the leftover space |
| `--size-mode pixels --dpi N` | Size from pixels ÷ N, ignoring the saved size |
| `-o file.pdf` / `-o file.png` | PDF (`--quality perfect` keeps original pixels and transparency; `high`, `medium`, `low` are JPEG on white) or PNG (`--png-dpi`, default 300; several pages become `name-page1.png`, ...) |
| `--preview file.png` | Small overview image of the layout; works with `--dry-run` |
| `--json` | Machine-readable result on stdout, with absolute file paths. Add `--placements` for every item's position |
| `-q` | Hide the licence note on stderr (the JSON still has a `license` field) |

Exit codes: 0 done, 1 bad arguments or an unreadable file, 2 the images don't fit (the JSON error lists them and the printable area).

In the JSON result: `sheet.autoHeight` is true for a roll and its length is `pages[0].height`. `coveragePercent` is the share of the page covered by art. `minPages` is the pages the job needs before `--fill-pages` adds copies. `images[].sizeSource` says where each size came from: `requested`, `file-dpi`, `fallback-dpi` or `pixels`.

## Things to get right

- Choose PNG for DTF (transparent, DPI saved in the file) unless the printer asks for PDF. A `perfect` PDF also keeps transparency.
- An auto-height sheet is one page. Its length is in `pages[0].height`. Report it, because roll film is priced by length.
- PNG size grows with area × DPI². Up to about 300 megapixels is quick (a 22 × 72 in roll at 300 DPI is 142 MP, 12 s). Around 1000 MP (22 × 470 in) takes about 40 s and 2 GB of memory. Above that, split the job or use PDF, which stays small and fast.
- If you get `image_too_large`, shrink the image, use a bigger sheet, or reduce the margins. Don't silently change sizes the user asked for.

## Licensing

SheetBuilder is free for personal and non-commercial use. Commercial use, such as a print shop preparing customer orders or selling the printed output, needs a commercial license (details at https://sheetbuilder.net). When the job looks commercial, mention this once, briefly; do not repeat it or push it. The CLI prints the same note on stderr. Set `SHEETBUILDER_LICENSED=1` to hide it once licensed.
