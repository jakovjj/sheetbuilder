# SheetBuilder

**Auto-pack images onto print sheets and rolls: DTF gang sheets, print-and-play cards, sticker sheets.**

[Open the builder](https://sheetbuilder.net/builder.html) · [Documentation](https://sheetbuilder.net/docs.html) · [sheetbuilder.net](https://sheetbuilder.net/)

SheetBuilder is a browser-based layout tool. Add your images, set each one's physical size and number of copies, pick a sheet or roll size, and it packs everything with as little wasted space as possible. Then export a print-ready PDF or a PNG at up to 1200 DPI. Everything runs in the browser, so your images are never uploaded.

## Features

- Skyline bottom-left rectangle packing with optional 90° rotation
- Any sheet size, presets (A4, A3, A5, Letter, Legal, Tabloid, photo sizes), or one auto-height sheet for roll printing
- Millimetres or inches
- Uses the physical size saved in the image file, or pixels ÷ DPI, with an effective DPI badge per image
- Outer margin, spacing between images, bleed with dashed cut borders
- Separate pages per image size, and fill until N pages
- PDF export (lossless to low compression) and PNG export at 72 to 1200 DPI (multi-page as ZIP)
- No account, no server, no watermark

## Common uses

- **DTF gang sheets**: pack transfers onto 13", 22" or 24" film for direct-to-film printing.
- **Print-and-play**: poker (63 × 88 mm) or mini (44 × 67 mm) cards, tiles and tokens on A4 or Letter.
- **Stickers and photos**: fill Letter or A4 sheets for print-then-cut, or photo paper sizes.

## Running locally

It is a static site with no build step. Serve the folder with any static file server, for example:

```sh
npx serve .
```

then open `/builder.html`.

## Repository layout

- The website is at the top level (`index.html`, `builder.html`, `script.js`, `docs.html`, `llms.txt`), served by GitHub Pages.
- [`cli/`](cli) holds the command-line version, published to npm as [`sheetbuilder`](https://www.npmjs.com/package/sheetbuilder). It uses the same packing engine, and a test checks it makes the same layouts as the website.
- [`plugin/`](plugin) holds the Claude plugin, a skill that has Claude run the CLI. [`.claude-plugin/marketplace.json`](.claude-plugin/marketplace.json) makes this repository its marketplace.

## Command line and AI agents

```sh
npx sheetbuilder pack designs/ --units in --sheet 22in --width 4 --copies 3 -o gang-sheet.png
```

Claude Code users can install the plugin with `/plugin marketplace add jakovjj/sheetbuilder` and then `/plugin install sheetbuilder@sheetbuilder`. There is also a summary for language models at [`/llms.txt`](https://sheetbuilder.net/llms.txt), and browser element IDs in the [documentation](https://sheetbuilder.net/docs.html#agents).

## License

The source is public but not open source. Personal and non-commercial use is free. Commercial use needs a one-time [$29 commercial license](https://buy.stripe.com/9B600j5Rb4jagK25Hjcwg0f). See [LICENSE](LICENSE). Enterprise licensing: jakov@jandric.com.

© 2025 Glare Studios
