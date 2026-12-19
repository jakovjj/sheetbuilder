# SheetBuilder plugin

Lets Claude lay out your images on print sheets and rolls with as little waste as possible, then export a print-ready PDF or PNG. Use it for DTF gang sheets on 13", 22" or 24" film for heat press transfers (t-shirts, hoodies, tote bags), print-and-play and prototype cards, tiles and tokens for board and card games, sticker sheets, labels and photo prints. Images are placed at their real physical size, rotated where that fits more on the sheet, with the spacing you need for cutting.

The plugin has one skill, `gang-sheet-layout`. It runs the [SheetBuilder CLI](https://www.npmjs.com/package/sheetbuilder), pinned to version 0.1.0, through `npx`, so the only setup is Node.js 20.9 or later. The first run downloads that package from the npm registry; that is the only network access. All image processing happens on your machine: no images or other data are uploaded or sent anywhere, and nothing is stored apart from the PDF or PNG files you ask for.

Install in Claude Code:

```
/plugin marketplace add jakovjj/sheetbuilder
/plugin install sheetbuilder@sheetbuilder
```

Example requests:

- "Make a 22-inch DTF gang sheet from the PNGs in ./order-1234: front logos 11 inches wide, 6 of each."
- "Lay out these card faces as poker cards on A4, 3 copies each, with 2 mm between them."
- "Fill a Letter page with this sticker at 2 inches wide."
- "I have 12 t-shirt designs for the heat press. Fit them on the shortest 22-inch DTF roll, chest prints 10 inches wide."

Claude checks each image's print size and resolution first, does a dry run, then writes the file. It tells you the page count or roll length, and warns about any image that would print blurry.

License: free for personal and non-commercial use; commercial use needs a license (see [LICENSE](LICENSE) and https://sheetbuilder.net). Questions and bug reports: https://github.com/jakovjj/sheetbuilder/issues.
