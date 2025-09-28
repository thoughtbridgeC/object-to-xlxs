# object-to-xlsx

Utilities for turning plain JavaScript objects into downloadable XLSX workbooks without any DOM dependencies. The module wraps the raw OpenXML pieces you would otherwise have to stitch together and leaves formatting control in your hands.

## Features
- Export a single worksheet or an entire workbook composed of multiple sheets
- Generate payloads as `Uint8Array` or `Blob`, keeping browser and Node targets covered
- Customise headers, columns, and per-cell formatting with lightweight callbacks
- Ships as an ES module with TypeScript typings included


## Quick start

```ts
import { downloadXlsx } from 'object-to-xlsx';

await downloadXlsx(
  [
    { id: 101, name: 'Alice Bauer' },
    { id: 102, name: 'James Kim' }
  ],
  {
    fileName: 'employee-roster',
    sheetName: 'Employees',
    includeHeaderRow: true
  }
);
```

The helper normalises file- and sheet-names, builds the XLSX archive completely in memory, and triggers a download in the browser.

## API reference

### `downloadXlsx(rows, options?)`
Creates a single worksheet workbook and triggers a browser download. Useful for quick exports.

### `downloadWorkbookXlsx(sheets, options?)`
Accepts an array of sheet definitions, letting you ship multi-tab workbooks. Each sheet can specify its own rows, column definitions, and whether to include a header row.

### `createXlsxUint8Array(rows, options?)`
### `createWorkbookUint8Array(sheets, options?)`
Produce the XLSX bytes without side effects. Handy when you need to forward the payload somewhere else (for example, uploading to an API or saving to disk in Node).

### `createXlsxBlob(rows, options?)`
### `createWorkbookBlob(sheets, options?)`
Browser-friendly variations that return a `Blob` instead of raw bytes.

## Sheet configuration
- `rows`: array of plain objects. Keys become columns when no explicit configuration is provided.
- `columns`: optional descriptors that let you pick keys, headers, and formatters.
- `includeHeaderRow`: when `true`, injects a header row derived from the column configuration.

Column objects can define a `formatter(value, row, rowIndex)` that converts the raw value before it is written to the worksheet. If the formatter throws, the raw value is used instead.

## License
Released under [The Unlicense](LICENSE). Do anything you want with the code—public domain dedication.
