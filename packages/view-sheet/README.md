# @barocss/office-sheet

Spreadsheet formulas, formatting, and XLSX and CSV import and export.

## Requirements

Use Node.js 22.18 or later. This package uses ES modules.

## Install

```sh
npm install @barocss/office-sheet
```

The initial 0.1.0 release is being prepared. Installation requires the Office packages and `@barocss/doc-sync` to be published.

## Use

```js
import {parseCellRef} from "@barocss/office-sheet";
console.log(parseCellRef("B2")); // {row: 1, col: 1}
```

See the [Office repository](https://github.com/barocss/office) for examples and development instructions.

## License

MIT.
