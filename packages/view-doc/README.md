# @barocss/office-doc

Native DOM document engine, pagination, and document import and export.

## Requirements

Use Node.js 22.18 or later. This package uses ES modules.

## Install

```sh
npm install @barocss/office-doc
```

The initial 0.1.0 release is being prepared. Installation requires the Office packages and `@barocss/doc-sync` to be published.

## Use

```js
import {extractNodeText} from "@barocss/office-doc";
const paragraph = {type: "paragraph", runs: [{text: "Hello", marks: {}}]};
console.log(extractNodeText(paragraph));
```

See the [Office repository](https://github.com/barocss/office) for examples and development instructions.

## License

MIT.
