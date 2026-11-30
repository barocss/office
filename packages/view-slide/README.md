# @barocss/office-slide

Slide document model, templates, alignment, and PPTX export.

## Requirements

Use Node.js 22.18 or later. This package uses ES modules.

## Install

```sh
npm install @barocss/office-slide
```

The initial 0.1.0 release is being prepared. Installation requires the Office packages and `@barocss/doc-sync` to be published.

## Use

```js
import {createSlideNode} from "@barocss/office-slide";
const slide = createSlideNode({title: "Plan"});
console.log(slide.type); // slide
```

See the [Office repository](https://github.com/barocss/office) for examples and development instructions.

## License

MIT.
