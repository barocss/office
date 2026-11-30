# @barocss/office-sdk

Office SDK, document linting, isolated worktrees, SVG previews, and CLI.

## Requirements

Use Node.js 22.18 or later. This package uses ES modules.

## Install

```sh
npm install @barocss/office-sdk @barocss/office-core
```

The initial 0.1.0 release is being prepared. Installation requires the Office packages and `@barocss/doc-sync` to be published.

## Use

```js
import {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
const workspace = new Workspace({actor: "example"});
workspace.createUnit({id: "plan", kind: "doc", title: "Plan"});
const office = createOffice(workspace);
office.doc("plan").appendSection({heading: "Plan", body: "Prepare the release."});
console.log(office.renderPreview("plan").svg);
workspace.dispose();
```

See the [Office repository](https://github.com/barocss/office) for examples and development instructions.

## CLI

Install with `npm install --global @barocss/office-sdk`. Start the Office server from a source checkout, then run `office list` or `office lint`. Use `office preview <unitId> --out preview.svg` to save an SVG preview. The default server URL is `http://127.0.0.1:5420`. Use `--server URL` to change it.

## License

MIT.
