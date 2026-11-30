# @barocss/office-core

Office workspaces, document units, and local and sync transports.

## Requirements

Use Node.js 22.18 or later. This package uses ES modules.

## Install

```sh
npm install @barocss/office-core
```

The initial 0.1.0 release is being prepared. Installation requires the Office packages and `@barocss/doc-sync` to be published.

## Use

```js
import {Workspace} from "@barocss/office-core";
const workspace = new Workspace({actor: "example"});
workspace.createUnit({id: "plan", kind: "doc", title: "Plan"});
console.log(workspace.listUnits());
workspace.dispose();
```

See the [Office repository](https://github.com/barocss/office) for examples and development instructions.

## License

MIT.
