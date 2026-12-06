# @pptx-ui/registry

Copy a slide pattern and its dependencies into your project so you can edit their source. To see what a local registry would install, run a dry run from the checkout.

```js
import { installFromRegistry } from "@pptx-ui/registry";

const plan = await installFromRegistry("./my-registry/index.json", "metric-grid", {
  projectRoot: process.cwd(),
  dryRun: true,
});
console.log(plan.files);
```

Omit `dryRun` to write the files. Existing files with different contents require an explicit `overwrite` option. `validateRegistryTree(location)` checks the index and item graph. [CLI commands](../cli/README.md).
