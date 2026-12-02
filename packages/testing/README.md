# @pptx-ui/testing

Assert properties of a compiled deck and compare its geometry after a change.

```js
import { assertNoErrors, assertNoTextOverflow, createLayoutSnapshot, diffLayoutSnapshots } from "@pptx-ui/testing";

assertNoErrors(compiled);
assertNoTextOverflow(compiled);
const current = createLayoutSnapshot(compiled.deck);
const changes = diffLayoutSnapshots(previous, current);
```

A snapshot includes slide and node IDs, frames, resolved text lines and font sizes. Give objects stable IDs so a diff can identify the same object across builds. Use a viewer to check typeface availability and final rendering. [Viewer validation](../../docs/VIEWER_VALIDATION.md).
