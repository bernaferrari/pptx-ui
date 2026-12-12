---
"pptx-ui": patch
---

Correct the return type of `render` for options containing a runtime boolean. Narrow the result with `typeof result === "string"` before treating it as HTML. Calls with `html: true` still infer a string, and calls with omitted or false `html` infer PowerPoint bytes.
