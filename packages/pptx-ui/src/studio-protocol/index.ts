/**
 * Browser-safe contracts for the experimental Studio app and the foreign-template
 * bridge: request and response shapes, target metrics and template specs. Deck
 * authors and renderers do not need these. The Node-side Studio runtime is
 * `pptx-ui/studio`.
 */
export * from "./protocol.js";
export * from "./metrics.js";
export * from "./template-spec.js";
export * from "./target-composition.js";
export * from "./studio-starter.js";
export * from "./source-writeback.js";
