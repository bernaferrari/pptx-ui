// Types for image imports in deck source: `import logo from "./logo.png"` gives a
// `data:` URL string for `<Image src>`. Opt in with
// `/// <reference types="pptx-ui/assets" />` or `"types": ["pptx-ui/assets"]`.
// Skip it when another tool (such as `vite/client`) already declares these modules.
declare module "*.png" {
  const src: string;
  export default src;
}
declare module "*.jpg" {
  const src: string;
  export default src;
}
declare module "*.jpeg" {
  const src: string;
  export default src;
}
declare module "*.gif" {
  const src: string;
  export default src;
}
declare module "*.svg" {
  const src: string;
  export default src;
}
declare module "*.webp" {
  const src: string;
  export default src;
}
declare module "*.avif" {
  const src: string;
  export default src;
}
