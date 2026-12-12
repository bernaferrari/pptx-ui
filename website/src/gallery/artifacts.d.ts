// Ambient fallbacks for build-time gallery artifacts.
//
// When examples/gallery/dist has been compiled (`pnpm gallery`), TypeScript
// resolves the real .slides.json files via resolveJsonModule and those precise
// types win. These wildcard declarations only kick in when the artifacts have
// not been produced yet, so `pnpm --dir website typecheck` passes before the
// gallery build runs. A missing artifact still fails loudly in `vite build`.
declare module "*.slides.json" {
  const slides: { index: number; html: string }[];
  export default slides;
}

declare module "*.catalog.json" {
  const entries: {
    slug: string;
    name: string;
    deck: string;
    title: string;
    collection: string;
    group: string;
    count: number;
    components: string[];
    cover: string;
    description: string;
  }[];
  export default entries;
}
