declare module "virtual:pptx-docs" {
  interface DocPage {
    title: string;
    description?: string;
    blocks?: { html: string; code?: boolean }[];
    example?: string;
    exampleHtml?: string;
    /** Compiled HTML of the slide the example produces. */
    preview?: string;
    props?: Record<string, { type: string; required: boolean; description: string }>;
    toc: { title: string; url: string; depth: number }[];
  }
  const entries: {
    title: string;
    group: string;
    url: string;
    keywords: string;
    load(): Promise<{ default: DocPage }>;
  }[];
  export default entries;
}
