# PPTX UI Studio quickstart

Studio is a local visual authoring loop backed by the same compiler that creates
the PowerPoint file. The browser never renders a lookalike slide and never gets a
filesystem output path.

## 1. Start Studio

Use Node.js 20 or newer and pnpm 10:

```bash
pnpm install
pnpm studio
```

Open the local URL printed by Vite. The launcher starts Vite and an authenticated
loopback compiler together, prints no bearer token, and removes its temporary
compile session when stopped with `Ctrl+C`.

Node.js 22.18 or newer is required only for the optional foreign-template bridge.
React/DeckSpec authoring, native export, and PPTX UI-owned round trip remain on
the repository's Node.js 20 baseline.

## 2. Make one semantic edit

On the slide, click a metric or title, then type. Drag a Metric Grid card to
reorder it; hover a gap to change spacing that survives compose. Cards stay in
the grid — off-axis drag does not place them. Already-placed objects stay
movable; Return to flow needs the place from this Studio session.

You can also edit from the inspector. Blur the field or press `Cmd/Ctrl+Enter`.
The UI applies a reversible `DeckPatch` immediately; after the debounce, the
status changes from **Change queued** to **Compiling real artifacts…** and then
**Verified**.

`pnpm studio` plus `#editor` opens a full-viewport stage. Set
`localStorage["pptx-ui.studio.semanticCanvas"]` to `"0"` for inspector-only
editing and a view-only outline.

Use `Cmd/Ctrl+Z` to undo the semantic patch. The input, canonical DeckSpec, and
compiled preview return to the previous revision together.

## 3. Switch the responsive target

Choose **Wide 16:9**, **Standard 4:3**, or **Portrait 9:16**. The canonical
content and IDs do not change. A pattern-owned compile step derives the deliberate
composition for that target, then produces a new HTML/PPTX proof. Responsive here
means target-aware presentation composition, not an infinitely flowing web page.

## 4. Read and resolve proof

Open **Proof**. A clean run names its source and compiled revisions, target,
artifact count, overflow count, and real diagnostics. When a diagnostic has a
semantic node ID, activating it returns to the relevant editor control.

Blocking diagnostics disable current-revision export. Fix the named content or
compatibility issue and wait for the next **Verified** revision; Studio never
labels an older artifact as current.

## 5. Export and recover

Open **Export** and download any of the six fixed artifacts:

- native editable PowerPoint (`.pptx`);
- canonical DeckSpec (`.pptx-ui.json`);
- HTML proof;
- manifest;
- diagnostics JSON;
- layout JSON.

Your first semantic edit also creates a validated local IndexedDB draft. **Local
drafts** shows save state and lets you restore or delete drafts. Two tabs never
silently overwrite each other: Studio offers **Open mine as a copy** or **Reload
saved draft**.

To prove the transparent round trip, export DeckSpec, choose **Import DeckSpec**,
review its slide/node/target/revision summary, and select **Import as new draft**.
Import is validation-first and never merges into the current draft.

PPTX UI-generated PowerPoint files also carry the canonical source and can be
reopened with **Import owned PPTX**. That promise is specific to unchanged PPTX
UI-owned files; it is not a claim that arbitrary PowerPoint content becomes
lossless React source.

With Node 22.18 or newer and the optional bridge installed, **Use PowerPoint
template** opens the narrower foreign-template workflow. Review the three support
tiers, choose a supported layout, map compatible DeckSpec text or embedded images
to placeholders, verify the schematic and diagnostics, then export a preserved
copy. The original stays unchanged and remains downloadable for the local
session. Unknown OOXML stays opaque; it does not become responsive DeckSpec.

## Go deeper

- [Architecture and the compiler boundary](ARCHITECTURE.md)
- [Compatibility and round-trip tiers](COMPATIBILITY.md)
- [Themes](THEMING.md)
- [Safe presentation utilities](TAILWIND.md)
- [Local data and security](STUDIO_SECURITY.md)
- [Performance budgets](STUDIO_PERFORMANCE.md)
- [Accessibility checklist](STUDIO_ACCESSIBILITY.md)
- [Optional content-free metrics](STUDIO_METRICS.md)
- [Troubleshooting](STUDIO_TROUBLESHOOTING.md)
- [Exact capability matrix](STUDIO_CAPABILITIES.md)
- [Release evidence and rollback](RELEASING_STUDIO.md)
