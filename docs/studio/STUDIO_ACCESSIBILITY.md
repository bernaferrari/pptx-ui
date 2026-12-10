# Studio accessibility and interaction checklist

The application UI targets WCAG 2.2 AA. The compiled slide preview is a visual
artifact, not the only way to operate the editor: the slide rail, semantic
inspector, Code view, Proof view, diagnostic list, and artifact downloads expose
the same work through normal document controls.

## Automated release checks

- No serious or critical axe findings in the fresh editor, edited editor, Proof
  view, import dialog, or conflict dialog.
- Every form field has a programmatic label and a visible focus state.
- The preview iframe has a current slide title and a non-visual Proof/DeckSpec
  alternative.
- Selection, compile, import, save, and conflict changes use restrained status
  announcements rather than competing assertive live regions.
- Controls used on touch are at least 44 by 44 CSS pixels; mobile fields use a
  16px font.
- Motion is removed when `prefers-reduced-motion: reduce` is active.
- The application has no document-level horizontal overflow at 390px or 200%
  zoom. Rails and inspectors may have deliberate internal scrolling.

## Manual keyboard script

1. Use the skip link to reach the main content.
2. Tab through the primary call to action, editor modes, target switcher, slide
   rail, inspector fields, metric actions, Proof view, and artifact menu. Focus
   remains visible and follows the visual order.
3. Edit a field, press `Cmd/Ctrl+Enter`, and confirm that compile status changes
   once. Blur commits once as well; it does not create a duplicate undo entry.
4. Press `Cmd/Ctrl+Z` and `Cmd/Ctrl+Shift+Z` outside a form field. Inside a text
   field, native text editing shortcuts remain available.
5. Trigger delete, import, draft restore, stale export, and source-apply flows.
   Focus moves into a decision dialog and returns to the invoking control.
6. Switch to Proof, activate a diagnostic, and confirm focus/selection moves to
   the relevant semantic control when a node ID exists.
7. Complete the same pass at 200% browser zoom and at a 390px viewport.

## Screen-reader script

- The page starts with one useful title and ordered headings.
- Slide choices announce position/title and current state.
- Edit/Code/Proof and target choices announce their selected state.
- The compiler status says queued, compiling, verified, stale, unavailable, or
  failed without repeatedly reading the entire proof bundle.
- Diagnostics announce severity, code, explanation, and affected semantic ID.
- Import tiers say one of `DeckSpec`, `PPTX UI-owned PPTX`, or `template bridge`;
  they never announce a foreign deck as lossless source.
- Decorative marks and icons remain hidden; icon-only controls have names.

Release evidence should record browser, OS, assistive technology, date, and
result. Never record slide content in the checklist.

## Alpha.3 release evidence

| Date       | Environment                              | Coverage                                                                                                                                                                                                                               | Result                                    |
| ---------- | ---------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------- |
| 2026-08-21 | Playwright 1.61, bundled Chromium, macOS | Fresh editor, edited Proof view, DeckSpec import decision, draft conflict, and template bridge scanned with axe-core 4.13; keyboard focus restoration, 390px geometry, 44px controls, stale-result gating, and sandbox naming asserted | Pass: no serious or critical axe findings |

The automated gate does not claim a full VoiceOver, NVDA, or JAWS certification.
The manual script above remains the release checklist for assistive-technology
testing on supported operating-system/browser pairs.
