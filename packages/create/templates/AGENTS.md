# Working on this presentation

Keep the editable source in version control. Use the project's installed CLI from the deck directory. These examples assume the default `deck.tsx`. For another entry, pass its path to the preview, review, audit, fix and build commands.

## Choose a layout

- Run `npm exec -- pptx-ui plan "quarterly board review"` with the actual brief and choose an outline.
- Run `npm exec -- pptx-ui search "revenue trend"` to find relevant components and examples. Use `npm exec -- pptx-ui component Kpi --detail full` to see the props and example for one component.
- Browse all parts with `npm exec -- pptx-ui guide components`. Request a full example with `npm exec -- pptx-ui guide components Timeline`. Use `npm exec -- pptx-ui add --list` to discover source templates.
- Append `--json` to a one-shot command for a structured result. For example, run `npm exec -- pptx-ui doctor agents --json` to check the installed instructions and package versions.

## Write, inspect and export

1. Run `npm exec -- pptx-ui guide authoring` for supported React imports and layout rules. Prefer native text, tables and charts. Give each slide, region and editable text node a stable, unique ID.
2. For an existing deck, run `npm exec -- pptx-ui guide editing` for target discovery, revision checks and undo. Preserve the existing IDs.
3. Run `npm exec -- pptx-ui preview --contact-sheet` and inspect the PNG for clipping, alignment and repeated layouts. Use `npm exec -- pptx-ui review` to prioritize changes and `npm exec -- pptx-ui audit --json` to inspect the findings.
4. Run `npm exec -- pptx-ui fix --dry-run` to see proposed changes. Review each proposal, apply the smallest appropriate source edit and check the affected slides again.
5. Run `npm exec -- pptx-ui build` to regenerate the PowerPoint. Record which viewers actually opened the exported file.

## Using MCP

Start with `doctor`, `plan_deck`, `search_library`, `component_reference` and `read_template`. Call `open_deck` and pass the returned deck handle to `inspect_deck`, `contact_sheet` and `review_deck`. Use `review_deck` with mode `audit` for findings or `fix` for proposals. Apply approved operations with `edit_deck` against the current revision. Verify with `check_deck` and `render_slide`. Use `undo_edit` to reverse a change, `save_deck` to persist it and `export_deck` for the PowerPoint.

Read the installed guides offline in `node_modules/pptx-ui/docs/llms.txt`.
