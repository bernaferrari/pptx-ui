# Working on this presentation

Run `npm exec -- pptx-ui guide components` to browse built-in parts. Request a ready-to-edit deck with `npm exec -- pptx-ui guide components Timeline`. Copy the relevant JSX and give each instance a unique ID. Run `npm exec -- pptx-ui add --list` to discover source templates.

When creating a slide, run `npm exec -- pptx-ui guide authoring` for the supported React imports, component IDs and build checks. When changing an existing slide, run `npm exec -- pptx-ui guide editing` for target discovery, revision checks and undo.

Read the same guides offline in `node_modules/pptx-ui/docs/llms.txt`. Keep the editable source in version control and regenerate the PowerPoint from it.
