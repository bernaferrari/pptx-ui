# Bound renderer asset reads to the project

Renderers resolve local image sources within their configured working directory.
They share a Node-only file reader that checks the canonical path and matches
the file bytes to the requested image format. The PPTX renderer embeds those
validated bytes directly. The browser exporter checks PNG and JPEG signatures
before it hands an image to the PPTX library.

The semantic deck continues to store the author-provided asset reference.
Renderers receive a working directory from their existing callers.
