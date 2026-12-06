# Evaluate deck modules in fresh workers

The CLI evaluates authored JavaScript and TypeScript in a fresh worker per load.
TypeScript transpilation stays incremental in the preview server. Node resolves
the resulting module graph, so cyclic modules follow JavaScript initialization
rules. A worker keeps source logging off MCP stdout and releases its module
cache when evaluation ends.

The CLI uses the TypeScript 7.1 compiler API to transpile deck modules and
read their emitted imports. Compiler sessions are scoped to one source load.
The loader rewrites JSX debug filenames to portable project paths before
evaluation so diagnostics and write-back can locate the authored source.

A deck module is trusted executable source. The worker is process isolation
for module state and I/O. Studio continues to accept structured DeckSpec data
from its browser API.
