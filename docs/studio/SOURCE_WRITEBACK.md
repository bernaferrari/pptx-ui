# Source maps and limited TSX write-back

PPTX UI keeps source metadata in a separate `pptx-ui-source-map/v1` sidecar.
The sidecar is keyed by DeckSpec revision and explicit semantic node ID. It is
not part of DeckSpec v1 and does not affect the semantic deck revision.

Every portable location contains a project-relative file, positive start
position, optional complete end position, authored construct kind, and lowercase
SHA-256 of the exact source file. Absolute paths and generated anonymous IDs are
not portable mappings. Expanded primitive and component-invocation locations
are stored separately; a component call never proves that one of its expanded
leaves maps to a caller literal.

`generatePrimitiveTsx` is the universal fallback. It creates a new canonical,
primitive-only TSX file and never overwrites higher-level source. Generation is
deterministic, escapes text and strings through JavaScript literals, emits only
public authoring imports, and diagnoses non-JSON values.

## Supported in-place subset

The Node analyzer parses TSX with the TypeScript compiler API and never imports
or evaluates it. Direct primitive write-back accepts only:

- a single string or number literal child of an explicitly identified `Text`;
- an existing string, finite-number, or boolean literal prop on an explicitly
  identified imported primitive.

Expressions, calls, spreads, computed IDs, component internals, prop removal,
and structural primitive edits return a named refusal. Component edits require
a registered declarative adapter. The built-in `MetricGridSlide` adapter owns
only its literal invocation props and literal `metrics` array; it validates
stable metric IDs and supports text, tone, add, remove, and reorder operations.

## Diff-first transaction

`TsxWritebackService` is configured by a trusted Node caller with one absolute
project root. Browser requests never provide a path. The service resolves the
project-relative mapped file, rejects escapes and every symlink path segment,
rereads and hashes it, then returns a unified diff and one-use analysis token
without writing.

Apply requires that token plus explicit confirmation. The service rereads and
rehashes the file, writes a same-directory temporary file, preserves its mode,
renames atomically, and runs the configured validation callback. Failed
validation restores the original file atomically; a rollback failure is raised
as an explicit transaction failure rather than hidden.

The authenticated loopback Studio service exposes:

- `POST /api/studio/generated-tsx` with `{ document }`;
- `POST /api/studio/source-writeback/analyze` with
  `{ document, sourceMap, patch }`;
- `POST /api/studio/source-writeback/preview` with the same body;
- `POST /api/studio/source-writeback/apply` with `{ token, confirmed }`.

Source routes are disabled unless the trusted server caller supplies
`sourceWriteback.projectRoot`. Unsupported write-back never blocks DeckSpec or
generated TSX export.

## Studio interaction

The editor keeps the semantic action and source transaction deliberately
separate. A visual control applies its revision-checked DeckPatch immediately.
For the selected stable node ID, Studio then shows exactly one capability:

- `Can write back to <relative file>:<line>` after literal analysis succeeds;
- `Generated TSX only — <named reason>` when analysis refuses the construct;
- `No source mapping.` when the sidecar has no entry for that ID.

A supported edit still does not write automatically. `Preview source diff`
opens a focus-managed confirmation dialog containing the exact unified diff.
Cancel consumes the one-use token and leaves the DeckSpec edit intact. Confirm
asks the server to recheck the hash, atomically replace and validate the mapped
file, and roll back on failure. Stale and validation failures remain separate
from semantic edit success. After a successful write, the old sidecar is treated
as revision-stale until source is rebuilt and mapped again.

The Code view always exposes both canonical DeckSpec and deterministic
primitive-only generated TSX, including when no source service or sidecar is
available. The compiler HTML canvas carries renderer-owned `data-node-id`
attributes. A scriptless `sandbox="allow-same-origin"` iframe lets only the
parent editor translate clicks on those attributes into the same semantic
selection used by the inspector and source capability, and add a view-only
outline. No source code is executed to provide selection.
