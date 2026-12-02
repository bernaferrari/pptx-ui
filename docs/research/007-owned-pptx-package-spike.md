# Packaging spike: PPTX UI-owned source parts

Date: 2026-08-21

> Runtime note (2026-08-29): the repository baseline subsequently moved from
> Node 20 to Node >=22. The original spike wording below is historical.

## Decision

PPTX UI uses a post-processing step over PptxGenJS output. PptxGenJS 4.0.1
writes the initial package through its public `writeFile` API. JSZip 3.10.1
then reads and rewrites the package through its public API, while
fast-xml-parser 5.2.5 validates the OPC metadata and builds the owned XML
parts. No PptxGenJS private field, generated module, or dependency-internal ZIP
object is read or patched.

The owned payload is stored as an OOXML custom XML data item:

- `customXml/pptx-ui-deck-source.xml` contains the PPTX UI envelope;
- `customXml/pptx-ui-deck-source-properties.xml` contains the standard custom
  XML datastore item properties and namespace schema reference;
- `customXml/_rels/pptx-ui-deck-source.xml.rels` relates the data item to its
  properties with the standard `customXmlProps` relationship;
- `_rels/.rels` relates the package to the data item with the standard
  `customXml` relationship;
- `[Content_Types].xml` has explicit, non-clobbering overrides for both parts.

The envelope namespace is
`https://pptx-ui.dev/ns/owned-deck-source/v1`; its media type is
`application/vnd.pptx-ui.deckspec+xml`. The exact canonical DeckSpec UTF-8 bytes
are base64 encoded. Base64 was selected over escaped JSON because it preserves
the exact hashed bytes without XML whitespace, entity, or newline ambiguity.

## Alternatives evaluated

1. **A PptxGenJS custom-package hook.** Rejected because the installed public
   API has no supported arbitrary-part/relationship hook. The public byte/file
   writer remains sufficient as the first stage.
2. **Post-process with JSZip and XML tooling.** Selected. It is deterministic,
   works on the repository's Node 20+ contract, uses MIT-licensed maintained
   dependencies, and leaves slide, chart, table, and media parts semantically
   unchanged.
3. **Add a preservation-oriented OOXML library.** Not selected. No extra OOXML
   object model is needed for four focused OPC mutations, and adding one would
   enlarge the trust and maintenance surface.

## Integrity and version policy

Object keys are recursively sorted, JSON has no insignificant whitespace, and
the resulting UTF-8 bytes are hashed with SHA-256. The hash detects corruption;
it is not a signature and makes no authorship claim. The envelope records its
schema version, DeckSpec schema/format, semantic revision, selected Studio
target, target-composer version, pattern versions, and generator package/version.
No creation timestamp is included, so two serializations of the same inputs are
byte-identical. Local absolute paths and `file:` provenance are rejected.

Schema version 1 is read exactly. Unknown envelope or DeckSpec versions are
reported as unsupported; there is no best-effort reinterpretation. A payload
with a bad hash, graph, canonical form, or semantic revision is invalid and is
never downgraded to foreign/no-source import.

## Safety bounds

Before JSZip inflates any entry, a focused ZIP central-directory scanner rejects
encryption, ZIP64, multi-disk packages, unsafe or duplicate part names, excessive
entry counts, excessive entry/aggregate uncompressed sizes, and decompression
ratios over the configured limit. JSZip then checks CRC-32 while reading. The
default DeckSpec payload limit is 5 MiB and the envelope limit is 7 MiB. Studio
also enforces a 64 MiB upload limit and accepts bytes, never a browser-supplied
filesystem path or remote URL.

## Spike and compatibility results

| Path                                               | Environment/result                | Owned source result                                                 |
| -------------------------------------------------- | --------------------------------- | ------------------------------------------------------------------- |
| PptxGenJS 4.0.1 → JSZip 3.10.1 → reader            | automated, macOS/Node 22          | exact payload, hash, IDs, and revision recovered                    |
| `unzip -t`                                         | automated                         | package valid                                                       |
| Native text/table/chart structure                  | automated                         | native OOXML objects and semantic names retained                    |
| LibreOfficeDev 26.8.0.0.alpha0 open/export to PPTX | automated probe                   | valid PPTX, but custom XML was stripped; reader reports `no-source` |
| Microsoft PowerPoint 14.5 on macOS                 | installation/version probed only  | save preservation unverified                                        |
| Keynote                                            | unavailable in this environment   | unverified                                                          |
| Google Slides import/export                        | manual service access unavailable | unverified                                                          |

LibreOffice stripping is explicit product information, not an unexplained test
result. The alpha guarantee is lossless reopen of an unchanged PPTX UI-generated
file. It does not yet guarantee that every viewer preserves the recovery channel
after editing and saving. The separate `.pptx-ui.json` DeckSpec artifact remains
the durable escape hatch.

## Verification surface

`tests/owned-pptx-roundtrip.test.mjs` covers deterministic serialization, package
registration, exact recovery, Studio export/import, absent source, missing or
duplicate parts and relationships, wrong content type, hash/payload/schema
tampering, unsafe paths, duplicate ZIP entries, encryption, decompression abuse,
payload limits, native objects, `unzip -t`, and the LibreOffice preservation
probe.
