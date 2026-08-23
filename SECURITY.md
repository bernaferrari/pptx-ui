# Security policy

The project is an unpublished architecture alpha and does not yet have a public security intake address.

Do not publish a suspected vulnerability in an issue. Once the repository is published, use GitHub private vulnerability reporting. Reports should include the affected package/version, reproduction, impact, and whether untrusted presentation content or registry input is required.

Security-sensitive areas include:

- registry path traversal and overwrite behavior;
- remote asset fetching;
- image decoder inputs;
- OOXML package generation and parsing;
- agent patch authorization and provenance;
- template import;
- external renderer workers.

The current registry installer validates target paths and refuses overwrites by default. Arbitrary remote asset fetching and arbitrary PPTX import are intentionally out of scope for the alpha.
