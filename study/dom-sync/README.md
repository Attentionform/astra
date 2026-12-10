# DOM-sync study

Evidence for the decision on ASTRA_DOM_FIRST_INDEX_DESIGN.md: how often does the engine's block list (`DocumentAST`)
disagree with the XML, and what does the copy before every batch cost? Runs on GitHub runners only
(`.github/workflows/study-dom-sync.yml`, branch `study/dom-sync`). Not for merging: the census hook in
`packages/engine/src/debug/sync-census.ts` and its two call sites in `operation-engine.ts` exist only on this branch.

- `census` job: the full test suite with `ASTRA_SYNC_CENSUS` set. After each batch and single operation the hook checks
  that every block is attached and listed in order, that block text matches the XML, that a fresh read of the same
  package gives the same blocks and ids, and that a failed or dry-run call keeps every id and version.
- `perf` job (`perf.mjs`): open, one-word edit, the pieces of the pre-batch copy, failed batch and rollback,
  120-operation batch, search and save, on 200 and 10,000 paragraphs, with and without 20 MB of media.
- `analyze` job (`analyze.py`): `RESULT.md` in the `dom-report` artifact and the run summary.
