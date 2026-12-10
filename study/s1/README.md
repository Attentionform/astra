# S1: page-estimate study

How close are ASTra's page estimates to the pages Word and LibreOffice lay out, and how close can a layout model get?

Runs on GitHub runners only (`.github/workflows/s1-page-study.yml`, on pushes to `study/s1-*`). Nothing here runs in
the product or in CI on other branches.

- `pool.json`: 4,000 documents drawn at random (seed 20261210) from the public docx corpus (docxcorp.us), 1,000 from
  each word-count bucket (100-499, 500-1999, 2000-9999, 10000+), excluding the 25,600 documents of earlier benchmarks.
- `collect.mjs`: one shard per job. Downloads each document, parses it with the engine built from this branch, records
  the engine's current estimates, Word's own page count and page markers saved in the file, LibreOffice's layout (page
  count; page and height of every block, found by matching its text in the PDF), and the layout properties of every
  block. Output holds ids, numbers and font names only; no document text leaves the runner. Each document is read in a
  child process with a time limit (6 minutes) and a memory limit, and each row is written when its document is done, so
  a document that loops or runs out of memory is recorded as `timed_out` or `crashed` and the shard keeps the rest.
  LibreOffice is outside those limits, so when the runner has less than 1.5 GB free the worker using the most memory is
  stopped and its document recorded as `out_of_memory` (one document took the whole runner down twice).
- `analyze.py`: the report (`RESULT.md` in the `s1-report` artifact and in the run summary).
- `run.json`: number of shards and an optional limit per shard. `"dataRuns": [run ids]` adds the shards of earlier
  runs, a later run's copy of a shard winning; with `"collect": false` nothing is collected again, and with
  `"only": [shard numbers]` just those shards are collected again and replace the earlier copies.
