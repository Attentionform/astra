"""DOM-sync study, report. Reads the census records written by the test suite (ASTRA_SYNC_CENSUS) and the timing
results of perf.mjs, and writes RESULT.md. Usage: python analyze.py <censusDir> <vitest.json> <perf.json> <outDir>"""
import json
import os
import re
import sys
from collections import Counter, defaultdict

census_dir, vitest_json, perf_json, out = sys.argv[1:5]
os.makedirs(out, exist_ok=True)
recs = []
for name in sorted(os.listdir(census_dir)) if os.path.isdir(census_dir) else []:
    if name.endswith('.jsonl'):
        with open(os.path.join(census_dir, name)) as f:
            for line in f:
                line = line.strip()
                if line:
                    try:
                        recs.append(json.loads(line))
                    except json.JSONDecodeError:
                        pass

L = []
P = L.append
P('# DOM-sync study: does the block list drift from the XML?\n')
P('Every batch and single operation run by the test suite was checked (`packages/engine/src/debug/sync-census.ts`): '
  'are all blocks attached and listed in order, does each block\'s text match its XML, does a fresh read of the same '
  'package give the same blocks and ids, and does a failed or dry-run call leave every id and version as before. '
  'The check only records; it never changes a result.\n')

kind_of = lambda p: p.split(':')[0]
with_problem = [r for r in recs if r.get('problems')]
P('## Summary\n')
P(f'- Calls checked: **{len(recs)}** in {len(set(r["test"].split(" > ")[0] for r in recs))} test files.')
P(f'- Calls with at least one disagreement: **{len(with_problem)}** ({100 * len(with_problem) / max(1, len(recs)):.1f}%).')
P(f'- Ids minted or chosen in a session and renamed by a fresh read (expected, not counted as a problem): {sum(r.get("sessionIdsRenamed", 0) for r in recs)} ids in {sum(1 for r in recs if r.get("sessionIdsRenamed"))} calls.')
failed = [r for r in recs if not r.get('success')]
P(f'- Failed calls (rolled back): {len(failed)}; dry runs: {sum(1 for r in recs if r.get("dryRun"))}.')
census_ms = sorted(r.get('ms', 0) for r in recs)
if census_ms:
    P(f'- Cost of the check itself: median {census_ms[len(census_ms) // 2]} ms per call.')

P('\n## Disagreements by kind\n')
P('| kind | calls | test files | example |\n|---|---|---|---|')
by_kind = defaultdict(list)
for r in recs:
    for p in r.get('problems', []):
        by_kind[kind_of(p)].append((r, p))
for k, items in sorted(by_kind.items(), key=lambda kv: -len(kv[1])):
    files = set(r['test'].split(' > ')[0] for r, _ in items)
    ex = items[0][1].replace('|', '/')[:150]
    P(f'| {k} | {len(items)} | {len(files)} | {ex} |')

P('\n## Disagreements by operation\n')
P('Operation of the call (a batch with several operations counts for each distinct one).\n')
P('| operation | calls | with a disagreement | kinds |\n|---|---|---|---|')
op_total, op_bad, op_kinds = Counter(), Counter(), defaultdict(Counter)
for r in recs:
    for op in set(r.get('ops') or ['(none)']):
        op_total[op] += 1
        if r.get('problems'):
            op_bad[op] += 1
            for p in r['problems']:
                op_kinds[op][kind_of(p)] += 1
for op, n in sorted(op_bad.items(), key=lambda kv: -kv[1])[:40]:
    P(f'| {op} | {op_total[op]} | {n} | {", ".join(f"{k} {v}" for k, v in op_kinds[op].most_common(4))} |')
clean = [op for op in op_total if not op_bad[op]]
P(f'\nOperations that never disagreed ({len(clean)}): ' + ', '.join(sorted(clean)) + '.')

P('\n## Where (test files with the most disagreeing calls)\n')
P('| test file | calls with a disagreement |\n|---|---|')
for f, n in Counter(r['test'].split(' > ')[0] for r in with_problem).most_common(25):
    P(f'| {f} | {n} |')

# Vitest outcome with the check on.
P('\n## Test suite with the check on\n')
try:
    v = json.load(open(vitest_json))
    P(f'- Tests: {v.get("numPassedTests")} passed, {v.get("numFailedTests")} failed, {v.get("numPendingTests", 0)} skipped, of {v.get("numTotalTests")}.')
    fails = [(t.get('fullName') or t.get('title'), (tr.get('name') or '')) for tr in v.get('testResults', []) for t in tr.get('assertionResults', []) if t.get('status') == 'failed']
    if fails:
        P('- Failing with the check on (the check adds a fresh parse per call, so slow tests can time out):')
        for name, file in fails[:30]:
            P(f'  - `{re.sub(r"^.*?(tests/|packages/)", r"\\1", file)}`: {name}')
except Exception as e:  # noqa: BLE001
    P(f'- (no test report: {e})')

# Timing.
P('\n## Timing (GitHub runner)\n')
try:
    perf = json.load(open(perf_json))
    P(f'Node {perf.get("node")}, {perf.get("cpus")} CPUs ({perf.get("cpuModel")}). Medians in milliseconds.\n')
    cols = [('open', 'open'), ('oneWordEdit', 'one-word edit (batch)'), ('cloneAST', 'cloneAST'), ('capturePackageSnapshot', 'package snapshot'),
            ('serializeDocumentXml', 'serialize document.xml'), ('checksumAllBlocks', 'checksum every block'), ('failedBatchRollback', 'failed batch + rollback'),
            ('batch120', '120-operation batch'), ('searchPlain', 'search'), ('searchRegex', 'regex search'), ('rezip', 'save (rezip)')]
    P('| document | blocks | document.xml | ' + ' | '.join(c[1] for c in cols) + ' | copy share of edit | RSS after edits |')
    P('|' + '---|' * (len(cols) + 5))
    for r in perf['runs']:
        cells = [str(r.get(k, {}).get('median', '')) if isinstance(r.get(k), dict) else '' for k, _ in cols]
        P(f'| {r["label"]} | {r["blocks"]} | {r["documentXmlBytes"] / 1048576:.1f} MB | ' + ' | '.join(cells) + f' | {100 * r["copyShareOfEdit"]:.0f}% | {r["rssAfterEditsMb"]} MB |')
except Exception as e:  # noqa: BLE001
    P(f'(no timing results: {e})')

open(os.path.join(out, 'RESULT.md'), 'w').write('\n'.join(L) + '\n')
# Examples for reading (test names and problem lines only; no document content).
with open(os.path.join(out, 'examples.jsonl'), 'w') as f:
    for k, items in by_kind.items():
        for r, p in items[:40]:
            f.write(json.dumps({'kind': k, 'test': r['test'], 'ops': r.get('ops'), 'problem': p}) + '\n')
print('\n'.join(L))
