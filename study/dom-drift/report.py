"""Sums up the drift records of one test run into a short Markdown report and a full table."""
import collections
import glob
import json
import os
import sys

source, target = sys.argv[1], sys.argv[2]
os.makedirs(target, exist_ok=True)
checks = collections.Counter()
rows = collections.defaultdict(lambda: {'checks': 0, 'tests': set(), 'ops': collections.Counter(), 'examples': []})
for name in glob.glob(os.path.join(source, '**', 'drift-*.jsonl'), recursive=True):
    with open(name, encoding='utf-8') as handle:
        for line in handle:
            try:
                record = json.loads(line)
            except ValueError:
                continue
            checks[record['phase']] += 1
            for finding in record['findings']:
                key = (record['phase'], finding['kind'], finding.get('field') or '', finding.get('blockType') or '', finding.get('versionMoved'))
                row = rows[key]
                row['checks'] += 1
                row['tests'].add(record['test'])
                row['ops'][record['op']] += 1
                example = {'op': record['op'], 'test': record['test'], 'example': finding.get('example')}
                if len(row['examples']) < 5 and all(e['op'] != record['op'] for e in row['examples']):
                    row['examples'].append(example)

table = [{'phase': k[0], 'kind': k[1], 'field': k[2], 'blockType': k[3], 'versionMoved': k[4], 'checks': v['checks'], 'tests': len(v['tests']), 'ops': v['ops'].most_common(), 'examples': v['examples']}
         for k, v in rows.items()]
table.sort(key=lambda r: (r['phase'], -r['tests']))
with open(os.path.join(target, 'drift.json'), 'w', encoding='utf-8') as handle:
    json.dump({'checks': checks, 'rows': table}, handle, indent=1, default=list)

# The checksum differs for nearly every block and is planned to be computed on demand (M8.4): one line, not a table full of it.
sums = [r for r in table if r['field'] == 'checksum']
sum_tests = set()
for key, row in rows.items():
    if key[2] == 'checksum' and key[0] == 'end':
        sum_tests |= row['tests']
table = [r for r in table if r['field'] != 'checksum']
with open(os.path.join(target, 'RESULT.md'), 'w', encoding='utf-8') as out:
    out.write('# DOM drift report\n\nChecks run: ' + ', '.join(f'{phase} {count}' for phase, count in sorted(checks.items())) + '\n')
    out.write(f'\n`checksum` differs from a fresh read in {len(sum_tests)} tests after the call ({len(sums)} variants; left out of the tables, see drift.json).\n')
    for phase, title in (('end', 'After the call (what the next call and the user see)'), ('rewound', 'After a rewind (failed call or dry run)'), ('op', 'After each operation (what a later operation of the same batch sees)')):
        part = [r for r in table if r['phase'] == phase]
        out.write(f'\n## {title}\n\n{len(part)} different findings.\n\n| Kind | Field | Block | Version moved | Tests | Operations |\n|---|---|---|---|---|---|\n')
        for r in part[:80]:
            ops = ', '.join(f'{name or "?"} ({count})' for name, count in r['ops'][:4])
            moved = '' if r['versionMoved'] is None else ('yes' if r['versionMoved'] else 'no')
            out.write(f"| {r['kind']} | {r['field']} | {r['blockType']} | {moved} | {r['tests']} | {ops} |\n")
