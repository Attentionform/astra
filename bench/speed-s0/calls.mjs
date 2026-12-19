// S0: reads what the hook wrote: how often each whole-package function ran and what it cost.
import { existsSync, readFileSync, writeFileSync } from 'node:fs';

export function reset(file) {
  writeFileSync(file, '');
}

export function read(file) {
  const totals = {};
  if (existsSync(file)) {
    for (const line of readFileSync(file, 'utf8').split('\n').filter(Boolean)) {
      const [name, ms] = line.split('\t');
      totals[name] ??= { count: 0, ms: 0 };
      totals[name].count++;
      totals[name].ms += Number(ms);
    }
  }
  return Object.entries(totals).map(([name, t]) => `${name} x${t.count} ${t.ms.toFixed(0)}ms`).join(', ');
}
