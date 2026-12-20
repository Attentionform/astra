/** How to start this same program again: the standalone binary alone, or node with the script it is running. */
export function selfCommand(): string[] {
  const compiled = Boolean(process.versions.bun) && /\$bunfs|~BUN/.test(process.argv[1] ?? '');
  return compiled ? [process.execPath] : [process.execPath, process.argv[1]];
}
