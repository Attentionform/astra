/**
 * The ASTra skill (rows 59 to 61): the generated parts are current, and everything the skill tells an agent to run exists.
 *  - references/operations* and the bundle in the CLI are what `npm run gen:skill` writes now;
 *  - every `astra ...` command in a bash example names a real command and only real flags (checked against the built binary's own help);
 *  - every JSON example that is an operation passes the schema gate of `batch`;
 *  - every MCP tool named in the text exists, and every link to a file of the skill resolves.
 */
import { describe, it, expect } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import { spawnSync } from 'child_process';
import { z } from 'zod';
import { BatchOperationsSchema } from '../../packages/engine/src/internal';
import { getToolDefinitions } from '../../packages/engine/src/tool-layer/lib/mcp/schema-dump';
import { skillFiles, renderBundle, SKILL_DIR, BUNDLE_FILE, generatedReferenceFiles } from '../../scripts/gen-skill';

const CLI_JS = path.resolve(__dirname, '../../packages/cli/dist/cli.js');
const files = skillFiles();
const GLOBAL_FLAGS = new Set(['--json', '--verbose', '--version', '--help', '--office-version']);

const help = (cmd?: string): string => {
  const r = spawnSync(process.execPath, [CLI_JS, ...(cmd ? [cmd, '--help'] : ['--help'])], { encoding: 'utf8' });
  return r.status === 0 ? r.stdout : '';
};

function fenced(md: string, lang: string): string[] {
  const out: string[] = [];
  const re = new RegExp('```' + lang + '\\n([\\s\\S]*?)\\n```', 'g');
  let m: RegExpExecArray | null;
  while ((m = re.exec(md)) !== null) out.push(m[1]);
  return out;
}

describe('skill files are generated and current', () => {
  it('every generated reference on disk is what the generator makes now', () => {
    for (const [rel, content] of Object.entries(generatedReferenceFiles())) {
      expect(fs.readFileSync(path.join(SKILL_DIR, rel), 'utf8').replace(/\r\n/g, '\n'), `${rel} is out of date: run npm run gen:skill`).toBe(content);
    }
    const onDisk = fs.readdirSync(path.join(SKILL_DIR, 'references', 'operations')).sort();
    expect(onDisk).toEqual(Object.keys(generatedReferenceFiles()).filter((f) => f.startsWith('references/operations/')).map((f) => path.basename(f)).sort());
  });

  it('the bundle in the CLI holds every skill file, as it is now', () => {
    expect(fs.readFileSync(BUNDLE_FILE, 'utf8').replace(/\r\n/g, '\n'), 'skill-bundle.generated.ts is out of date: run npm run gen:skill').toBe(renderBundle(files));
  });

  it('SKILL.md has the name, a description that fits, and the version stamp', () => {
    const md = files['SKILL.md'];
    const front = /^---\n([\s\S]*?)\n---\n/.exec(md)?.[1] ?? '';
    expect(front).toMatch(/^name: astra$/m);
    const description = /^description: (.+)$/m.exec(front)?.[1] ?? '';
    expect(description.length).toBeGreaterThan(40);
    expect(description.length).toBeLessThanOrEqual(1024);
    expect(front).toMatch(/^ {2}astra-version: "\{\{astraVersion\}\}"$/m);
    expect(md.split('\n').length).toBeLessThan(120);
  });

  it('every topic file the skill names exists, and every relative link resolves', () => {
    for (const [rel, md] of Object.entries(files)) {
      for (const m of md.matchAll(/`(references\/[A-Za-z0-9_./-]+\.md)`/g)) expect(files[m[1]], `${rel} names ${m[1]}`).toBeDefined();
      for (const m of md.matchAll(/\]\(([^)#]+\.md)\)/g)) {
        const target = path.posix.normalize(path.posix.join(path.posix.dirname(rel), m[1]));
        expect(files[target], `${rel} links ${m[1]}`).toBeDefined();
      }
    }
  });
});

describe('what the skill tells an agent to run exists', () => {
  const helpOf = new Map<string, string>();
  const commandHelp = (cmd: string): string => {
    if (!helpOf.has(cmd)) helpOf.set(cmd, help(cmd));
    return helpOf.get(cmd) as string;
  };
  const top = help();

  it('every astra command in a bash example is a command, with flags it lists', () => {
    const problems: string[] = [];
    let seen = 0;
    for (const [rel, md] of Object.entries(files)) {
      for (const block of fenced(md, 'bash')) {
        for (const line of block.split('\n')) {
          const at = line.search(/(^|\|\s*)astra\s/);
          if (at < 0) continue;
          seen++;
          const words = line.slice(line.indexOf('astra ') + 6).trim().split(/\s+/);
          const cmd = words.find((w) => !w.startsWith('-'));
          if (cmd === undefined || !top.includes(`  ${cmd} `) && !top.includes(`  ${cmd}\n`)) {
            problems.push(`${rel}: "${line.trim()}": no command ${cmd}`);
            continue;
          }
          const text = commandHelp(cmd);
          for (const flag of words.filter((w) => /^--[a-z][a-z-]*/.test(w)).map((w) => /^--[a-z][a-z-]*/.exec(w)![0])) {
            if (!GLOBAL_FLAGS.has(flag) && !text.includes(flag)) problems.push(`${rel}: "${line.trim()}": ${cmd} has no ${flag}`);
          }
        }
      }
    }
    expect(seen).toBeGreaterThan(5);
    expect(problems).toEqual([]);
  });

  it('every astra command named in text (a code span "astra <command>") is a command', () => {
    const problems: string[] = [];
    for (const [rel, md] of Object.entries(files)) {
      for (const m of md.matchAll(/`astra ([a-z][a-z-]*)[^`]*`/g)) {
        if (!top.includes(`  ${m[1]} `) && !top.includes(`  ${m[1]}\n`)) problems.push(`${rel}: ${m[0]}`);
      }
    }
    expect(problems).toEqual([]);
  });

  it('every JSON example that is a list of operations, or one operation, passes the schema gate of batch', () => {
    let checked = 0;
    for (const [rel, md] of Object.entries(files)) {
      for (const block of fenced(md, 'json')) {
        const value = JSON.parse(block) as unknown;
        const ops = Array.isArray(value) ? value : [value];
        if (!ops.every((o) => typeof o === 'object' && o !== null && 'action' in o)) continue;
        const parsed = (BatchOperationsSchema as unknown as z.ZodType).safeParse({ operations: ops });
        expect(parsed.success, `${rel}: ${block.slice(0, 120)} -> ${parsed.success ? '' : JSON.stringify(parsed.error.issues[0])}`).toBe(true);
        checked++;
      }
    }
    expect(checked).toBeGreaterThan(30);
  });

  it('every MCP tool named in a code span exists', () => {
    const tools = new Set(getToolDefinitions().map((t) => t.name));
    const problems: string[] = [];
    for (const [rel, md] of Object.entries(files)) {
      for (const m of md.matchAll(/`([a-z]+(?:_[a-z]+)+)`/g)) {
        if (/^(open|inspect|search|execute|save|close|new|compose|export|visual|get|preview|revert|redo|validate|sanitize|normalize|import|restore|describe)_/.test(m[1]) && !tools.has(m[1])) problems.push(`${rel}: ${m[1]}`);
      }
    }
    expect(problems).toEqual([]);
  });

  it('every MCP option named after a tool exists in that tool', () => {
    const tools = new Map(getToolDefinitions().map((t) => [t.name, Object.keys((z.toJSONSchema(t.schema as z.ZodType, { target: 'draft-7', io: 'input' }) as { properties?: object }).properties ?? {})]));
    const problems: string[] = [];
    for (const [rel, md] of Object.entries(files)) {
      // "`tool_name` `option: value`" or "`tool_name` `option`" in the same table cell or sentence.
      for (const m of md.matchAll(/`([a-z]+(?:_[a-z]+)+)` `([A-Za-z]+)(?::[^`]*)?`/g)) {
        const options = tools.get(m[1]);
        if (options && !options.includes(m[2])) problems.push(`${rel}: ${m[1]} has no option ${m[2]}`);
      }
    }
    expect(problems).toEqual([]);
  });
});
