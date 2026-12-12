/** `astra.json`, the defaults of a project for the command line (U4). */
import { describe, it, expect, afterEach, beforeEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { findConfigFile, projectConfig, readConfig } from '../../packages/cli/src/cli/project-config';

let root: string;
const write = (name: string, content: string): string => {
  const file = path.join(root, name);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, content);
  return file;
};

beforeEach(() => {
  root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-config-')));
});
afterEach(() => fs.rmSync(root, { recursive: true, force: true }));

describe('findConfigFile', () => {
  it('takes the nearest astra.json above the working folder', () => {
    const outer = write('astra.json', '{}');
    const inner = write('a/b/astra.json', '{}');
    expect(findConfigFile(path.join(root, 'a', 'b'))).toBe(inner);
    expect(findConfigFile(path.join(root, 'a'))).toBe(outer);
  });

  it('does not read the one of the home folder', () => {
    write('astra.json', '{}');
    fs.mkdirSync(path.join(root, 'project'));
    expect(findConfigFile(path.join(root, 'project'), root)).toBeUndefined();
  });
});

describe('readConfig', () => {
  it('reads the keys and resolves files from the folder of astra.json', () => {
    write('brand.md', '# Style Guide: Brand\n');
    const file = write('astra.json', JSON.stringify({ styleGuide: './brand.md', template: 'report', author: 'Jane', pageSize: 'A4' }));
    expect(readConfig(file).values).toEqual({ styleGuide: path.join(root, 'brand.md'), template: 'report', author: 'Jane', pageSize: 'A4' });
  });

  it('keeps a bundled guide name', () => {
    expect(readConfig(write('astra.json', '{"styleGuide":"corporate"}')).values.styleGuide).toBe('corporate');
  });

  it.each([
    ['{"styelGuide":"corporate"}', /did you mean "styleGuide"/],
    ['{"allowedDirs":["/"]}', /never widens/],
    ['{"template":"reprot"}', /not a template/],
    ['{"orientation":"sideways"}', /sideways/],
    ['{"author":5}', /must be a text value/],
    ['[1]', /not an object/],
    ['{', /not JSON/],
  ])('refuses %s', (content, message) => {
    expect(() => readConfig(write('astra.json', content))).toThrow(message);
  });

  it('refuses a file outside its folder, also through a link', () => {
    const outside = write('outside.md', 'x');
    const file = write('project/astra.json', '{"styleGuide":"../outside.md"}');
    expect(() => readConfig(file)).toThrow(/outside the folder/);
    fs.symlinkSync(outside, path.join(root, 'project', 'link.md'));
    fs.writeFileSync(file, '{"styleGuide":"./link.md"}');
    expect(() => readConfig(file)).toThrow(/outside the folder/);
  });

  it('says when a named file is not there', () => {
    expect(() => readConfig(write('astra.json', '{"template":"./none.docx"}'))).toThrow(/not there/);
  });

  it('is nothing when there is no astra.json', () => {
    expect(projectConfig(root)).toBeUndefined();
  });
});
