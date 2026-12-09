/**
 * PathPolicy (issue #3): tool arguments may only name files of the tool's own
 * kind, inside the allowed directories, and never through a symlink that
 * leads elsewhere.
 */
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { resolveReadPath, resolveWritePath, readFileChecked, writeFileChecked, allowedRoots, EXTENSIONS, ENV_ALLOWED_DIRS, MAX_PATH_LENGTH, PathPolicyError } from '../../src/PathPolicy';

let workspace: string;
let outside: string;
let saved: string | undefined;

beforeEach(() => {
  workspace = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'hwpx-policy-ws-')));
  outside = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'hwpx-policy-out-')));
  saved = process.env[ENV_ALLOWED_DIRS];
  process.env[ENV_ALLOWED_DIRS] = workspace;
});

afterEach(() => {
  if (saved === undefined) delete process.env[ENV_ALLOWED_DIRS];
  else process.env[ENV_ALLOWED_DIRS] = saved;
  fs.rmSync(workspace, { recursive: true, force: true });
  fs.rmSync(outside, { recursive: true, force: true });
});

describe('resolveWritePath', () => {
  it('accepts a new file of the right kind inside the workspace', () => {
    const target = path.join(workspace, '보고서.hwpx');
    expect(resolveWritePath(target, EXTENSIONS.hwpx)).toBe(target);
  });

  it('refuses an absolute path outside the workspace (the PoC in the report)', () => {
    expect(() => resolveWritePath(path.join(outside, 'x.hwpx'), EXTENSIONS.hwpx)).toThrow(/outside the allowed directories/);
  });

  it('refuses ../ traversal out of the workspace', () => {
    const escape = path.join(workspace, '..', path.basename(outside), 'x.hwpx');
    expect(() => resolveWritePath(escape, EXTENSIONS.hwpx)).toThrow(PathPolicyError);
  });

  it('refuses the wrong file kind even inside the workspace', () => {
    expect(() => resolveWritePath(path.join(workspace, '.bashrc'), EXTENSIONS.text)).toThrow(/must end with/);
    expect(() => resolveWritePath(path.join(workspace, 'authorized_keys'), EXTENSIONS.hwpx)).toThrow(/must end with/);
    expect(() => resolveWritePath(path.join(workspace, 'run.sh'), EXTENSIONS.html)).toThrow(/must end with/);
  });

  it('refuses an existing symlink as destination, even one with the right extension', () => {
    const victim = path.join(workspace, 'victim.txt');
    fs.writeFileSync(victim, 'keep');
    fs.symlinkSync(victim, path.join(workspace, 'report.txt'));
    expect(() => resolveWritePath(path.join(workspace, 'report.txt'), EXTENSIONS.text)).toThrow(/not a regular file/);
  });

  it('refuses a directory inside the workspace that is a symlink to outside', () => {
    fs.symlinkSync(outside, path.join(workspace, 'link'));
    expect(() => resolveWritePath(path.join(workspace, 'link', 'x.hwpx'), EXTENSIONS.hwpx)).toThrow(/outside the allowed directories/);
  });

  it('refuses empty, NUL and device/UNC paths', () => {
    expect(() => resolveWritePath('', EXTENSIONS.hwpx)).toThrow(/required/);
    expect(() => resolveWritePath(undefined, EXTENSIONS.hwpx)).toThrow(/required/);
    expect(() => resolveWritePath(path.join(workspace, 'a\0.hwpx'), EXTENSIONS.hwpx)).toThrow(/NUL/);
    expect(() => resolveWritePath('\\\\.\\PhysicalDrive0.hwpx', EXTENSIONS.hwpx)).toThrow(/device or network/);
    expect(() => resolveWritePath('//server/share/x.hwpx', EXTENSIONS.hwpx)).toThrow(/device or network/);
  });

  it('accepts names that merely start with two dots', () => {
    fs.mkdirSync(path.join(workspace, '..archive'));
    for (const name of ['..report.hwpx', path.join('..archive', 'report.hwpx')]) {
      const target = path.join(workspace, name);
      expect(resolveWritePath(target, EXTENSIONS.hwpx)).toBe(target);
    }
  });

  it('accepts a directory prefix only on a path boundary', () => {
    // workspace "/tmp/ws" must not allow "/tmp/ws-evil/x.hwpx".
    const sibling = workspace + '-evil';
    fs.mkdirSync(sibling);
    try {
      expect(() => resolveWritePath(path.join(sibling, 'x.hwpx'), EXTENSIONS.hwpx)).toThrow(/outside/);
    } finally {
      fs.rmSync(sibling, { recursive: true, force: true });
    }
  });
});

describe('resolveReadPath', () => {
  it('accepts a document inside the workspace', () => {
    const file = path.join(workspace, 'a.hwpx');
    fs.writeFileSync(file, 'x');
    expect(resolveReadPath(file, EXTENSIONS.document)).toBe(file);
  });

  it('refuses a file outside the workspace', () => {
    const file = path.join(outside, 'a.hwpx');
    fs.writeFileSync(file, 'x');
    expect(() => resolveReadPath(file, EXTENSIONS.document)).toThrow(/outside/);
  });

  it('refuses a correctly named symlink that points at another kind of file', () => {
    const secret = path.join(workspace, 'id_rsa');
    fs.writeFileSync(secret, 'secret');
    fs.symlinkSync(secret, path.join(workspace, 'photo.png'));
    expect(() => resolveReadPath(path.join(workspace, 'photo.png'), EXTENSIONS.image, 'image_path')).toThrow(/must end with/);
  });

  it('refuses a symlink that leads outside the workspace', () => {
    const file = path.join(outside, 'a.png');
    fs.writeFileSync(file, 'x');
    fs.symlinkSync(file, path.join(workspace, 'a.png'));
    expect(() => resolveReadPath(path.join(workspace, 'a.png'), EXTENSIONS.image)).toThrow(/outside/);
  });
});

describe('allowedRoots', () => {
  it('splits the env variable on the platform delimiter', () => {
    process.env[ENV_ALLOWED_DIRS] = [workspace, outside].join(path.delimiter);
    expect(allowedRoots()).toEqual([workspace, outside]);
  });

  it('falls back to home, temp and cwd when unset', () => {
    delete process.env[ENV_ALLOWED_DIRS];
    const roots = allowedRoots();
    expect(roots).toContain(fs.realpathSync(os.homedir()));
    expect(roots).toContain(fs.realpathSync(os.tmpdir()));
    expect(roots).toContain(fs.realpathSync(process.cwd()));
  });
});

describe('long arguments', () => {
  it('refuses a path longer than MAX_PATH_LENGTH before walking it', () => {
    const long = path.join(workspace, 'a/'.repeat(MAX_PATH_LENGTH), 'x.hwpx');
    const started = Date.now();
    expect(() => resolveReadPath(long, EXTENSIONS.document)).toThrow(/longer than/);
    expect(() => resolveWritePath(long, EXTENSIONS.hwpx)).toThrow(/longer than/);
    expect(Date.now() - started).toBeLessThan(100);
  });
});

describe('readFileChecked / writeFileChecked', () => {
  it('writes and reads back a file inside the workspace', () => {
    const target = path.join(workspace, 'out.txt');
    expect(writeFileChecked(target, EXTENSIONS.text, '한글')).toBe(target);
    fs.writeFileSync(target + '.md', 'x');
    expect(fs.readFileSync(target, 'utf8')).toBe('한글');
    writeFileChecked(target, EXTENSIONS.text, 'ab');
    expect(fs.readFileSync(target, 'utf8')).toBe('ab');
    expect(readFileChecked(target + '.md', EXTENSIONS.text).data.toString()).toBe('x');
  });

  it('refuses to write through a hard link and leaves both names unchanged', () => {
    const victim = path.join(workspace, 'victim.cfg');
    fs.writeFileSync(victim, 'DO NOT CHANGE');
    const link = path.join(workspace, 'report.txt');
    fs.linkSync(victim, link);
    expect(() => writeFileChecked(link, EXTENSIONS.text, 'pwned')).toThrow(/hard links/);
    expect(fs.readFileSync(victim, 'utf8')).toBe('DO NOT CHANGE');
  });

  it('refuses outside paths without creating anything', () => {
    const target = path.join(outside, 'x.txt');
    expect(() => writeFileChecked(target, EXTENSIONS.text, 'x')).toThrow(/outside/);
    expect(fs.existsSync(target)).toBe(false);
    fs.writeFileSync(path.join(outside, 'y.hwpx'), 'secret');
    expect(() => readFileChecked(path.join(outside, 'y.hwpx'), EXTENSIONS.document)).toThrow(/outside/);
  });
});
