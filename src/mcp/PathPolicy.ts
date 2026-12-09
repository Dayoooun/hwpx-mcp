// Copy of mcp-server/src/PathPolicy.ts (the extension compiles only src/). Keep the two in sync.
/**
 * Where MCP tool arguments may make the server read or write files (issue #3, CWE-73/CWE-22).
 *
 * Every path that arrives in a tool argument goes through one of the two
 * functions here before it reaches `fs`. Two independent rules apply:
 *
 *  1. Location — the path, after resolving `..` and following symlinks, must
 *     lie inside an allowed directory. The allowed directories come from
 *     HWPX_MCP_ALLOWED_DIRS (separated by `path.delimiter`: `:` on macOS/Linux,
 *     `;` on Windows). When it is unset the server falls back to the user's
 *     home directory, the system temp directory and the server's working
 *     directory, so existing setups keep working.
 *  2. Kind — each tool may only touch its own file type (`.hwpx` for save,
 *     `.txt`/`.md` for text export, …). Even inside an allowed directory a
 *     caller therefore cannot overwrite `~/.bashrc`, `~/.ssh/authorized_keys`
 *     or a config file.
 *
 * Writes additionally refuse an existing destination that is a symlink or not
 * a regular file, so a `report.txt -> ~/.bashrc` link cannot redirect a write.
 */
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

export class PathPolicyError extends Error {}

export const ENV_ALLOWED_DIRS = 'HWPX_MCP_ALLOWED_DIRS';

/** Longer arguments are refused before any filesystem walk (PATH_MAX on Linux). */
export const MAX_PATH_LENGTH = 4096;

/** Not defined on Windows, where opening never follows a symlink in the last component silently. */
const O_NOFOLLOW = fs.constants.O_NOFOLLOW ?? 0;

export const EXTENSIONS = {
  document: ['.hwpx', '.hwp'],
  hwpx: ['.hwpx'],
  text: ['.txt', '.md'],
  html: ['.html', '.htm'],
  pdf: ['.pdf'],
  image: ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.tif', '.tiff', '.svg'],
} as const;

/** The path with symlinks followed as far as it exists; the missing tail is appended as-is. */
function realpathOfExisting(target: string): string {
  let existing = target;
  const tail: string[] = [];
  for (;;) {
    try {
      return path.join(fs.realpathSync.native(existing), ...tail.reverse());
    } catch {
      const parent = path.dirname(existing);
      if (parent === existing) return target;
      tail.push(path.basename(existing));
      existing = parent;
    }
  }
}

/** Allowed directories, canonicalised. Read on every call so tests and hosts can change the env. */
export function allowedRoots(env: NodeJS.ProcessEnv = process.env): string[] {
  const configured = (env[ENV_ALLOWED_DIRS] || '')
    .split(path.delimiter)
    .map(entry => entry.trim())
    .filter(Boolean);
  const roots = configured.length ? configured : [os.homedir(), os.tmpdir(), process.cwd()];
  return [...new Set(roots.map(root => realpathOfExisting(path.resolve(root))))];
}

function isInside(root: string, candidate: string): boolean {
  const relative = path.relative(root, candidate);
  // Only a real `..` component escapes; a name like `..report.hwpx` stays inside.
  const escapes = relative === '..' || relative.startsWith('..' + path.sep);
  return !escapes && !path.isAbsolute(relative);
}

function checkCommon(raw: unknown, label: string): string {
  if (typeof raw !== 'string' || raw.trim() === '') {
    throw new PathPolicyError(`${label} is required`);
  }
  if (raw.length > MAX_PATH_LENGTH) throw new PathPolicyError(`${label} is longer than ${MAX_PATH_LENGTH} characters`);
  if (raw.includes('\0')) throw new PathPolicyError(`${label} contains a NUL byte`);
  // Windows device and UNC namespaces (\\.\PhysicalDrive0, \\?\C:\..., \\server\share).
  if (/^[\\/]{2}/.test(raw)) throw new PathPolicyError(`${label} must not be a device or network path`);
  return path.resolve(raw);
}

function checkExtension(resolved: string, allowed: readonly string[], label: string): void {
  const ext = path.extname(resolved).toLowerCase();
  if (!allowed.includes(ext)) {
    throw new PathPolicyError(`${label} must end with ${allowed.join(', ')} (got "${ext || 'no extension'}")`);
  }
}

function checkInsideRoots(real: string, label: string, shown: string): void {
  const roots = allowedRoots();
  if (!roots.some(root => isInside(root, real))) {
    throw new PathPolicyError(
      `${label} is outside the allowed directories: ${shown}. ` +
      `Allowed: ${roots.join(', ')}. Set ${ENV_ALLOWED_DIRS} to change them.`
    );
  }
}

/** Validate a file the tool will read. Returns the absolute path to open. */
export function resolveReadPath(raw: unknown, allowedExtensions: readonly string[], label = 'file_path'): string {
  const resolved = checkCommon(raw, label);
  checkExtension(resolved, allowedExtensions, label);
  const real = realpathOfExisting(resolved);
  // A symlink named photo.png must not point at ~/.ssh/id_rsa.
  checkExtension(real, allowedExtensions, label);
  checkInsideRoots(real, label, resolved);
  if (fs.existsSync(real) && !fs.statSync(real).isFile()) {
    throw new PathPolicyError(`${label} is not a regular file: ${resolved}`);
  }
  return resolved;
}

/** Validate a file the tool will create or replace. Returns the absolute path to write. */
export function resolveWritePath(raw: unknown, allowedExtensions: readonly string[], label = 'output_path'): string {
  const resolved = checkCommon(raw, label);
  checkExtension(resolved, allowedExtensions, label);
  let existing: fs.Stats | null = null;
  try {
    existing = fs.lstatSync(resolved);
  } catch {
    existing = null;
  }
  if (existing && !existing.isFile()) {
    throw new PathPolicyError(
      `${label} already exists and is not a regular file (symlink, directory or device): ${resolved}`
    );
  }
  // The parent directory may itself be (or contain) a symlink; judge where it really is.
  const realParent = realpathOfExisting(path.dirname(resolved));
  checkInsideRoots(path.join(realParent, path.basename(resolved)), label, resolved);
  return resolved;
}

function sameFile(a: fs.BigIntStats, b: fs.BigIntStats): boolean {
  return a.dev === b.dev && a.ino === b.ino;
}

/**
 * The checks above look at a path; another process could swap a directory in it
 * for a symlink before the file is opened. Once a descriptor is open it no
 * longer depends on the path, so judge the descriptor: it must be the file the
 * path leads to *now*, and that file must still pass the policy.
 */
function verifyOpened(fd: number, resolved: string, allowedExtensions: readonly string[], label: string, forWrite: boolean): void {
  const opened = fs.fstatSync(fd, { bigint: true });
  if (!opened.isFile()) throw new PathPolicyError(`${label} is not a regular file: ${resolved}`);
  // A hard link would let a write land in a file that lives elsewhere under another name.
  if (forWrite && opened.nlink > 1n) throw new PathPolicyError(`${label} has other hard links; refusing to write: ${resolved}`);
  const real = fs.realpathSync.native(resolved);
  checkExtension(real, allowedExtensions, label);
  checkInsideRoots(real, label, resolved);
  if (!sameFile(opened, fs.statSync(real, { bigint: true }))) {
    throw new PathPolicyError(`${label} changed while it was being opened: ${resolved}`);
  }
}

/** Check, open and read a file in one step, so the bytes come from the file that was checked. */
export function readFileChecked(raw: unknown, allowedExtensions: readonly string[], label = 'file_path'): { path: string; data: Buffer } {
  const resolved = resolveReadPath(raw, allowedExtensions, label);
  const fd = fs.openSync(resolved, 'r');
  try {
    verifyOpened(fd, resolved, allowedExtensions, label, false);
    return { path: resolved, data: fs.readFileSync(fd) };
  } finally {
    fs.closeSync(fd);
  }
}

/** Check, open and write a file in one step. The last path component is never followed if it is a symlink. */
export function writeFileChecked(raw: unknown, allowedExtensions: readonly string[], data: string | Uint8Array, label = 'output_path'): string {
  const resolved = resolveWritePath(raw, allowedExtensions, label);
  const fd = fs.openSync(resolved, fs.constants.O_WRONLY | fs.constants.O_CREAT | O_NOFOLLOW, 0o644);
  try {
    verifyOpened(fd, resolved, allowedExtensions, label, true);
    // Truncate only after the checks, so a refused write leaves an existing file intact.
    fs.ftruncateSync(fd, 0);
    fs.writeFileSync(fd, data);
  } finally {
    fs.closeSync(fd);
  }
  return resolved;
}
