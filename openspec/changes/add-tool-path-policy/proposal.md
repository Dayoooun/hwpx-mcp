# Change: Restrict file paths taken from MCP tool arguments (issue #3, CWE-73)

## Why

Tool arguments (`output_path`, `file_path`, `image_path`) reached `fs.writeFileSync` / `fs.readFileSync`
unchecked. Any MCP client could create or overwrite any file the server process can write
(`save_document({ output_path: "/tmp/x.hwpx" })`, `export_to_text({ output_path: "~/.bashrc" })`) and read
any file through `open_document` / `insert_image`. Reported as issue #3 with a working PoC.

## What Changes

- New module `PathPolicy` (`mcp-server/src/PathPolicy.ts`, copied to `src/mcp/PathPolicy.ts` for the
  extension's bundled server). Every path from a tool argument passes it before reaching `fs`.
- **Location:** after resolving `..` and following symlinks, the path must lie inside an allowed directory.
  Allowed directories come from `HWPX_MCP_ALLOWED_DIRS` (`path.delimiter`-separated). Unset → home
  directory, OS temp directory and server cwd.
- **Kind:** each tool accepts only its own extensions — save/create `.hwpx`; open `.hwpx`/`.hwp`;
  text export `.txt`/`.md`; HTML export `.html`/`.htm`; PDF export `.pdf`; images: common image extensions.
  For reads, the symlink target's extension is checked too.
- **Writes** refuse an existing destination that is not a regular file (symlink, directory, device).
- Empty paths, NUL bytes and Windows device / UNC paths (`\\.\…`, `\\server\…`) are refused.
- **BREAKING:** exports without a matching extension, and writes onto an existing symlink, now fail.
  Paths outside the allowed directories fail (by default only paths outside home/temp/cwd).

## Decisions

- Default roots are broad (home, temp, cwd) so Claude Desktop setups, whose cwd is often `/`, keep working.
  The extension rule is always on, so even inside home a caller cannot write `.bashrc`,
  `authorized_keys` or config files. Operators narrow it with `HWPX_MCP_ALLOWED_DIRS`.
- Duplicated file instead of a shared import: the extension's `tsconfig` has `rootDir: src`.

## Impact

- Affected specs: `file-access` (new capability)
- Affected code: `mcp-server/src/PathPolicy.ts` (new), `mcp-server/src/index.ts` (open/save/create/
  export_to_text/html/pdf/insert_image/insert_image_in_cell), `src/mcp/PathPolicy.ts` (new),
  `src/mcp/server.ts`, tests, README, CHANGELOG
