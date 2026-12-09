# Tasks: add-tool-path-policy

## 1. Implementation

- [x] 1.1 `PathPolicy.ts`: allowed roots from `HWPX_MCP_ALLOWED_DIRS` with home/temp/cwd fallback, symlink-aware containment, per-tool extensions, non-regular write destinations refused, NUL/device/UNC refused
- [x] 1.2 `mcp-server/src/index.ts`: apply to open_document, save_document, create_document, export_to_text, export_to_html, export_to_pdf, insert_image, insert_image_in_cell
- [x] 1.3 `src/mcp/server.ts`: same policy in the extension's bundled server
- [x] 1.4 README (`HWPX_MCP_ALLOWED_DIRS`) and CHANGELOG (security, breaking notes)

## 2. Testing

- [x] 2.1 Unit: `tests/unit/path-policy.unit.test.ts`
- [x] 2.2 E2E with a real server and `HWPX_MCP_ALLOWED_DIRS`: issue #3 PoC refused and nothing written (`tests/e2e/path-policy.e2e.test.ts`)
- [x] 2.3 Existing `test-save-security.mjs` and `pdf-export` AC-9 adjusted to the extension rule
