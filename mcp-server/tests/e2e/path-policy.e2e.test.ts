/**
 * 종단간 (issue #3, CWE-73): MCP 도구 인자로 서버가 아무 경로에나 파일을 쓰거나
 * 읽을 수 없어야 한다.
 *
 * 신고 내용 (BruceJin, 2026-04-15): "create_document 후 save_document 에
 * output_path: /tmp/hwpx-mcp-arbitrary-write.hwpx 를 주면 서버가 그대로 쓴다.
 * export_to_text·export_to_html 도 output_path 를 검증 없이 쓴다."
 *
 * 서버를 HWPX_MCP_ALLOWED_DIRS=<workspace> 로 띄우고, 밖을 가리키는 모든 경로가
 * 거절되며 실제로 파일이 생기지 않는지를 디스크에서 확인한다.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { McpClient } from '../helpers/mcp-client';

let workspace: string;
let outside: string;
let mcp: McpClient;
let docId: string;

beforeAll(async () => {
  workspace = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'hwpx-policy-ws-')));
  outside = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'hwpx-policy-out-')));
  mcp = await McpClient.start(workspace, { HWPX_MCP_ALLOWED_DIRS: workspace });
  docId = (await mcp.ok('create_document', { title: 'poc', creator: 'poc' })).doc_id;
}, 180_000);

afterAll(() => {
  mcp?.close();
  for (const dir of [workspace, outside]) if (dir) fs.rmSync(dir, { recursive: true, force: true });
});

async function refused(tool: string, args: Record<string, unknown>, pattern: RegExp) {
  const r = await mcp.call(tool, args);
  expect(r.isError, `${tool} should be refused: ${r.raw}`).toBe(true);
  expect(r.raw).toMatch(pattern);
}

describe(`path policy — ${McpClient.serverLabel()}`, () => {
  it('save_document refuses the PoC path outside the workspace and writes nothing', async () => {
    const target = path.join(outside, 'hwpx-mcp-arbitrary-write.hwpx');
    await refused('save_document', { doc_id: docId, output_path: target, create_backup: false, verify_integrity: false }, /outside the allowed directories/);
    expect(fs.existsSync(target)).toBe(false);
  });

  it('save_document refuses ../ traversal', async () => {
    const target = path.join(workspace, '..', path.basename(outside), 'escape.hwpx');
    await refused('save_document', { doc_id: docId, output_path: target }, /outside the allowed directories/);
    expect(fs.existsSync(path.join(outside, 'escape.hwpx'))).toBe(false);
  });

  it('save_document refuses a non-.hwpx destination inside the workspace', async () => {
    await refused('save_document', { doc_id: docId, output_path: path.join(workspace, '.bashrc') }, /must end with \.hwpx/);
  });

  it('export_to_text and export_to_html refuse outside paths and wrong kinds', async () => {
    await refused('export_to_text', { doc_id: docId, output_path: path.join(outside, 'a.txt') }, /outside/);
    await refused('export_to_html', { doc_id: docId, output_path: path.join(outside, 'a.html') }, /outside/);
    await refused('export_to_text', { doc_id: docId, output_path: path.join(workspace, 'config.json') }, /must end with/);
    await refused('export_to_html', { doc_id: docId, output_path: path.join(workspace, 'run.sh') }, /must end with/);
    expect(fs.readdirSync(outside)).toEqual([]);
  });

  it('export_to_text does not follow a symlink planted at the destination', async () => {
    const victim = path.join(workspace, 'victim.cfg');
    fs.writeFileSync(victim, 'DO NOT CHANGE');
    fs.symlinkSync(victim, path.join(workspace, 'report.txt'));
    await refused('export_to_text', { doc_id: docId, output_path: path.join(workspace, 'report.txt') }, /not a regular file/);
    expect(fs.readFileSync(victim, 'utf8')).toBe('DO NOT CHANGE');
  });

  it('export_to_pdf refuses outside and non-.pdf destinations before converting', async () => {
    await refused('export_to_pdf', { doc_id: docId, output_path: path.join(outside, 'a.pdf') }, /outside/);
    await refused('export_to_pdf', { doc_id: docId, output_path: path.join(workspace, 'a.sh') }, /must end with \.pdf/);
  });

  it('create_document refuses a planned file_path outside the workspace', async () => {
    await refused('create_document', { title: 't', file_path: path.join(outside, 'planned.hwpx') }, /outside/);
  });

  it('open_document and insert_image refuse reads outside the workspace', async () => {
    const outsideDoc = path.join(outside, 'secret.hwpx');
    fs.writeFileSync(outsideDoc, 'x');
    await refused('open_document', { file_path: outsideDoc }, /outside/);
    await refused('open_document', { file_path: '/etc/passwd' }, /must end with/);
    await refused('insert_image', { doc_id: docId, image_path: '/etc/passwd', section_index: 0, after_index: 0 }, /must end with/);
    const outsideImage = path.join(outside, 'a.png');
    fs.writeFileSync(outsideImage, 'x');
    await refused('insert_image', { doc_id: docId, image_path: outsideImage, section_index: 0, after_index: 0 }, /outside/);
  });

  it('still saves, reopens and exports normally inside the workspace', async () => {
    const doc = path.join(workspace, '사업계획서.hwpx');
    await mcp.ok('save_document', { doc_id: docId, output_path: doc });
    const reopened = await mcp.ok('open_document', { file_path: doc });
    await mcp.ok('save_document', { doc_id: reopened.doc_id });
    await mcp.ok('export_to_text', { doc_id: reopened.doc_id, output_path: path.join(workspace, 'out.txt') });
    await mcp.ok('export_to_html', { doc_id: reopened.doc_id, output_path: path.join(workspace, 'out.html') });
    for (const f of ['사업계획서.hwpx', '사업계획서.hwpx.bak', 'out.txt', 'out.html']) {
      expect(fs.statSync(path.join(workspace, f)).isFile(), f).toBe(true);
    }
    mcp.assertCleanStdout();
  });
});
