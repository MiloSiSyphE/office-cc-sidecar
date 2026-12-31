// Controls only. No user prompts, model turns, Excel reads or MCP tool calls.
// Run from the source or release directory with Node.js 22+ and Claude Code.
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir, homedir } from 'node:os';
import { join, resolve, delimiter, isAbsolute } from 'node:path';
import { createInterface } from 'node:readline';
import { setTimeout as sleep } from 'node:timers/promises';
import assert from 'node:assert/strict';

const expected = [
  'plan_task', 'advanced_batch', 'build_live_dashboard', 'polish_dashboard',
  'get_active_context', 'read_range', 'write_range', 'format_range', 'batch_write', 'batch_format', 'verify_report', 'check_presentation','vba_project_status','set_dashboard_filters',
  'inspect_workbook_structure', 'diagnose_workbook', 'manage_sheet', 'create_pivot_or_table',
  'create_chart', 'list_charts', 'vba_list_modules', 'vba_upsert_module', 'vba_run_macro',
  'describe_chart', 'modify_chart', 'list_pivots', 'describe_pivot', 'modify_pivot',
  'list_shapes', 'modify_shape', 'list_slicers', 'filter_slicer', 'create_slicer',
  'workbook_catalog', 'inspect_range', 'find_cells', 'edit_range', 'sort_range',
  'filter_range', 'modify_table', 'manage_name', 'edit_validation', 'conditional_format',
  'worksheet_view', 'sheet_layout', 'recalculate', 'save_workbook_copy', 'export_sheet_pdf',
  'excel_object'
];
function localCli() {
  if (process.argv[3]) return [resolve(process.argv[3])];
  if (process.platform !== 'win32') return ['claude'];
  const dirs = [...(process.env.PATH || '').split(delimiter), join(homedir(), '.local/bin')];
  if (process.env.APPDATA) dirs.push(join(process.env.APPDATA, 'npm'));
  for (const dir of dirs.filter(isAbsolute)) {
    const native = join(dir, 'claude.exe');
    if (existsSync(native)) return [native];
    if (!existsSync(join(dir, 'claude.cmd'))) continue;
    const pkg = join(dir, 'node_modules/@anthropic-ai/claude-code');
    if (existsSync(join(pkg, 'bin/claude.exe'))) return [join(pkg, 'bin/claude.exe')];
    for (const js of ['cli.js', 'cli-wrapper.cjs']) {
      if (existsSync(join(pkg, js))) return [process.execPath, join(pkg, js)];
    }
  }
  throw Error('Cannot find Claude Code. Specify the absolute path to claude.exe after the bridge path.');
}

const file = resolve(process.argv[2] || (existsSync('ExcelComBridge.exe') ?
  'ExcelComBridge.exe' : 'artifacts/ExcelComBridge.exe'));
assert(existsSync(file), 'Build ExcelComBridge first or specify its path.');
const workflow = readFileSync(new URL('../AGENT_WORKFLOW_SPEC.md', import.meta.url), 'utf8');
assert(workflow.trim());
const [program, ...entry] = localCli();
const dir = mkdtempSync(join(tmpdir(), 'excel-live-'));
try {
  const config = join(dir, 'mcp.json');
  // Simulate an existing local MCP service inside a throwaway profile. It
  // must remain visible when the application adds its session-only server.
  const prior = join(dir, 'claude');
  mkdirSync(prior);
  writeFileSync(join(prior, '.claude.json'), JSON.stringify({ mcpServers: {
    'existing-mcp': { type: 'stdio', command: process.execPath,
      args: [fileURLToPath(new URL('./existing-mcp-fixture.mjs', import.meta.url))] }
  } }));
  const dll = file.toLowerCase().endsWith('.dll');
  writeFileSync(config, JSON.stringify({ mcpServers: { 'excel-live': {
    type: 'stdio', command: dll ? 'dotnet' : file, args: dll ? [file, '--mcp'] : ['--mcp'],
    env: { EXCEL_SIDECAR_HWND_FILE: join(dir, 'no-excel.txt') }
  } } }));
  const child = spawn(program, [...entry, '--mcp-config', config, '--append-system-prompt', workflow,
    '-p', '--verbose', '--input-format', 'stream-json', '--output-format', 'stream-json',
    '--permission-prompt-tool','stdio','--permission-mode','auto','--no-session-persistence'], {
    cwd: dir, windowsHide: true,
    env: { ...process.env, CLAUDE_CONFIG_DIR: join(dir, 'claude'), CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC: '1' }
  });
  const done = new Promise(resolve => child.once('close', resolve));
  let problem;
  child.on('error', e => { problem = e; });
  child.stdin.on('error', e => { problem = e; });
  child.stderr.resume();
  const lines = createInterface({ input: child.stdout })[Symbol.asyncIterator]();
  const timer = setTimeout(() => { problem = Error('Claude control requests timed out.'); child.kill(); }, 45000);
  async function request(id, subtype) {
    child.stdin.write(JSON.stringify({ type: 'control_request', request_id: id, request: { subtype } }) + '\n');
    while (true) {
      const item = await lines.next();
      if (item.done) throw problem || Error('Claude closed before ' + subtype + ' completed.');
      const packet = JSON.parse(item.value);
      if (packet.type !== 'control_response' || packet.response?.request_id !== id) continue;
      assert.equal(packet.response.subtype, 'success', subtype + ' failed');
      return packet.response.response;
    }
  }
  try {
    const initial = await request('init', 'initialize');
    console.log('Claude Code', initial.claude_code_version, 'current_permission_mode', initial.current_permission_mode);
    if (initial.current_permission_mode) {
      assert(['auto', 'manual', 'default'].includes(initial.current_permission_mode), 'Unexpected permission mode in clean profile');
      if (initial.current_permission_mode !== 'auto') console.warn('Auto requested but not active. Inspect account, model and organization policy.');
    }
    let server;
    for (let i = 0; i < 15; i++) {
      const result = await request(String(i), 'mcp_status');
      server = result.mcpServers?.find(x => x.name === 'excel-live');
      const other = result.mcpServers?.find(x => x.name === 'existing-mcp');
      console.log('excel-live:', server?.status, 'prior MCP:', other?.status, other?.tools?.map(x => x.name));
      if (server?.status === 'connected' && other?.status === 'connected' && other?.tools[0]?.name === 'existing_tool') break;
      if (i === 14) throw Error('Both MCP servers must be available');
      await sleep(700);
    }
    assert.equal(server?.status, 'connected');
    const names = server.tools.map(t => t.name);
    assert.deepEqual(names.sort(), expected.sort());
    console.log('Claude Code -> excel-live connected. Verified all 49 tool names:', names.join(', '));
  } finally {
    clearTimeout(timer);
    child.stdin.end();
    const limit = setTimeout(() => child.kill(), 6000);
    await done;
    clearTimeout(limit);
  }
  if (problem) throw problem;
  assert.equal(child.exitCode, 0, 'Claude did not exit cleanly');
} finally {
  rmSync(dir, { recursive: true, force: true, maxRetries: 5 });
}
