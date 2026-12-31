// Minimal, inert second MCP service for claude-smoke.mjs, confined to the test profile.
import { createInterface } from 'node:readline';
for await (const line of createInterface({ input: process.stdin })) {
  const { id, method, params } = JSON.parse(line);
  if (id === undefined) continue;
  let result = {};
  if (method === 'initialize') {
    result = {
      protocolVersion: params.protocolVersion, capabilities: { tools: {} },
      serverInfo: { name: 'prior-fixture', version: '1.0.0' }
    };
  } else if (method === 'tools/list') {
    result = { tools: [
      { name: 'existing_tool', description: 'No-op control fixture', inputSchema: { type: 'object', properties: {} } }
    ] };
  }
  console.log(JSON.stringify({ jsonrpc: '2.0', id, result }));
}
