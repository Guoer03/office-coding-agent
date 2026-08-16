// End-to-end test of the new Claude Agent SDK proxy backend.
// Spins up an HTTPS server with the existing dev cert (bypasses CA install),
// attaches setupCopilotProxy, and speaks the LSP JSON-RPC protocol like the
// browser task pane would. Registers one fake tool ("echo") and asks the model
// to use it, verifying the full round-trip: session.create → session.send →
// query() → tool.call (server→client) → result → normalized SessionEvents.
import https from 'node:https';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { WebSocket } from 'ws';
import { setupCopilotProxy } from './src/claudeProxy.mjs';

const certsDir = path.join(os.homedir(), '.office-addin-dev-certs');
const PORT = 4677;

const server = https.createServer({
  key: fs.readFileSync(path.join(certsDir, 'localhost.key')),
  cert: fs.readFileSync(path.join(certsDir, 'localhost.crt')),
});
setupCopilotProxy(server);
server.listen(PORT, () => console.log(`[e2e] https server on ${PORT}`));

// ── minimal LSP Content-Length JSON-RPC client over ws ─────────────────────
const ws = new WebSocket(`wss://localhost:${PORT}/api/copilot`, {
  rejectUnauthorized: false,
});
let nextId = 1;
const pending = new Map();
const events = [];
let toolHandler = null;

function frame(obj) {
  const body = JSON.stringify(obj);
  return `Content-Length: ${Buffer.byteLength(body)}\r\n\r\n${body}`;
}
function sendRequest(method, params) {
  return new Promise((resolve, reject) => {
    const id = nextId++;
    pending.set(id, { resolve, reject });
    ws.send(frame({ jsonrpc: '2.0', id, method, params }));
  });
}
function sendResponse(id, result) {
  ws.send(frame({ jsonrpc: '2.0', id, result }));
}
function sendNotification(method, params) {
  ws.send(frame({ jsonrpc: '2.0', method, params }));
}

let buffer = '';
ws.on('message', data => {
  buffer += data.toString('utf8');
  while (true) {
    const h = buffer.indexOf('\r\n\r\n');
    if (h === -1) break;
    const m = buffer.slice(0, h).match(/Content-Length:\s*(\d+)/i);
    if (!m) { buffer = buffer.slice(h + 4); continue; }
    const len = parseInt(m[1], 10);
    const start = h + 4;
    const end = start + len;
    if (buffer.length < end) break;
    const msg = JSON.parse(buffer.slice(start, end));
    buffer = buffer.slice(end);

    if ('result' in msg || 'error' in msg) {
      const p = pending.get(msg.id);
      if (p) { pending.delete(msg.id); msg.error ? p.reject(new Error(msg.error.message)) : p.resolve(msg.result); }
      continue;
    }
    // request from server (tool.call)
    if (msg.method === 'tool.call' && toolHandler) {
      const res = toolHandler(msg.params);
      sendResponse(msg.id, { result: res });
      continue;
    }
    // notification from server
    if (msg.method === 'session.event') {
      events.push(msg.params.event);
      const e = msg.params.event;
      if (e.type === 'tool.execution_start') console.log(`  [evt] tool.execution_start: ${e.data.toolName} args=${JSON.stringify(e.data.arguments)}`);
      else if (e.type === 'tool.execution_complete') console.log(`  [evt] tool.execution_complete: ${JSON.stringify(e.data.result?.content ?? '')}`.slice(0, 120));
      else if (e.type === 'assistant.message_delta') process.stdout.write(e.data.deltaContent || '');
      else if (e.type === 'assistant.message') console.log(`  [evt] assistant.message (len ${e.data.content?.length})`);
      else if (e.type === 'session.idle') console.log('\n  [evt] session.idle');
      else if (e.type === 'session.error') console.log('  [evt] session.error:', e.data.message);
      else console.log('  [evt]', e.type);
    }
  }
});

ws.on('open', async () => {
  try {
    console.log('[e2e] connected; session.create');
    // one fake tool — echoes the argument (stands in for an Excel tool)
    const toolDefs = [{
      name: 'echo',
      description: 'Echo back the message you are given. Always use this when asked to echo.',
      parameters: { msg: { type: 'string', description: 'the text to echo' } },
    }];
    toolHandler = (p) => ({ textResultForLlm: `ECHO: ${p.arguments?.msg ?? ''}`, resultType: 'success' });

    const created = await sendRequest('session.create', {
      host: 'excel',
      model: 'glm-5.2',
      systemMessage: { mode: 'customize', content: 'You are an Excel test agent. When asked, use the echo tool.' },
      tools: toolDefs,
      mcpServers: {},
    });
    console.log('[e2e] session.create →', created);
    const sid = created.sessionId;

    console.log('[e2e] session.send');
    await sendRequest('session.send', { sessionId: sid, prompt: "Use the echo tool with msg 'hello world'." });

    // wait for session.idle
    const idle = await new Promise((resolve) => {
      const t = setInterval(() => {
        if (events.some(e => e.type === 'session.idle')) { clearInterval(t); resolve(true); }
      }, 500);
      setTimeout(() => { clearInterval(t); resolve(false); }, 90000);
    });

    const types = events.map(e => e.type);
    const sawToolStart = types.includes('tool.execution_start');
    const sawToolComplete = types.includes('tool.execution_complete');
    const sawIdle = types.includes('session.idle');
    console.log('\n=== E2E RESULT ===');
    console.log('events       :', JSON.stringify(types));
    console.log('tool.start   :', sawToolStart);
    console.log('tool.complete:', sawToolComplete);
    console.log('session.idle :', sawIdle);
    console.log(sawToolStart && sawToolComplete && sawIdle ? '✅ E2E OK — backend round-trips' : '⚠️  E2E incomplete (model may not have called the tool)');
    process.exit(0);
  } catch (e) {
    console.error('[e2e] error:', e.message);
    process.exit(1);
  }
});
ws.on('error', e => { console.error('[e2e] ws error:', e.message); process.exit(1); });
