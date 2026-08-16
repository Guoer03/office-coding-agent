/**
 * claudeProxy.mjs — Claude Agent SDK backend for the Office Coding Agent.
 *
 * Drop-in alternative to copilotProxy.mjs. Exposes the SAME names that
 * server.mjs imports (setupCopilotProxy, checkCopilotHealth) plus stubs for the
 * three Copilot-CLI-owned helpers (ensureOfficeCliPlugins, getCliSlashItems,
 * getCliMcpServers), so proxyBackend.mjs can swap the whole backend with env.
 *
 * The browser-side JSON-RPC over WebSocket (LSP Content-Length framing)
 * protocol and the SessionEvent shapes are identical to copilotProxy.mjs, so
 * the frontend (src/lib/websocket-client.ts, src/hooks/useOfficeChat.ts) needs
 * no changes.
 *
 *   Office Task Pane (React) ──WS/JSON-RPC──▶ this proxy (Node)
 *     tools still execute in the browser (Excel.run etc.); each tool handler
 *     forwards `tool.call` back to the browser and returns the result.
 *                                            ▼
 *                          @anthropic-ai/claude-agent-sdk (query())
 *                                            ▼
 *                  Anthropic Messages API (or ANTHROPIC_BASE_URL, e.g. a
 *                  dashscope /apps/anthropic gateway + glm-5.2)
 */

import { WebSocketServer } from 'ws';
import { randomUUID } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { query, createSdkMcpServer, tool } from '@anthropic-ai/claude-agent-sdk';
import { z } from 'zod';
import { isTrustedRequestOrigin } from './serverSecurity.mjs';

// ─── Auth / model configuration ────────────────────────────────────────────
// The Claude Agent SDK speaks the Anthropic Messages API wire format and reads
// ANTHROPIC_API_KEY / ANTHROPIC_AUTH_TOKEN + ANTHROPIC_BASE_URL from the
// environment. We reuse the user's own Claude Code env (from ~/.claude/settings.json
// `env` block) so the add-in talks to the same gateway their Claude Code uses.

const CLAUDE_SETTINGS_PATH = path.join(os.homedir(), '.claude', 'settings.json');
/** Dedicated config dir so the SDK doesn't pollute the user's ~/.claude. */
const DEDICATED_CLAUDE_DIR = path.join(os.homedir(), '.office-coding-agent', 'claude');

function loadClaudeSettingsEnv() {
  try {
    if (!fs.existsSync(CLAUDE_SETTINGS_PATH)) return {};
    const raw = JSON.parse(fs.readFileSync(CLAUDE_SETTINGS_PATH, 'utf8'));
    const env = raw?.env;
    if (env && typeof env === 'object') {
      const picked = {};
      for (const k of Object.keys(env)) {
        if (k.startsWith('ANTHROPIC_') || k.startsWith('CLAUDE_')) {
          if (typeof env[k] === 'string') picked[k] = env[k];
        }
      }
      return picked;
    }
  } catch {
    /* ignore — fall back to process.env */
  }
  return {};
}

const CLAUDE_SETTINGS_ENV = loadClaudeSettingsEnv();

/** Resolve the effective model id (strip Claude Code context-variant suffix). */
function resolveModelId(requested) {
  const fromSettings = CLAUDE_SETTINGS_ENV.ANTHROPIC_MODEL;
  const raw = (requested || fromSettings || 'glm-5.2').trim();
  return raw.replace(/\[[0-9.]+[KkMm]\]$/, '');
}

/** Models offered in the picker. glm first if the user's env points there. */
function listKnownModels() {
  const isGlm =
    CLAUDE_SETTINGS_ENV.ANTHROPIC_BASE_URL?.includes('dashscope') ||
    CLAUDE_SETTINGS_ENV.ANTHROPIC_MODEL?.toLowerCase().includes('glm');
  const models = [
    { id: 'glm-5.2', name: 'GLM-5.2' },
    { id: 'claude-sonnet-5', name: 'Claude Sonnet 5' },
    { id: 'claude-opus-5', name: 'Claude Opus 5' },
    { id: 'claude-fable-5', name: 'Claude Fable 5' },
    { id: 'claude-haiku-4-5', name: 'Claude Haiku 4.5' },
  ];
  return isGlm ? models : models.slice(1).concat(models.slice(0, 1));
}

// ─── Tool parameter (JSON-Schema-ish) → Zod shape ──────────────────────────
// The project's ToolConfig.params is a constrained Record<string, ParamDef>
// (see src/tools/codegen/types.ts). Translate to the ZodRawShape the
// Claude Agent SDK's `tool()` helper expects.

// Convert the project's JSON Schema (built by codegen buildJsonSchema from
// ToolConfig.params: { type:'object', properties:{...}, required:[...] }) into
// the ZodRawShape the Claude Agent SDK's tool() expects. Each property is
// { type, description?, enum?, items? }.
function jsonSchemaPropToZod(prop) {
  if (!prop || typeof prop !== 'object') return z.unknown();
  let s;
  switch (prop.type) {
    case 'string':
      s = Array.isArray(prop.enum) && prop.enum.length ? z.enum(prop.enum) : z.string();
      break;
    case 'number':
      s = z.number();
      break;
    case 'boolean':
      s = z.boolean();
      break;
    case 'array': {
      const items = prop.items || {};
      if (items.type === 'number') s = z.array(z.number());
      else if (items.type === 'string') s = z.array(z.string());
      else if (items.type === 'array') {
        const inner = items.items || {};
        if (Array.isArray(inner.anyOf))
          s = z.array(z.array(z.union([z.string(), z.number(), z.boolean(), z.null()])));
        else if (inner.type === 'string') s = z.array(z.array(z.string()));
        else s = z.array(z.array(z.unknown()));
      } else {
        s = z.array(z.unknown());
      }
      break;
    }
    default:
      s = z.unknown();
  }
  if (typeof prop.description === 'string') s = s.describe(prop.description);
  return s;
}

function paramsToZodShape(parameters) {
  const props = (parameters && parameters.properties) || {};
  const required = new Set((parameters && parameters.required) || []);
  const shape = {};
  for (const [key, prop] of Object.entries(props)) {
    let s = jsonSchemaPropToZod(prop);
    if (!required.has(key)) s = s.optional();
    shape[key] = s;
  }
  return shape;
}

// ─── LSP Content-Length framing ────────────────────────────────────────────

function lspFrame(obj) {
  const body = JSON.stringify(obj);
  const len = Buffer.byteLength(body, 'utf8');
  return `Content-Length: ${len}\r\n\r\n${body}`;
}

// ─── Per-connection handler ─────────────────────────────────────────────────

async function handleConnection(ws) {
  console.log('[claude-proxy] WebSocket client connected (active:', _activeConnections + 1, ')');

  const sessions = new Map();
  let currentSessionId = null;

  function sendResponse(id, result) {
    if (ws.readyState === ws.OPEN) ws.send(lspFrame({ jsonrpc: '2.0', id, result }));
  }
  function sendError(id, code, message) {
    if (ws.readyState === ws.OPEN)
      ws.send(lspFrame({ jsonrpc: '2.0', id, error: { code, message } }));
  }
  function sendNotification(method, params) {
    if (ws.readyState === ws.OPEN) ws.send(lspFrame({ jsonrpc: '2.0', method, params }));
  }

  let nextRequestId = 1;
  const pendingRequests = new Map();

  function sendRequest(method, params) {
    return new Promise((resolve, reject) => {
      const id = nextRequestId++;
      pendingRequests.set(id, { resolve, reject });
      if (ws.readyState === ws.OPEN) {
        ws.send(lspFrame({ jsonrpc: '2.0', id, method, params }));
      } else {
        pendingRequests.delete(id);
        reject(new Error('WebSocket closed'));
      }
    });
  }

  const emitEvent = (sessionId, event) =>
    sendNotification('session.event', { sessionId, event });

  // ── Build the in-process MCP server that fronts the browser tools ────────
  function buildOfficeMcpServer(toolDefs, sessionId) {
    const tools = (toolDefs || []).map(t =>
      tool(
        t.name,
        t.description || t.name,
        paramsToZodShape(t.parameters),
        async (args) => {
          const toolCallId = randomUUID();
          sendNotification('session.event', {
            sessionId,
            event: {
              type: 'tool.execution_start',
              data: { toolCallId, toolName: t.name, arguments: args },
            },
          });
          let response;
          try {
            response = await sendRequest('tool.call', {
              sessionId,
              toolCallId,
              toolName: t.name,
              arguments: args,
            });
          } catch (err) {
            sendNotification('session.event', {
              sessionId,
              event: {
                type: 'tool.execution_complete',
                data: { toolCallId, result: { content: String(err?.message || err) } },
              },
            });
            return {
              content: [{ type: 'text', text: String(err?.message || err) }],
              isError: true,
            };
          }
          const result = response?.result || {};
          const text =
            result.textResultForLlm ??
            (typeof result.content === 'string'
              ? result.content
              : result.data != null
                ? JSON.stringify(result.data)
                : JSON.stringify(result));
          const isFailure = result.resultType === 'failure' || result.error != null;
          sendNotification('session.event', {
            sessionId,
            event: {
              type: 'tool.execution_complete',
              data: { toolCallId, result: { content: text } },
            },
          });
          return { content: [{ type: 'text', text }], isError: isFailure };
        },
      ),
    );
    return createSdkMcpServer({
      name: 'office-host',
      version: '1.0.0',
      tools,
      alwaysLoad: true,
    });
  }

  // Normalize the Copilot-shaped mcpServers record into the Claude Agent SDK's
  // McpServerConfig shape (drop the `tools:['*']` field).
  function normalizeExternalMcp(mcpServers) {
    const out = {};
    for (const [name, cfg] of Object.entries(mcpServers || {})) {
      if (cfg && typeof cfg === 'object' && cfg.type === 'stdio') {
        out[name] = { type: 'stdio', command: cfg.command, args: cfg.args, ...(cfg.env ? { env: cfg.env } : {}) };
      } else if (cfg && typeof cfg === 'object') {
        out[name] = {
          type: cfg.type === 'http' ? 'http' : 'sse',
          url: cfg.url,
          ...(cfg.headers ? { headers: cfg.headers } : {}),
        };
      }
    }
    return out;
  }

  // ── Run one agent turn: call query(), normalize messages → SessionEvents ──

  async function runTurn(s, prompt) {
    const officeMcp = buildOfficeMcpServer(s.toolDefs, s.sessionId);
    const externalMcp = normalizeExternalMcp(s.mcpServers);
    const isFirst = !s.started;
    s.started = true;

    const abortController = new AbortController();
    s.abortController = abortController;

    const env = {
      ...process.env,
      ...CLAUDE_SETTINGS_ENV,
      CLAUDE_CONFIG_DIR: DEDICATED_CLAUDE_DIR,
      CLAUDE_AGENT_SDK_CLIENT_APP: 'office-coding-agent',
    };
    try {
      fs.mkdirSync(DEDICATED_CLAUDE_DIR, { recursive: true });
    } catch {
      /* ignore */
    }

    let turnError = null;
    try {
      const stream = query({
        prompt,
        options: {
          model: resolveModelId(s.model),
          systemPrompt: s.systemPrompt || undefined,
          mcpServers: { 'office-host': officeMcp, ...externalMcp },
          // Disable ALL built-in Claude Code tools — this is an Office add-in;
          // the only tools the model may use are the browser-hosted Office ones.
          tools: [],
          allowedTools: [],
          // Auto-allow tool use. Built-in tools are disabled above, so the only
          // tools are the browser-hosted Office ones the user drove via chat.
          permissionMode: 'default',
          canUseTool: async () => ({ behavior: 'allow' }),
          maxTurns: s.maxTurns ?? 50,
          includePartialMessages: true,
          settingSources: [],
          env,
          abortController,
          ...(isFirst ? { sessionId: s.sessionId } : { resume: s.sessionId }),
        },
      });

      for await (const msg of stream) {
        if (abortController.signal.aborted) break;

        if (msg.type === 'stream_event') {
          const ev = msg.event;
          if (ev?.type === 'content_block_delta' && ev.delta?.type === 'text_delta') {
            emitEvent(s.sessionId, {
              type: 'assistant.message_delta',
              data: { deltaContent: ev.delta.text || '' },
            });
          }
        } else if (msg.type === 'assistant') {
          let fullText = '';
          for (const b of msg.message?.content || []) {
            if (b.type === 'text') fullText += b.text || '';
          }
          if (fullText) {
            emitEvent(s.sessionId, { type: 'assistant.message', data: { content: fullText } });
          }
          if (msg.error) turnError = msg.error;
        } else if (msg.type === 'result') {
          if (msg.is_error || msg.subtype !== 'success') {
            turnError = turnError || msg.result || 'turn error';
          }
        }
      }

      if (turnError) {
        emitEvent(s.sessionId, { type: 'session.error', data: { message: turnError } });
      }
      emitEvent(s.sessionId, { type: 'session.idle', data: {} });
    } catch (err) {
      const message = err?.message || String(err);
      console.error('[claude-proxy] query() failed:', message);
      emitEvent(s.sessionId, { type: 'session.error', data: { message } });
      emitEvent(s.sessionId, { type: 'session.idle', data: {} });
    } finally {
      s.abortController = null;
      markHealthy();
    }
  }

  // ── Message router (LSP framing) ───────────────────────────────────────

  let buffer = '';
  ws.on('message', rawData => {
    buffer += typeof rawData === 'string' ? rawData : rawData.toString('utf8');
    while (true) {
      const headerEnd = buffer.indexOf('\r\n\r\n');
      if (headerEnd === -1) break;
      const header = buffer.slice(0, headerEnd);
      const match = header.match(/Content-Length:\s*(\d+)/i);
      if (!match) { buffer = buffer.slice(headerEnd + 4); continue; }
      const contentLength = parseInt(match[1], 10);
      const contentStart = headerEnd + 4;
      const messageEnd = contentStart + contentLength;
      if (buffer.length < messageEnd) break;
      const body = buffer.slice(contentStart, messageEnd);
      buffer = buffer.slice(messageEnd);

      let msg;
      try { msg = JSON.parse(body); } catch { continue; }

      if ('result' in msg || 'error' in msg) {
        const pending = pendingRequests.get(msg.id);
        if (pending) {
          pendingRequests.delete(msg.id);
          if (msg.error) pending.reject(new Error(msg.error.message || 'RPC error'));
          else pending.resolve(msg.result);
        }
        continue;
      }
      void handleMethod(msg).catch(err => {
        if (msg.id != null) sendError(msg.id, -32603, err.message || 'Internal error');
      });
    }
  });

  async function handleMethod(msg) {
    const { id, method, params } = msg;
    switch (method) {
      case 'session.create': {
        const { host, model, sessionId, systemMessage, tools: toolDefs, mcpServers } = params || {};
        const sid = sessionId || randomUUID();
        const systemPrompt =
          typeof systemMessage?.content === 'string' ? systemMessage.content :
          typeof systemMessage === 'string' ? systemMessage : '';
        console.log(
          `[claude-proxy] session.create (host=${host}, model=${model}, sid=${sid}, tools=${(toolDefs || []).length})`,
        );
        sessions.set(sid, {
          sessionId: sid, host, model, systemPrompt,
          toolDefs: toolDefs || [], mcpServers: mcpServers || {},
          started: false, abortController: null,
        });
        currentSessionId = sid;
        markHealthy();
        sendResponse(id, { sessionId: sid, workspacePath: process.cwd() });
        break;
      }
      case 'session.send': {
        const { sessionId, prompt } = params || {};
        const s = sessions.get(sessionId);
        if (!s) { sendError(id, -32602, `Session '${sessionId}' not found`); return; }
        sendResponse(id, { messageId: randomUUID() });
        void runTurn(s, prompt || '');
        break;
      }
      case 'session.abort': {
        const { sessionId } = params || {};
        const s = sessions.get(sessionId);
        if (s?.abortController) { try { s.abortController.abort(); } catch { /* ignore */ } }
        sendResponse(id, {});
        break;
      }
      case 'session.disconnect':
      case 'session.destroy': {
        const { sessionId } = params || {};
        const s = sessions.get(sessionId);
        if (s?.abortController) { try { s.abortController.abort(); } catch { /* ignore */ } }
        sessions.delete(sessionId);
        if (currentSessionId === sessionId) currentSessionId = null;
        sendResponse(id, {});
        break;
      }
      case 'model.switch': {
        const { sessionId, model } = params || {};
        const s = sessions.get(sessionId);
        if (s) s.model = model;
        sendResponse(id, {});
        break;
      }
      case 'models.list': { sendResponse(id, { models: listKnownModels() }); break; }
      case 'agent.list': { sendResponse(id, { agents: [] }); break; }
      case 'agent.select':
      case 'agent.deselect': { sendResponse(id, { agent: null }); break; }
      case 'session.compact': { sendResponse(id, {}); break; }
      case 'session.mode.get': { sendResponse(id, { mode: 'interactive' }); break; }
      case 'session.mode.set': { sendResponse(id, {}); break; }
      case 'session.plan.read': { sendResponse(id, { exists: false, content: null, path: null }); break; }
      case 'session.plan.update':
      case 'session.plan.delete': { sendResponse(id, {}); break; }
      case 'permission.respond':
      case 'permissions.setApproveAll':
      case 'permissions.resetSessionApprovals': { sendResponse(id, {}); break; }
      case 'mcp.initiateOAuth': {
        sendResponse(id, { status: 'error', message: 'MCP OAuth is not supported by the Claude Agent SDK backend.' });
        break;
      }
      default:
        sendError(id, -32601, `Method '${method}' not supported`);
    }
  }

  // ── Cleanup ───────────────────────────────────────────────────────────
  let _cleaned = false;
  async function cleanup() {
    if (_cleaned) return;
    _cleaned = true;
    _activeConnections--;
    for (const pending of pendingRequests.values()) pending.reject(new Error('WebSocket disconnected'));
    pendingRequests.clear();
    for (const s of sessions.values()) {
      if (s.abortController) { try { s.abortController.abort(); } catch { /* ignore */ } }
    }
    sessions.clear();
    currentSessionId = null;
  }
  ws.on('close', () => { console.log('[claude-proxy] WebSocket client disconnected'); void cleanup(); });
  ws.on('error', err => { console.error('[claude-proxy] WebSocket error:', err); void cleanup(); });
  _activeConnections++;
}

// ── Health tracking ───────────────────────────────────────────────────────
let _lastHealthy = 0;
let _activeConnections = 0;
function markHealthy() { _lastHealthy = Date.now(); }

export function checkCopilotHealth() {
  const staleMs = 5 * 60 * 1000;
  const ok = _activeConnections > 0 && Date.now() - _lastHealthy < staleMs;
  return { ok, activeConnections: _activeConnections };
}

// ── Setup ─────────────────────────────────────────────────────────────────
export function setupCopilotProxy(httpsServer) {
  const baseUrl = CLAUDE_SETTINGS_ENV.ANTHROPIC_BASE_URL || process.env.ANTHROPIC_BASE_URL;
  const model = resolveModelId();
  console.log(
    `[claude-proxy] Claude Agent SDK backend — base URL: ${baseUrl || '(default Anthropic)'}, model: ${model}`,
  );
  if (!baseUrl && !process.env.ANTHROPIC_API_KEY && !CLAUDE_SETTINGS_ENV.ANTHROPIC_AUTH_TOKEN) {
    console.warn(
      '[claude-proxy] No ANTHROPIC_API_KEY / ANTHROPIC_AUTH_TOKEN / ANTHROPIC_BASE_URL found. ' +
        'Set them in ~/.claude/settings.json `env` or in the server environment.',
    );
  }

  const wss = new WebSocketServer({ noServer: true });
  const upgradeHandler = (request, socket, head) => {
    const url = new URL(request.url, `https://${request.headers.host}`);
    if (url.pathname === '/api/copilot') {
      if (!isTrustedRequestOrigin(request.headers.origin, request.socket?.remoteAddress)) {
        socket.write('HTTP/1.1 403 Forbidden\r\nConnection: close\r\n\r\n');
        socket.destroy();
        return;
      }
      wss.handleUpgrade(request, socket, head, ws => wss.emit('connection', ws, request));
    }
  };
  httpsServer.on('upgrade', upgradeHandler);
  httpsServer.closeWebSockets = () => {
    wss.clients.forEach(client => client.terminate());
    wss.close();
  };
  wss.on('connection', ws => void handleConnection(ws));
}

// ─── Copilot-CLI-owned helpers (stubs) ────────────────────────────────────
// These are imported by server.mjs and backed by the Copilot CLI in the
// original backend. The Claude backend has no Copilot CLI, so stub them.
export async function ensureOfficeCliPlugins() {
  return { skipped: true, reason: 'Claude Agent SDK backend — no Copilot CLI' };
}
export async function getCliSlashItems() {
  return { items: [] };
}
export async function getCliMcpServers() {
  return { servers: [], error: undefined };
}
