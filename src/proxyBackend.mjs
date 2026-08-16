/**
 * proxyBackend.mjs — selects the AI backend by environment, re-exporting under
 * the exact names server.mjs already imports so server.mjs only differs by its
 * import specifier (one line). Default (no env) = the original GitHub Copilot
 * SDK backend, byte-for-byte the upstream behavior.
 *
 * Set OFFICE_AGENT_BACKEND=claude to use the Claude Agent SDK backend
 * (src/claudeProxy.mjs), which reuses the user's Claude Code env
 * (ANTHROPIC_BASE_URL + ANTHROPIC_AUTH_TOKEN, e.g. dashscope + glm-5.2).
 *
 * Both backends expose the same JSON-RPC/WS protocol and SessionEvent shapes,
 * so the frontend never changes. Only the selected backend is *used*; the
 * other module is merely imported (no SDK subprocess is spawned).
 */

import {
  setupCopilotProxy as cpSetup,
  checkCopilotHealth as cpHealth,
  ensureOfficeCliPlugins as cpPlugins,
  getCliSlashItems as cpSlash,
  getCliMcpServers as cpMcp,
} from './claudeProxy.mjs';
import {
  setupCopilotProxy as opSetup,
  checkCopilotHealth as opHealth,
} from './copilotProxy.mjs';
import { ensureOfficeCliPlugins as opPlugins } from './plugins/cliPluginBootstrap.mjs';
import { getCliSlashItems as opSlash } from './plugins/cliSlashItems.mjs';
import { getCliMcpServers as opMcp } from './plugins/cliMcpServers.mjs';

const useClaude = process.env.OFFICE_AGENT_BACKEND === 'claude';

export const setupCopilotProxy = useClaude ? cpSetup : opSetup;
export const checkCopilotHealth = useClaude ? cpHealth : opHealth;
export const ensureOfficeCliPlugins = useClaude ? cpPlugins : opPlugins;
export const getCliSlashItems = useClaude ? cpSlash : opSlash;
export const getCliMcpServers = useClaude ? cpMcp : opMcp;
