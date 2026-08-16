# Backend migration: GitHub Copilot SDK → Claude Agent SDK (decoupled)

Add an alternative AI backend (Anthropic **Claude Agent SDK**) alongside the
original GitHub Copilot SDK backend, selected by env var. **The original
upstream files are essentially untouched**, so pulling upstream updates stays
conflict-free.

## What changed vs upstream

| File | Change | Conflict risk on `git pull` |
|---|---|---|
| `src/copilotProxy.mjs` | **none** — byte-identical to upstream | none |
| `src/server.mjs` | only the import block (4 lines → one import from `./proxyBackend.mjs`); names unchanged so all call sites are untouched | trivial (one block) |
| `package.json` | +1 dep (`@anthropic-ai/claude-agent-sdk`), +1 script (`dev:claude`) | low, additive |
| `package-lock.json` | deps | auto-resolved |

**New files (never conflict — they don't exist upstream):**

- `src/claudeProxy.mjs` — the Claude Agent SDK backend. Exposes the SAME names
  `server.mjs` imports (`setupCopilotProxy`, `checkCopilotHealth`) plus stubs
  for the three Copilot-CLI-owned helpers.
- `src/proxyBackend.mjs` — env-switch adapter. Re-exports copilot or claude
  under identical names. Default (no env) = original Copilot backend.
- `scripts/dev-claude.mjs` — launcher that sets `OFFICE_AGENT_BACKEND=claude`
  and starts the server (cross-platform, no `cross-env` needed).
- `e2e-claude-proxy.mjs` — end-to-end round-trip test.
- `CLAUDE_BACKEND_MIGRATION.md` — this file.

## How it works

```
Task Pane (React) ──WS+JSON-RPC──▶ proxyBackend.mjs ──▶ {copilotProxy | claudeProxy}
                                        (env switch)            │
                                                          (claude) query() → Anthropic API
```

- The browser-facing JSON-RPC over WebSocket (LSP Content-Length framing)
  protocol and `SessionEvent` shapes are identical in both backends →
  `src/lib/websocket-client.ts` and `src/hooks/useOfficeChat.ts` are unchanged.
- Tools still execute in the browser (`Excel.run` etc.); the proxy's tool
  handlers forward each `tool.call` back to the browser and convert the result.
- `@github/copilot-sdk` is kept (type-only on the frontend; runtime for the
  copilot backend), so `npm run typecheck` stays green.

## Run

```bash
# Original Copilot backend (unchanged behavior):
npm run dev

# Claude Agent SDK backend (reuses your ~/.claude env — dashscope + glm-5.2):
npm run dev:claude
# or: OFFICE_AGENT_BACKEND=claude npm run dev
```

The Claude backend reads `ANTHROPIC_BASE_URL` / `ANTHROPIC_AUTH_TOKEN` /
`ANTHROPIC_MODEL` from `~/.claude/settings.json` `env`. It isolates its session
storage under `~/.office-coding-agent/claude` (won't pollute your `~/.claude`).

## Verified

- `npm run typecheck` ✅ (copilot-sdk kept; frontend untouched)
- `node e2e-claude-proxy.mjs` ✅ — `session.create`→`session.send`→ model calls
  the `echo` tool → `tool.call` round-trip → normalized
  `tool.execution_start/complete` + `assistant.message` + `session.idle`.
- Standalone `query()` against dashscope `/apps/anthropic` + `glm-5.2` ✅
  (returned "PONG", streamed, `subtype=success`).

## First-run caveat (environment, not migration)

`npm run dev` / `dev:claude` call `office-addin-dev-certs` to trust the local
HTTPS CA cert, which needs an elevated shell the first time. Run once in an
admin PowerShell: `npm run register:win`. This is the standard Office Add-in
step, unrelated to the backend swap.

## v1 stubs (Claude backend)

- Agents picker: none (CLI-plugin agents dropped; system prompt covers host behavior).
- Plan-mode UI, MCP OAuth, interactive permission prompts: stubbed/auto-allowed.
- External MCP servers configured via Claude CLI settings still pass through.

## Revert

`git checkout main -- src/server.mjs package.json package-lock.json` restores
fully upstream behavior. The new files are inert without the import change.
