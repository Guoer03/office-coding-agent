// Start the dev server with the Claude Agent SDK backend (instead of the
// default Copilot SDK backend). Equivalent to `npm run dev` but sets
// OFFICE_AGENT_BACKEND=claude so proxyBackend.mjs picks claudeProxy.mjs.
import { spawn } from 'node:child_process';
process.env.OFFICE_AGENT_BACKEND = 'claude';
const child = spawn('node', ['--import', './scripts/esm-resolve.mjs', 'src/server.mjs'], {
  stdio: 'inherit',
  env: process.env,
  shell: true,
});
child.on('exit', code => process.exit(code ?? 1));
