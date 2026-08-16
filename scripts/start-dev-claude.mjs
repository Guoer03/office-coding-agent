// One-command dev launch with the Claude Agent SDK backend:
// sets OFFICE_AGENT_BACKEND=claude, then runs start-dev-desktop.mjs (which
// starts the server [inheriting this env] and sideloads the add-in into Excel).
// Usage: npm run start:dev:claude   (also :ppt / :word / :outlook via --app)
import { spawn } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = path.resolve(__dirname, '..');
process.env.OFFICE_AGENT_BACKEND = 'claude';

const args = process.argv.slice(2);
const child = spawn('node', ['scripts/start-dev-desktop.mjs', ...args], {
  cwd: PROJECT_ROOT,
  stdio: 'inherit',
  env: process.env,
  shell: true,
});
child.on('exit', code => process.exit(code ?? 1));
