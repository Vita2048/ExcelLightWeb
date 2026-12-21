import { spawnSync } from 'node:child_process';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const playwrightCli = require.resolve('@playwright/test/cli');
const extraArgs = process.argv.slice(2);

function run(args) {
  const result = spawnSync(process.execPath, [playwrightCli, 'test', ...args], { stdio: 'inherit' });
  if (result.error) throw result.error;
  return result.status ?? 1;
}

const mainStatus = run([
  '--grep-invert',
  'typing and selection stay responsive|scrolling the visible window sustains animation frames',
  ...extraArgs,
]);
if (mainStatus !== 0) process.exit(mainStatus);

const perfStatus = run(['tests/e2e/performance.spec.ts', '--workers=1', ...extraArgs]);
process.exit(perfStatus);
