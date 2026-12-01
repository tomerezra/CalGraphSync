// Finds Playwright and starts the browser for the recording scripts.
// Playwright is not a project dependency; it is looked up, in order:
//   1. PLAYWRIGHT_DIR (a node_modules folder that holds playwright), if set;
//   2. the normal lookup from this folder (e.g. `npm i --no-save playwright` in the repo);
//   3. the global npm folder (`npm i -g playwright`);
//   4. /opt/node-tools/node_modules (the cloud sessions' tools folder).
// The browser: CHROME_PATH if set, otherwise Playwright's own Chromium
// (`npx playwright install chromium`), otherwise the installed Google Chrome.
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { execSync } from 'node:child_process';

function loadPlaywright() {
  const roots = [];
  if (process.env.PLAYWRIGHT_DIR) roots.push(path.resolve(process.env.PLAYWRIGHT_DIR) + '/');
  roots.push(import.meta.url);
  try { roots.push(execSync('npm root -g', { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] }).trim() + '/'); } catch { /* no npm */ }
  roots.push('/opt/node-tools/node_modules/');
  for (const root of roots) {
    try { return createRequire(root)('playwright'); } catch { /* try the next one */ }
  }
  throw new Error('Playwright not found - see tools/video/README.md (requirements)');
}

export const { chromium } = loadPlaywright();

/** Starts Chromium/Chrome (headless). */
export async function launch() {
  const exe = process.env.CHROME_PATH;
  if (exe) {
    if (!fs.existsSync(exe)) throw new Error(`CHROME_PATH does not exist: ${exe}`);
    return chromium.launch({ executablePath: exe });
  }
  try {
    return await chromium.launch();
  } catch (e) {
    try { return await chromium.launch({ channel: 'chrome' }); } catch { throw e; }
  }
}
