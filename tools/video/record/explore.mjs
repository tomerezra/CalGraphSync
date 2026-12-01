// Ad-hoc exploration helper: opens the temp site as the editor and runs steps given in a JS file.
//   node record/explore.mjs steps.js out-prefix
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { launch } from './browser.mjs';
const here = path.dirname(fileURLToPath(import.meta.url));
const env = JSON.parse(fs.readFileSync(path.join(here, '../build/env.json'), 'utf8'));
const browser = await launch();
const page = await browser.newPage({ viewport: { width: 1280, height: 800 }, locale: 'he-IL', timezoneId: 'Asia/Jerusalem' });
await page.clock.install({ time: new Date(`${env.year}-01-12T09:00:00+02:00`) });
await page.clock.resume();
page.on('pageerror', (e) => console.log('PAGEERROR', e.message));
await page.goto(`${env.folderUrl}/calendar.html`);
await page.waitForTimeout(1500);
const shot = async (name) => page.screenshot({ path: path.join(here, '../build', `${process.argv[3] ?? 'x'}-${name}.png`) });
const steps = (await import(path.resolve(process.argv[2]))).default;
try { await steps({ page, env, shot }); } catch (e) { console.log('ERR', e.message); await shot('error'); }
await browser.close();
