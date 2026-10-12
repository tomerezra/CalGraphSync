import fs from 'node:fs';
import { createApp } from './app.js';
import { loadConfig, loadSessionSecret } from './config.js';
import { createSharePointFolder, restoreFromSharePointFolder } from './sharepoint.js';
import { setUpFromEnvironment } from './demo.js';
import { ExcelStore } from './store/excelStore.js';

const config = loadConfig();

// The SharePoint folder: start from it on a machine with no data yet, then keep it up to date.
let sharePoint = null;
if (config.sharePointDir) {
  const location = { folder: config.sharePointDir, file: config.file, backupDir: config.backupDir };
  await fs.promises.mkdir(config.backupDir, { recursive: true });
  if (await restoreFromSharePointFolder(location)) {
    console.log(`הנתונים נטענו מתיקיית SharePoint: ${config.sharePointDir}`);
  }
  sharePoint = createSharePointFolder(location);
}

const store = await new ExcelStore({ ...config, onSaved: () => sharePoint?.schedule() }).init();
sharePoint?.schedule(0);

const staticDir = fs.existsSync(config.staticDir) ? config.staticDir : undefined;
if (!staticDir) console.warn('האתר עדיין לא נבנה (npm run build) – רק ה-API זמין.');

const demo = await setUpFromEnvironment(store);

if (store.table('users').length === 0) {
  console.warn('אין עדיין משתמשים. ליצירת מנהל מערכת ראשון: npm run create-admin');
}

const sessionSecret = loadSessionSecret(config);
const app = createApp(store, {
  sessionSecret,
  staticDir,
  trustProxy: config.trustProxy,
  embedOrigins: config.embedOrigins,
  sharePoint,
  demo,
});
const server = app.listen(config.port, config.host, () => {
  console.log(`השרת פועל: http://${config.host ?? 'localhost'}:${config.port}`);
  console.log(`קובץ הנתונים: ${config.file}`);
  if (config.sharePointDir) console.log(`תיקיית SharePoint: ${config.sharePointDir}`);
  if (config.embedOrigins.length) console.log(`מותר להציג בתוך: ${config.embedOrigins.join(', ')}`);
});

// On a stop request: take no new requests, finish writing what was accepted, then exit.
for (const signal of ['SIGINT', 'SIGTERM']) {
  process.once(signal, async () => {
    console.log('השרת נעצר…');
    server.close();
    server.closeIdleConnections();
    await store.flush();
    await sharePoint?.flush();
    process.exit(0);
  });
}
