import fs from 'node:fs';
import { createApp } from './app.js';
import { loadConfig, loadSessionSecret } from './config.js';
import { ExcelStore } from './store/excelStore.js';

const config = loadConfig();
const store = await new ExcelStore(config).init();

const staticDir = fs.existsSync(config.staticDir) ? config.staticDir : undefined;
if (!staticDir) console.warn('האתר עדיין לא נבנה (npm run build) – רק ה-API זמין.');

if (store.table('users').length === 0) {
  console.warn('אין עדיין משתמשים. ליצירת מנהל מערכת ראשון: npm run create-admin');
}

const sessionSecret = loadSessionSecret(config);
createApp(store, { sessionSecret, staticDir }).listen(config.port, () => {
  console.log(`השרת פועל: http://localhost:${config.port}`);
  console.log(`קובץ הנתונים: ${config.file}`);
});
