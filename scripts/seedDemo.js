// Fills an empty workbook with sample units, events and users, for trying the site out locally.
// Run with: npm run seed:demo
import { loadConfig } from '../server/config.js';
import { DEMO_EDITORS, seedDemoData } from '../server/demo.js';
import { ExcelStore } from '../server/store/excelStore.js';
import { ADMIN, createUser } from '../server/users.js';

// Demo accounts only - this password is public, never use it on a real installation.
const DEMO_PASSWORD = 'demo-1234';
const users = [{ username: 'admin', fullName: 'מנהל הדגמה', role: ADMIN }, ...DEMO_EDITORS];

const store = await new ExcelStore(loadConfig()).init();
if (store.table('events').length > 0) {
  console.error(`הקובץ ${store.file} כבר מכיל מופעים – לא בוצע שינוי.`);
  process.exit(1);
}

const added = await seedDemoData(store);
for (const user of users) await createUser(store, { ...user, password: DEMO_PASSWORD });

console.log(`נוספו ${added.units} יחידות ו-${added.events} מופעים לקובץ ${store.file}`);
console.log(`משתמשי הדגמה: ${users.map((u) => u.username).join(', ')} (הסיסמה מופיעה ב-scripts/seedDemo.js)`);
