// Creates a system administrator from the command line: npm run create-admin
// Needed once on a new installation; after that, users are managed in the site.
// Stop the server first - it only reads the workbook when it starts.
import readline from 'node:readline/promises';
import { loadConfig } from '../server/config.js';
import { ExcelStore } from '../server/store/excelStore.js';
import { ADMIN, createUser } from '../server/users.js';

const rl = readline.createInterface({ input: process.stdin, output: process.stdout });

const lines = rl[Symbol.asyncIterator]();
const echo = rl._writeToOutput;

async function ask(question, { hidden = false } = {}) {
  process.stdout.write(question);
  // Typed characters are echoed through this hook; silence it for passwords.
  if (hidden) rl._writeToOutput = () => {};
  try {
    const { value, done } = await lines.next();
    if (done) throw new Error('הקלט הסתיים');
    return value;
  } finally {
    rl._writeToOutput = echo;
    if (hidden) process.stdout.write('\n');
  }
}

try {
  const store = await new ExcelStore(loadConfig()).init();
  const username = await ask('שם משתמש: ');
  const fullName = await ask('שם מלא: ');
  const password = await ask('סיסמה (לא תוצג): ', { hidden: true });
  if ((await ask('סיסמה שוב: ', { hidden: true })) !== password) throw new Error('הסיסמאות אינן זהות');

  const user = await createUser(store, { username, fullName, password, role: ADMIN });
  console.log(`מנהל המערכת "${user.username}" נוצר בקובץ ${store.file}`);
} catch (error) {
  console.error(`שגיאה: ${error.message}`);
  process.exitCode = 1;
} finally {
  rl.close();
}
