// Sample content for trying the site out: a small organisation and events around the current
// month. Used by the local demo (npm run seed:demo) and by a trial deployment (DEMO_DATA=1).
import { ADMIN, createUser, EDITOR } from './users.js';

/** Adds the sample units and events. The workbook should have no events yet. */
export async function seedDemoData(store) {
  const now = new Date();
  const day = (offsetMonths, dayOfMonth) => {
    const date = new Date(Date.UTC(now.getFullYear(), now.getMonth() + offsetMonths, dayOfMonth));
    return date.toISOString().slice(0, 10);
  };

  const units = [
    { id: 'U-OPS', name: 'אגף מבצעים', parentId: 'U-ROOT', color: '#cf222e', order: 1 },
    { id: 'U-OPS-N', name: 'מרחב צפון', parentId: 'U-OPS', color: '#e16f24', order: 1 },
    { id: 'U-OPS-S', name: 'מרחב דרום', parentId: 'U-OPS', color: '#bf8700', order: 2 },
    { id: 'U-HR', name: 'אגף משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e', order: 2 },
    { id: 'U-HR-TR', name: 'מדור הדרכה', parentId: 'U-HR', color: '#1b7c83', order: 1 },
    { id: 'U-TECH', name: 'אגף טכנולוגיה', parentId: 'U-ROOT', color: '#8250df', order: 3 },
  ];

  // [title, start, end, unit, category, extra fields]
  const events = [
    ['כנס מנהלים שנתי', day(0, 6), day(0, 8), 'U-ROOT', 'C-EVENT', { status: 'מאושר', location: 'אולם מרכזי' }],
    ['תרגיל מרחבי', day(0, 10), day(0, 19), 'U-OPS-N', 'C-EVENT', { description: 'תרגיל שנמשך על פני שני שבועות.' }],
    ['קורס מנהלים זוטרים', day(0, 27), day(1, 4), 'U-HR-TR', 'C-TRAINING', { status: 'מאושר' }],
    ['ישיבת מטה שבועית', day(0, 14), day(0, 14), 'U-ROOT', 'C-MEETING', { startTime: '09:00', endTime: '10:30' }],
    ['הדרכת בטיחות', day(0, 14), day(0, 14), 'U-HR-TR', 'C-TRAINING', { startTime: '11:00', endTime: '13:00' }],
    ['ביקורת ציוד', day(0, 14), day(0, 15), 'U-OPS-S', 'C-EVENT', {}],
    ['עדכון גרסה למערכות', day(0, 14), day(0, 14), 'U-TECH', 'C-EVENT', { startTime: '22:00' }],
    ['סיור מפקדים', day(0, 14), day(0, 14), 'U-OPS', 'C-EVENT', {}],
    ['יום גיבוש', day(0, 22), day(0, 22), 'U-HR', 'C-EVENT', { status: 'בוטל' }],
    ['סיכום רבעון', day(0, 2), day(0, 2), 'U-ROOT', 'C-MEETING', { status: 'בוצע', startTime: '14:00', endTime: '16:00' }],
    ['הסבת שרתים', day(-1, 28), day(0, 1), 'U-TECH', 'C-EVENT', { status: 'בוצע' }],
    ['סדנת תכנון שנתי', day(1, 10), day(1, 12), 'U-ROOT', 'C-TRAINING', {}],
  ];

  await store.mutate((tables) => {
    tables.units.push(...units);
    // Dated a month back, so only changes made while trying the site out show up as recent.
    const stamp = new Date(Date.now() - 30 * 24 * 60 * 60 * 1000).toISOString();
    events.forEach(([title, startDate, endDate, unitId, categoryId, extra], index) => {
      tables.events.push({
        id: `E-DEMO-${index + 1}`,
        title, startDate, endDate, unitId, categoryId,
        startTime: '', endTime: '', location: '', description: '', status: 'מתוכנן',
        showInGraph: startDate !== endDate,
        ...extra,
        createdBy: 'מערכת', createdAt: stamp, updatedBy: 'מערכת', updatedAt: stamp, version: 1,
      });
    });
  });
  return { units: units.length, events: events.length };
}

/** The sample editors, one per branch of the sample organisation. */
export const DEMO_EDITORS = [
  { username: 'ops', fullName: 'עורך אגף מבצעים', role: EDITOR, unitId: 'U-OPS' },
  { username: 'hr-editor', fullName: 'עורכת משאבי אנוש', role: EDITOR, unitId: 'U-HR' },
];

/**
 * First-run setup from environment variables, for hosts where no command can be run by hand.
 *   ADMIN_USERNAME + ADMIN_PASSWORD  create the first administrator when there are no users
 *   DEMO_DATA=1                      fill an empty workbook with the sample content; with an
 *                                    administrator defined, the sample editors get the same password
 * Returns true when the site is running as a trial with sample content.
 */
export async function setUpFromEnvironment(store, env = process.env) {
  const demo = env.DEMO_DATA === '1';
  if (demo && store.table('events').length === 0) {
    const added = await seedDemoData(store);
    console.log(`נוספו נתוני הדגמה: ${added.units} מסגרות ו-${added.events} מופעים`);
  }
  if (env.ADMIN_USERNAME && env.ADMIN_PASSWORD && store.table('users').length === 0) {
    const admin = { username: env.ADMIN_USERNAME, fullName: env.ADMIN_NAME || 'מנהל מערכת', role: ADMIN };
    for (const user of [admin, ...(demo ? DEMO_EDITORS : [])]) {
      await createUser(store, { ...user, password: env.ADMIN_PASSWORD });
    }
    console.log(`נוצר מנהל המערכת "${env.ADMIN_USERNAME}"`);
  }
  return demo;
}
