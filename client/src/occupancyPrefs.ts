// SharePoint version, "תעסוקה": the two choices the occupancy graph keeps in this browser, per user
// ("הצגת חגים" and "רגיל | פו״ש"). A convenience of this browser only.

/** "הצגת חגים" is on unless this user turned it off in this browser. */
export const holidaysKey = (userId: string | undefined) => `occupancy-holidays:${userId ?? 'guest'}`;
export function readShowHolidays(userId: string | undefined) {
  try {
    return localStorage.getItem(holidaysKey(userId)) !== '0';
  } catch {
    return true;
  }
}

/** "רגיל | פו״ש": "רגיל" unless this user chose "פו״ש" in this browser (kept as "הצגת חגים" is). */
export const poshKey = (userId: string | undefined) => `occupancy-posh:${userId ?? 'guest'}`;
export function readPosh(userId: string | undefined) {
  try {
    return localStorage.getItem(poshKey(userId)) === '1';
  } catch {
    return false;
  }
}
