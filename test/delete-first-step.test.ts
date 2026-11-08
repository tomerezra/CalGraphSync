// The first-step "מחיקה" in the event details card (it only opens the confirm) is a light danger
// button: red text and edge on the usual button background, a very light red on hover and a red
// focus ring. The filled red `button.danger` stays for the confirm "כן, למחוק" (user, 8.11).
// Only the shared CSS and the card's source are checked here (SharePoint version).
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { test } from 'node:test';

const css = fs.readFileSync(new URL('../client/src/styles.css', import.meta.url), 'utf8');
const card = fs.readFileSync(new URL('../client/src/EventDetails.tsx', import.meta.url), 'utf8');
/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(selector: string) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)\\s*${escaped}\\s*\\{([^}]*)\\}`));
  assert.ok(match, `missing rule ${selector}`);
  return match[1];
}

test('button.danger-outline: same red as button.danger, no fill of its own', () => {
  const red = rule('button.danger').match(/background:\s*(#[0-9a-f]+)/i)?.[1];
  assert.ok(red);
  const outline = rule('button.danger-outline');
  assert.match(outline, new RegExp(`border-color:\\s*${red}`));
  assert.match(outline, new RegExp(`color:\\s*${red}`));
  assert.doesNotMatch(outline, /background/);
  assert.match(rule('button.danger-outline:hover:not(:disabled)'), /background:\s*#fff0f0/);
  assert.match(rule('button.danger-outline:focus-visible'), new RegExp(`outline:\\s*2px solid ${red}`));
  // Disabled follows the shared button rule (no own disabled rule overrides it).
  assert.doesNotMatch(css, /button\.danger-outline:disabled/);
});

test('the card\'s first-step "מחיקה" uses danger-outline; the confirm keeps the filled danger', () => {
  assert.match(card, /<button type="button" className="danger-outline" onClick=\{\(\) => setConfirming\(true\)\}>מחיקה<\/button>/);
  assert.match(card, /className="danger" onClick=\{\(\) => remove\(event\.id\)\}>\s*כן, למחוק/);
  assert.equal(card.match(/danger-outline/g)?.length, 1);
});
