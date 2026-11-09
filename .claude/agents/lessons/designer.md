# Lessons - designer

Read before every task. The project manager adds a lesson after a task in which QA or the user
found a problem. Newest last.

- 2026-10-15 - A generic `.form input` rule stretched radio buttons to full width. Rule: when a
  style targets inputs, exclude checkboxes and radios, and look at every dialog that has them.
- 2026-10-15 - The user liked the rounded dark CalGraphSync badge and asked for it in the guide as
  well. Rule: reuse an element the user approved rather than inventing a second style.
- 2026-10-14 - Marks drawn with ::before/::after collided with FullCalendar. Rule: draw event marks
  in `eventContent`, to the right of the title.
- Browser checks: the trial environment's logins are off limits. Build a temporary environment and
  create its administrator with a password generated inside the page.
- 2026-10-22 - "שוחזר" had no colour, logout gave no feedback while waiting, and the single-delete
  confirm didn't mention the bin. Rule: a new action/state needs its colour, a busy state and the
  same wording in every place that does the same thing.
- 2026-10-22 - Approval entries showed usernames; filters and notices wrapped badly. Rule: when a
  package changes names or labels, check every list that shows them, and every notice that gained a button. The site is desktop-only
  (Chrome): check every screen you open at 1024-1440, keep a dialog's controls on one row (widen
  the dialog before letting a toolbar wrap), and skip phone-width work.
- 2026-10-22 - Reused scratchpad folder names ("new", "head") that other agents had made and
  deleted them. Rule: use a fresh, uniquely named scratchpad folder (e.g. designer-<task>) and
  never delete folders you did not create.
- 2026-11-09 - Making the year view fill the window (flex, height:100%) collapsed it to nothing in the browser's own print. Rule: after any layout change that sets heights/flex/overflow, check print media too and add overrides in the @media print block.
