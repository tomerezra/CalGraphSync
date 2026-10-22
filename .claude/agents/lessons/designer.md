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
- 2026-10-22 - A notice with a button and an extra line became narrow columns at 390px. Rule:
  check every notice that gained a button at phone width.
