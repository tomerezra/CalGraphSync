# Lessons - developer

Read before every task. The project manager adds a lesson after a task in which QA or the user
found a problem. Newest last. Each lesson: date, what went wrong, the rule that prevents it.

- 2026-10-21 - Internal events were first shown to the units ABOVE the event's unit instead of
  beneath it (`withDescendants(units, [user.unitId])` instead of `[event.unitId]`). Rule: for every
  visibility or permission rule, write a test with a unit above, beneath and in another branch.
- 2026-10-21 - The new `internal` field was dropped in requests (EVENT_FIELDS did not list it), so
  an approved request lost it. Rule: a new field must flow through forms, requests, import/export,
  the change log and filters - grep every list of event fields.
- 2026-10-21 - The admin bulk-delete fetched events without `internal=1`, so it missed internal
  events. Rule: admin tools that act on "all events" must ask for everything, past any view filter.
- 2026-10-21 - Full-name uniqueness compared trimmed names only. Rule: when the user says
  "regardless of spaces", also collapse repeated spaces inside.
- 2026-10-21 - Adding a column in the middle of the audit sheet shifted old column positions and
  broke a test. Rule: add new sheet columns last, with a `whenBlank` default.
- 2026-10-21 - The file version reads through a short cache, so a test that reuses a visitor sees
  old data. Rule: in tests, use `visitor.reopen()` to read fresh as the same logged-in user.
- 2026-10-21 - A new comment said the version shows in the "page header", but Brand is in the
  footer and the help window. Rule: before a comment names a place on screen, grep where the
  component is rendered.
- 2026-10-22 - Events deleted with their unit/layer went to the recycle bin, but a re-created unit
  gets a new id, so they could never be restored. Rule: before promising "restore", check that
  everything the record points to (unit, layer, category) can really come back with the same id.
- 2026-10-22 - Records of an event whose unit was deleted landed in a new
  calendar-events-<deleted id>.txt that nobody saves again. Rule: when a file is chosen by unit,
  handle a unit that no longer exists.
- 2026-10-22 - Backup restore kept units with users in them, and login/holidays dialogs were left
  out of "all forms" - both without asking. Rule: anything beyond the approved wording goes to the
  PM as a question before it is built.
- 2026-10-22 - "פתיחה מחדש" reopened the form for whoever was logged in. Rule: data typed by one
  user must never be saved under another user's name; check the acting user on every replay.
- 2026-10-22 - calendar.html was older than the last text edits. Rule: npm run build:sharepoint
  is always the very last command, after every agent's edits.
- 2026-10-22 - A failed "does today's backup exist?" check was read as "missing" and overwrote
  the backup. Rule: treat only a real 404/410 as missing; on any other failure do nothing.
- 2026-10-22 - Deleting old backups by the date in the name against the browser clock let one
  wrong clock delete every backup. Rule: never decide deletions by the local clock; keep a count
  floor and use the server's own times.
- 2026-10-22 - The approval log entry stored "approver (אישור בקשה של asker)" as the user, which
  broke own-change checks and filters. Rule: keep who-did-it a plain username; extra context goes
  in separate fields.
- 2026-10-22 - A value kept in localStorage was read once per tab and written back stale. Rule:
  re-read shared browser storage before writing, and never move a marker backwards.
- 2026-10-22 - A full test run had one unexplained failure and only the tail of the output was
  kept, so the test name was lost and it could not be traced. Rule: when any test fails, save the
  failing test's name and message before re-running.
- 2026-10-22 - A reported finding said a retry would create duplicates; tracing it showed a false
  error instead (validation caught the copy), while a sibling function really duplicated. Rule:
  trace a suspected bug to its actual outcome, and check sibling functions with the same pattern,
  before reporting it.
- 2026-10-22 - A new request subject (כפילות) was added, but approveAll's "leave it" check only
  knew the older subjects, so "אשר הכל" approved it. Rule: when adding a kind/subject, grep every
  switch/filter over that field (approveAll, requestWarning, mayDecide, badges) and cover each.
- 2026-10-22 - "Retry on network error" caught every error after a write, including a corrupt file
  and 4xx/5xx. Rule: retry only the precise error class the user approved; give other failures a
  distinct type so they cannot be mistaken for it.
- 2026-10-22 - A rule for one path (ancestor twin) was not applied to the side paths that reach
  the same outcome (blocked-dates and locked-event requests). Rule: list every path to the outcome
  and apply the rule to each, before reporting done.
- 2026-10-22 - Print output left an empty strip and hid events behind "+N נוספים" (dayMaxEvents),
  found only by the designer's PDFs. Rule: for any print/layout feature, generate the real PDF and
  check that nothing on screen is clipped, limited or hidden on paper before reporting done.
