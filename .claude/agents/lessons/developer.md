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
