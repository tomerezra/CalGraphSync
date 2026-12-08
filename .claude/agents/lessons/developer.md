# Lessons - developer

Read before every task. The project manager adds a lesson after a task in which QA or the user
found a problem. Newest last. Each lesson: date, what went wrong, the rule that prevents it.

- 2026-10-21 - Internal events were first shown to the units ABOVE the event's unit instead of
  beneath it (`withDescendants(units, [user.unitId])` instead of `[event.unitId]`). Rule: for every
  visibility or permission rule, write a test with a unit above, beneath and in another branch.
- 2026-10-21/22 - The new `internal` field was dropped in requests (EVENT_FIELDS); a new request
  subject (כפילות) slipped past approveAll; a rule for the ancestor twin missed the blocked-dates
  and locked-event paths. Rule: a new field, kind or rule must reach every list, switch and path
  that handles it (forms, requests, import/export, change log, filters, approveAll, requestWarning,
  mayDecide, badges) - grep them all and cover each before reporting done.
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
- 2026-10-22, again 2026-11-02 - calendar.html was older than the last text edits (the second time,
  docs-writer edited client/src/HelpDialog.tsx after my build). Rule: npm run build:sharepoint is
  always the very last command, after every agent's edits; rebuild whenever another agent touched
  client/src, and confirm `find client/src -newer sharepoint/calendar.html` is empty.
- 2026-10-22 - A failed "does today's backup exist?" check overwrote the backup, and deleting old
  backups by the browser clock let one wrong clock delete them all. Rule: treat only a real
  404/410 as missing (on any other failure do nothing); never decide deletions by the local
  clock - keep a count floor and use the server's own times.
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
- 2026-10-22 - "Retry on network error" caught every error after a write, including a corrupt file
  and 4xx/5xx. Rule: retry only the precise error class the user approved; give other failures a
  distinct type so they cannot be mistaken for it.
- 2026-10-22 - Print output left an empty strip and hid events behind "+N נוספים" (dayMaxEvents),
  found only by the designer's PDFs. Rule: for any print/layout feature, generate the real PDF and
  check that nothing on screen is clipped, limited or hidden on paper before reporting done.
- 2026-10-25 - A "no free colour" rule blocked every save (even a rename) once data was over
  capacity, and white text was unreadable on new light shades. Rule: a uniqueness/limit check
  applies only to a NEW choice, never to keeping the current value; when adding colours, check
  text contrast on every one of them.
- 2026-10-25 - Week-column Enter key didn't close its list (mouse did) and a size measured once
  went stale after the text scale changed. Rule: give keyboard and mouse the same outcome, and
  re-measure anything that depends on screen size when that size changes.
- 2026-11-02 - Form state left over from a previous choice (a block ticked on a unit, the blocked-dates notice) stayed after switching the owner to a layer, so the form showed wrong text and the save was refused. Rule: when a field changes what other fields mean (owner unit/layer), reset or hide every dependent state, and walk each switch both ways.
- 2026-11-03 - The "+N" popover heading was single-line with an ellipsis in a ~220px window, so two holidays or a long name were cut off and the second name could not be clicked. Rule: try the longest real content (several items, long names) in the narrowest container before handing over; prefer wrapping over cutting clickable text.
- 2026-11-07 - A box that "grows" a cell kept a full card border/shadow, and a box moved to fit kept the "grown" look. Rule: a floating box meant to read as part of a cell drops the edge it shares with the cell only when it starts exactly there; any shifted box keeps its full border.
- 2026-11-07 - The import treated every recycle-bin record as "in the bin", though the bin view hides records older than 30 days. Rule: when a new check depends on an existing view or rule (the bin, permissions), reuse that same filter (`binSince()`), not the raw data.
- 2026-11-07 - A timer-based watch kept running after logout, and the first fix still missed a background save confirmed during logout's wait. Rule: anything that runs later (timers, watches) must be cancelled on logout, and tested in background mode with logout while the save is still pending.
- 2026-11-07 - The health check reported "settings file missing" on an old single-file (calendar-data.txt) folder. Rule: every new feature that reads files must handle the legacy single-file mode too, with a test.
- 2026-11-08 - A new refusal reused status 409, and the event form treated every 409 on an existing event as an edit conflict, so a move into a damaged מסגרת showed "עודכן בינתיים". Rule: a new refusal gets its own error type, and grep every place that branches on that status code before reusing it.
- 2026-11-08 - Restoring a copy marked partial would have emptied the branch it lacked. Rule: any restore/import from a partial source leaves untouched what the source does not hold.
- 2026-11-08 - A sign-in-page check flagged valid JSON after a redirect and turned a damaged file into a whole-site failure. Rule: a detection signal must never reject valid content, and must not widen how much of the site a single bad file can stop.
- 2026-11-08 - A log line written by the developer (short path) presented the brief's paraphrase without marking it, missed the locked-event confirm, claimed a disabled state the button never has, and listed restore as a delete button. Rule: in docs/next-steps.md follow the template in .claude/agents/docs-writer.md, quote only the user's marked words, and state only what the code does.
- 2026-11-09 - A new range chooser left a "מי ביצע" choice set after its person dropped out of the shorter range (empty list, no matching option). Rule: when one control narrows a list, re-check every filter whose options come from that list.
- 2026-11-10 - Moving TransferTab's state into new components also dropped `useEffect(loadBackups, ...)`, so an admin's backups and diagnostics never loaded when the tab opened. Rule: when cutting a component apart, list every hook and effect of the old one and check each still exists after the cut; guard a load-on-open with a test.
- 2026-11-10 - Removing one obsolete test by slicing to the file's last "});" also deleted an unrelated describe block after it (2 tests). Rule: when removing a test, cut exactly that test's own range, and compare each changed test file's test count with HEAD before reporting.
- 2026-11-22 - Package 1: the radio row was built from the brief's words only (no grey names after
  each choice, hint in another order, the "מקרא" button without its icon); the designer fixed it
  from the canvas. Rule: when an approved canvas exists, read it (Artifact tool, action read)
  before building, and match its labels, order and icons.
- 2026-11-22 - Colors: A "reset to inherited" action must mean the visible inherited value even when a deeper rule (e.g. a higher editor's choice) would otherwise show; deleting the entry is not enough - store an explicit marker and test both orders.
- 2026-11-23 - Package 3: a wording test searched for an old phrase line by line and missed one split
  over two JSX lines (found by QA). Rule: tests that look for phrases in source collapse all whitespace first.
- 2026-11-25 - Package 4 week view: switching FullCalendar views reused the month's fetched events, so
  fetch-time drawing (edges vs full bar, week column, day numbers) was wrong until a reload (found by
  the designer). Rule: decide anything view-dependent at render time from props, never at fetch time or
  from the `view.type` FullCalendar passes; check view switches with a slow network.
- 2026-11-25 - Hebrew agreement: a collective noun ("הקבוצה") takes a singular verb ("תוכל"); counted
  wording must name every kind counted (layer events are not מסגרות). Found by QA.
- 2026-11-30 - (occupancy pkg 1) A safety copy and warning existed on the admin's direct delete but not
  on the request-approval path; two helpers disagreed on "running" (start < today vs <= today). Rule:
  every side effect of an action must cover all paths to it (direct, request, "אישור הכל"), and one
  date rule lives in one helper used everywhere. Found by docs-writer and QA.
- 2026-11-30 - (occupancy pkg 2) A guest-visible list carried real event ids, and an open by-id route
  then leaked the hidden event. Rule: anything shown to people who can't see the source record carries
  only the fields they may see - never its id. Also: the server must refuse exactly what the screen
  blocks (inactive space), and every delete is version-checked like an update. Found by QA.
- 2026-11-30 - (occupancy pkg 3) A shared text helper (quotedSpace) was adopted in template strings but
  JSX texts and older messages still hand-quoted names. Rule: when a helper becomes the rule, grep all
  forms (template literals, JSX text, fixed "…" quotes) and add a guard test. Found by docs-writer/QA.
- 2026-12-01 - (occupancy red row) A new row-state CSS rule lost to the draft's more specific label rule,
  and a bubble was anchored on a stay's full dates (arrow off-screen for stays into next year). Rule: grep
  the selectors that already style the same element in every view (draft/approved/inactive) and match their
  weight; anchor bubbles on the part of a bar drawn in the visible range.
- 2026-12-07 - (default on fresh opening) A "pending, apply once data loads" state was cleared on sign-in
  but not on sign-out, so a former user's default could reach the visitor's screen. Rule: any per-user
  pending state is cleared on every identity change (sign-in AND sign-out), before the first await.
- 2026-12-08 - (data safety) Damaged/unreadable file errors extend StorageError, so a catch on StorageError
  also showed "אין חיבור ל-SharePoint" for a damaged file. Rule: when branching on an error base class,
  check its subclasses first and handle "folder reached, file bad" separately from "folder not reached".
