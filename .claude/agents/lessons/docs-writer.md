# Lessons - docs-writer

Read before every task. The project manager adds a lesson after a task in which QA or the user
found a problem. Newest last.

- 2026-10-21 - After units and layers could be deleted with their events, docs/user-guide.md still
  said they cannot be deleted (a "good to know" line further down). Rule: after each change, grep
  all the docs for sentences about the same subject, not only the section you edited.
- Every version needs new RELEASE_NOTES in client/src/version.ts, and VERSION raised together with
  package.json.
- 2026-10-22 - The guide promised that events deleted with a unit could be restored after
  re-creating the unit; the code could never do that, and one leftover sentence survived a fix.
  Rule: check every "you can..." against the code (ids, permission checks), and grep all docs
  again after each correction.
- 2026-10-22 - next-steps named a test file that had been renamed, and a version as "1.2" instead
  of '1.2.0'. Rule: copy file names and constants from the code at the end, not from the brief.
- 2026-10-22 - Wrote that the backup list shows each backup's size; the screen never showed it.
  Rule: describe only what the screen renders - open the component, not the API.
- 2026-10-22 - Docs said "אשר הכל" always skips כפילות requests while the code did not. Rule:
  every "always/never" claim in the docs must be checked against the code path, not the brief.
