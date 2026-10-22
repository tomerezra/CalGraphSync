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
