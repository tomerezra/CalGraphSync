# Lessons - qa-checker

Read before every task. The project manager adds a lesson when a problem slipped past QA. Newest last.

- 2026-10-21 - First QA pass found: reversed visibility, a field missing from requests, admin
  tools missing internal events, a stale doc sentence. These are the patterns to hunt first.
- Browser checks are not yours: list them under "Not checked" so the designer can do them.
- 2026-10-22 - Passed docs and release notes saying the backup list shows a size, while the table
  never rendered it (only the API returned it). Rule: when a text says something is "shown",
  check the component that renders it, not just the data the API returns.
