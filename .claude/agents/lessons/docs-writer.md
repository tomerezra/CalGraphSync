# Lessons - docs-writer

Read before every task. The project manager adds a lesson after a task in which QA or the user
found a problem. Newest last.

- 2026-10-21 - After units and layers could be deleted with their events, docs/user-guide.md still
  said they cannot be deleted (a "good to know" line further down). Rule: after each change, grep
  all the docs for sentences about the same subject, not only the section you edited.
- Every version needs new RELEASE_NOTES in client/src/version.ts, and VERSION raised together with
  package.json.
- 2026-10-22 - The guide promised restoring events of a re-created unit (impossible in code), said
  the backup list shows a size (never rendered), and said "אשר הכל" always skips כפילות (it did
  not). Rule: check every "you can...", "shown" and "always/never" claim against the code path and
  the component that renders it, not the brief or the API; grep all docs again after each fix.
- 2026-10-22 - next-steps named a test file that had been renamed, and a version as "1.2" instead
  of '1.2.0'. Rule: copy file names and constants from the code at the end, not from the brief.
  (2.11) The files list of a log entry also names `sharepoint/calendar.html` (rebuilt) when it was.
- 2026-10-22 - Splitting next-steps moved decisions still in force into the archive with the
  history. Rule: when archiving, keep a short summary of every decision still in force in the
  main file, pointing to its archive section.
- 2026-10-25 - A step-by-step admin how-to could dead-end ("אין צבע פנוי" before the old unit
  is deleted) and the guide gave no way out. Rule: for every how-to, walk each step against the
  code's limits and add the way out for any step that can fail.
- 2026-10-29 - Translating next-steps.md to English, quoted UI labels ("אל תציג יותר", "פנימי") were translated too. Rule: any quoted wording users see in the site stays in Hebrew exactly as in the code; when renaming a heading, also fix references to it in other files (archive included).
- 2026-11-02 - After a display format changed, old examples of it stayed in the guide ("4 באוקטובר", "11–13 באוק׳"), a general rule was put in one paragraph only, and a fact that could be checked (a column width in `server/`, whether a log already had seconds) was hedged or misstated. Rule: when a format changes, grep all docs for old examples of it (Hebrew month words, dd.mm); put a general rule in a general place; check a fact in the code instead of hedging it.
- 2026-11-02 - A rule was written as "never/always" without its exceptions, and file/place lists were copied from the brief. Rule: when describing a rule, state its exceptions (also in the "always/never" check above); when listing files or places, check the full diff, not the brief. After inserting a list entry, check the line breaks around it (a new bullet was glued to the end of the previous one); a rule that applies in several screens (e.g. a red field) must say what it does in each.
- 2026-11-02 - The guide quoted a checkbox by the user's shorthand ("נעול") instead of its real label ("נעילת המופע"), and claimed a mark in the requests window that the site never shows. Rule: every quoted UI label or screen claim is checked by grep in client/src before writing it.
- 2026-11-02 - After a decision replaced a default, the old default stayed in the log, a helper was described from memory, "defaults 2-4" pointed to an unnumbered list, and a guide sentence ("אפשר לסמן אותה שוב") ignored the editor's scope. Rule: when a decision changes, reread the whole entry and remove every sentence it contradicts; name referenced items explicitly; check each "can do" claim against the permission rules.
- 2026-11-02 - "כשלא הוסתר כלום באחד מארבעת התפריטים" read as "in one of them". Rule: a negative condition over a group says "באף אחד מ..." in Hebrew ("none of"), never "באחד מ...".
- 2026-11-03 - A text "moved word for word" to the archive carried an edit made just before the move, so the copy no longer matched the original. Rule: when moving text, copy it exactly as committed; put any new fact only in the live file.
- 2026-11-07 - A Hebrew phrase read unnaturally ("ובשנה מסוימת" for "in some years"), and new log entries were dated "7.11.2026" while the log uses "4.11". Rule: reread new Hebrew sentences for natural wording ("יש שנים שבהן"); copy the date format of the entry above. A log entry must not narrow what the user reported ("mostly in print" when the user saw it on screen too); say what was reproduced and what was not. In user text, say "מופע" for an event, not the technical "פס".
- 2026-11-07 - A log entry presented the brief's English paraphrase as the user's quoted words, and left out the "Rebuilt" line its neighbours have. Rule: quote the user only from their own words (or name the option they picked); end every entry the way its neighbours end.
- 2026-11-07 - A rewritten guide line said a row "מדלגת" (the row skips) where the site says "מדולגת"; a log entry was left stale after a later fix (test count, new rule) and listed only the new test file. Rule: use the passive form the site uses; after any follow-up fix reread the whole entry; list new and adjusted tests with counts and every small code change from `git diff --stat`.
- 2026-11-07 - A guide said a notice "stays until closed with ×", though any later notice, a drag or logout also clears it; a table row pointer "(שורה הבאה)" broke when a row was added. Rule: describe how something closes, not that it stays; point to other table rows by name, not position.
- 2026-11-07 - Adding a word inside a JSX help sentence ate the space after the full stop ("בהיר.מוצגים"). Rule: after editing help text in .tsx, reread each changed line for a space after every full stop.
- 2026-11-07 - The guide listed check findings (missing/damaged settings file) that can never reach the screen, and advised restoring a file version without warning that later saves are lost. Rule: before documenting a message, trace that it can actually be shown; for any restore advice, say what is lost and what to do when there is no earlier version.
