# Lessons - docs-writer

Read before every task. The project manager adds a lesson after a task in which QA or the user
found a problem; repeats are merged into the rules below (merged 7.11, 15 lessons since 21.10).
The self-check in docs-writer.md covers most of them; these are the details behind it.
New lessons go into the matching section; repeats are merged.

## Facts and claims
- Check every "you can / shown / always / never" claim against the code path and the component
  that renders it, with its exceptions and the permission rules (who can do it) - not the brief.
- Copy file names, constants, test names and counts from the code and `git diff --stat` at the
  end, not from the brief. List new and adjusted tests, and every small code change.
- Every quoted UI label is grepped in client/src and copied exactly (not the user's shorthand);
  quoted Hebrew UI wording stays in Hebrew in the English log; use the site's own form ("מדולגת").
- Check a fact in the code instead of hedging it. Say what was reproduced and what was not; never
  narrow what the user reported.
- Quote the user only from their own words, or name the option they picked.
- A rule that applies in several screens (e.g. a red field) says what it does in each.

## Keeping the docs consistent
- After a change, grep all docs for sentences on the same subject, and for old examples of a
  changed format (Hebrew month words, dd.mm); put a general rule in a general place.
- When a decision replaces a default or a follow-up fix lands, reread the whole entry and remove
  what it contradicts; name referenced items explicitly.
- A how-to is walked step by step against the code's limits, with a way out for any step that
  can fail.
- Every version needs new RELEASE_NOTES in client/src/version.ts, VERSION raised with package.json.

## Format
- Log entries follow the template in docs-writer.md: date format and ending like the entry above,
  including "Rebuilt: `sharepoint/calendar.html`." when it was rebuilt.
- After inserting a list entry, check the line breaks around it.
- Hebrew: reread for natural wording ("יש שנים שבהן"); "מופע", not "פס"; a negative over a group is
  "באף אחד מ...".

## Archive
- When archiving, keep a short summary of every decision still in force in the main file,
  pointing to its archive section; move text exactly as committed (new facts go only in the live
  file); when renaming a heading, fix references to it in other files too.
