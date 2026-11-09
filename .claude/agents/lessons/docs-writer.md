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
- Before documenting a message or finding, trace that it can actually reach the screen. Describe
  how something closes (every way), not that it "stays". Restore advice says what is lost and
  what to do when there is no earlier version.
- A shared piece (a card, a helper) is used in several screens: grep its callers before writing
  "unchanged" for any screen; a rule for מסגרות says what happens with שכבות too.
- A "what happens on save" claim is checked in every role branch of the code (admin, editor, layer
  editor), not only the one the test shows.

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
- After inserting a list entry, check the line breaks around it. Point to other table rows by
  name, not position.
- After editing help text in .tsx, reread each changed line for a space after every full stop.
- Hebrew: reread for natural wording ("יש שנים שבהן"); "מופע", not "פס"; a negative over a group is
  "באף אחד מ...".

## Archive
- When archiving, keep a short summary of every decision still in force in the main file,
  pointing to its archive section; move text exactly as committed (new facts go only in the live
  file); when renaming a heading, fix references to it in other files too.
- 2026-11-09 - Wrote that the marked week's number "always" shows, copying a brief; the code skips weeks cut short at the edge. Rule: check every "always/never" claim against the code's conditions, even when the brief states it.
- 2026-11-09 - In an open-decision entry, wrote a step the user already finished ("the PM offers more options") as still to do, and put the user's answers out of order. Rule: record answers in the order the user gave them, and describe every step the brief says happened as done.
- 2026-11-09 - Marks package: gave one size for three CSS variables, wrote "2px gap" for all marks though some places differ, and kept a wrong "after the name" line in a section said to need "no change". Rule: give each number its own value from the code, and check every line of a section before writing that it needs no change.
