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
- Quote the user only from their own words, or name the option they picked; any comment of mine or
  the PM's inside the user's-words part starts "the project manager's note:"; one numbered answer
  per question, numbered without gaps (18.11: folded (3/4), skipped (10), unmarked asides).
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
- Log entries follow the template in docs-writer.md: date format, title ending ("- saved, not built"
  for open entries), "color" spelling and ending like the entry above,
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
- 2026-11-09 - Marked only one of several PM defaults as the PM's in a log entry (the brief marked only one). Rule: every item in the brief's defaults is the PM's and is listed as such; if an item's owner is unclear, ask.
- 2026-11-09 - B3: left an old "what a restore brings back" list without the new places inside a paragraph I edited, and credited a change to the wrong file. Rule: when a feature adds a new kind of data, grep every list of data kinds in docs and help; name a file only after finding the change in it.
- 2026-11-09 - "למי מוצג": wrote that "דורש אישור." shows when "the מסגרת above" must approve; with a marked top מסגרת the admin approves. Rule: describe when a text shows by its cause in the code, not by who happens to approve in the usual case.
- 2026-11-09 - New marks: left the older log entry describing the replaced marks as current. Rule: when a change replaces something an earlier entry describes, add a short "(changed <date>, see ...)" pointer there.
- 2026-11-10 - Terms package: wrote that a filter-bar wrap happened in this package; it already existed. Rule: before calling something a change, check it is in the diff; if it was only checked, say "checked, no change".
- 2026-11-10 - Added a sentence that repeated the opening phrase of the next one (בגיליון "מסגרות" twice). Rule: after adding a sentence, reread it with its neighbours and merge repeats.
- 2026-11-10 - Copied "four @fullcalendar packages" from an old entry into a new summary; a fifth had been added since. Rule: when summarizing an old entry, recheck every count and list against the current code.
- 2026-11-10 - Excel tool: wrote 15 tests in `test/excel-tool.test.ts` from an earlier run log; the file had 16 after a follow-up. Rule: count tests in the test file itself, again after every follow-up, never from a report or run log.
- 2026-11-10 - Wrote that a multi-day booking always makes the board reach 24:00; it depends on which of its days fall in the week. Rule: for every "always/then" about computed values, check the edge cases in the function and its tests.
- 2026-11-17 - Open decision (default audience): copied a "PM default" claim (only מקומי skips approval) without checking it; a top מסגרת's משותף skips too. Rule: every behaviour claim, even one marked as the PM's default or paraphrase, is checked against the code.
- 2026-11-22 - Package 1: without a shell, the log entry's file and test lists missed printFit.ts,
  mark-slots and more-box (flagged by me, fixed in one round). Rule: when you cannot run git, ask the
  PM for `git diff --stat main..HEAD` before writing the Files/Tests lines. Repeated 23.11 (package 3):
  the PM must put that diff stat and the test count in the brief to docs-writer from the start.
  Repeated 23.11 (version 1.6: missed `test/group-wording.test.ts`): without the diff stat in the
  brief, ask for it before writing, also for a version step. Repeated 25.11 (package 4, brief
  lacked the stat; 5 files missing). Also 25.11: reread each changed sentence for repeated phrases.
- 2026-11-30 - (occupancy pkg 1) A user answer by number ("1") was labelled as the PM's default, and a
  PM default as the user's. Rule: label each decision from the brief's own split (user's words / user's
  number answer / PM default); when unsure, ask the PM, never guess.
- 2026-11-30 - (occupancy pkg 2) A developer's extension of a rule ("no filter applies" where the spec
  said only the unit filter) was written as fact. Rule: compare each behaviour with the spec; anything
  wider is a default, listed as such.
- 2026-11-30 - (occupancy pkg 4) A deleted stay was described as "כפס אדום" in the guides. Rule: in
  occupancy texts a stay is always "שיבוץ" (also inside descriptions of looks); grep added lines for "פס".
- 2026-11-30 - (occupancy, getEvent) The PM's reading of a user's comment was written as "decided by the
  user". Rule: when the user only commented, write "the user said …; the PM read it as …" everywhere,
  log entries included.
- 2026-12-01 - (README rewrite) The events-file description was simplified into a wrong rule ("its events
  and those of the units beneath it"). Rule: when describing how data is split into files, copy the
  condition from docs/sharepoint.md (or dataFiles.ts), never shorten it from memory.
- 2026-12-01 - (pre-upload polish) The log said "`.dnum` on every range" because the developer's report
  said so; one range lacked it. Rule: "every/all" claims taken from another agent's report are checked
  against the code (grep) before they go in the log.
- 2026-12-02 - (edit/merge) Wrote "both lists 220px" (reasons were 110px) and listed the user's five look
  answers without saying which question each answered. Rule: take sizes/values from the code (grep
  styles.css), and label every numbered user answer with the question it answers.
- 2026-12-02 - (occupancy fixes) The guide said drags leaving the year show years "and the day count"; only a
  move adds the count. Rule: when one sentence covers several gestures/cases, check each case in the code.
- 2026-12-07 - (settings wording) A log entry's file list missed a comment-only change. Rule: build the Files
  list from the git diff --stat in the brief (ask for it if missing), comment-only files included.
