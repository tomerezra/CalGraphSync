# Compact Instructions

When summarizing this conversation, keep:

## How the user works (most important)
- Reply in Hebrew only, always - including after long tool work.
- For every request: restate what I understood (with my assumptions) and wait for the user's
  explicit approval before changing any file. Ask one plain-language question at a time.
- Commit and push only when the user says "תעלה לגיט". Never repeat passwords in chat
  (local trial logins live in sharepoint-trial-login.txt).
- Wording: "מסגרת" (never "יחידה") in anything users see; code identifiers stay `unit`.

## Open state at the time of summary
- What the user asked last, what I restated, whether they approved, and what is built but
  not yet committed (with the last pushed commit hash on main).
- Any decision the user made in this conversation that is not yet in docs/next-steps.md,
  word for word if short.
- Anything I told the user I would check, and anything left unverified (say which).

## Can be dropped
- Tool output, test logs, screenshots, file listings, code already written to disk, and
  step-by-step debugging that ended in a fix. Keep only the conclusion.

## Where the rest lives (do not restate it, point to it)
- Decisions and history: docs/next-steps.md. Plan: הנחיות-לביצוע.md.
- Guides: docs/sharepoint.md, docs/user-guide.md. Environment notes: the project memory.
