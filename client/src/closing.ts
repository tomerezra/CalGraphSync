/** What a form asks when closed with changes that were not saved. */
export const DISCARD_QUESTION = 'לסגור בלי לשמור?';

/**
 * Closes a form: at once when nothing in it was changed, otherwise only if the user agrees to lose
 * the changes. For the form's "ביטול" button and its close button (×) alike.
 */
export function confirmClose(dirty: boolean, close: () => void, ask: (question: string) => boolean = (question) => window.confirm(question)) {
  if (!dirty || ask(DISCARD_QUESTION)) close();
}
