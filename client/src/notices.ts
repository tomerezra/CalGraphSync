import { UNKNOWN_OUTCOME } from './files/rules.ts';

/** The class of a message box: amber for "the save may have gone through", red for any other failure. */
export const errorClass = (message: string) => (message.includes(UNKNOWN_OUTCOME) ? 'error warning' : 'error');
