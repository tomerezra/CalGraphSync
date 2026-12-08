// The whole page's safety net: a failure while drawing the site (say, data of a shape no screen
// expected) shows a short message instead of a blank page. Written without JSX so that the tests
// can load it as it is (test/data-shape.test.ts).
import { Component, createElement, type ReactNode } from 'react';

export const RENDER_FAILED =
  'אירעה שגיאה בהצגת האתר. יש לרענן את הדף. אם השגיאה חוזרת, יש להעתיק את טקסט האבחון ולשלוח אותו למנהל המערכת.';
export const COPY_DIAGNOSTICS = 'העתקת טקסט האבחון';
export const COPIED = 'טקסט האבחון הועתק';
export const COPY_BY_HAND = 'ההעתקה לא הצליחה. יש לסמן את הטקסט שלמטה ולהעתיק אותו (Ctrl+C).';

interface Props {
  children: ReactNode;
  /** The diagnostics text (see fetchDiagnostics in api.ts); null where there is none (the server version). */
  diagnostics?: () => Promise<string | null>;
}

interface State {
  failed: boolean;
  /** The diagnostics text, shown when it could not be put on the clipboard (to copy by hand). */
  shown: string | null;
  copied: boolean;
}

export class ErrorBoundary extends Component<Props, State> {
  state: State = { failed: false, shown: null, copied: false };

  static getDerivedStateFromError(): Partial<State> {
    return { failed: true };
  }

  /** Puts the diagnostics text on the clipboard; when the browser refuses, shows it to copy by hand. */
  copy = async () => {
    const text = (await this.props.diagnostics?.().catch(() => null)) ?? '';
    try {
      await navigator.clipboard.writeText(text);
      this.setState({ copied: true });
    } catch {
      this.setState({ shown: text });
    }
  };

  render() {
    if (!this.state.failed) return this.props.children;
    const { shown, copied } = this.state;
    // In the page's own frame (.app) and the site's error box (.error): no look of its own.
    return createElement('div', { className: 'app' }, createElement(
      'div',
      { className: 'error', role: 'alert' },
      createElement('p', null, RENDER_FAILED),
      this.props.diagnostics && createElement(
        'footer',
        null,
        createElement('button', { type: 'button', onClick: this.copy }, copied ? COPIED : COPY_DIAGNOSTICS),
      ),
      shown !== null && createElement('p', { className: 'copy-by-hand' }, COPY_BY_HAND),
      shown !== null && createElement('textarea', { className: 'diagnostics', readOnly: true, dir: 'ltr', value: shown }),
    ));
  }
}
