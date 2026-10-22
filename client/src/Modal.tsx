import { type ReactNode, useEffect, useRef } from 'react';

interface Props {
  open: boolean;
  title: string;
  /** Called by the close button (×). A window never closes by itself: not with Esc, nor by a click outside it. */
  onClose: () => void;
  children: ReactNode;
}

export { confirmClose } from './closing';

export function Modal({ open, title, onClose, children }: Props) {
  const ref = useRef<HTMLDialogElement>(null);

  useEffect(() => {
    const dialog = ref.current;
    if (!dialog) return;
    if (open && !dialog.open) {
      dialog.showModal();
      // The browser focuses the close button; in a form, start in the first field instead.
      dialog.querySelector<HTMLElement>('input, select, textarea')?.focus();
    }
    if (!open && dialog.open) dialog.close();
  }, [open]);

  return (
    <dialog
      ref={ref}
      className="modal"
      // Esc does not close the window (forms were lost that way): only its own buttons do.
      onKeyDown={(e) => e.key === 'Escape' && e.preventDefault()}
      onCancel={(e) => e.preventDefault()}
      // Should the browser close it anyway (some do, on a second Esc), it opens again.
      onClose={() => open && ref.current?.showModal()}
    >
      {open && (
        <article>
          <header>
            <h2>{title}</h2>
            <button type="button" className="close" aria-label="סגירה" onClick={onClose}>
              ×
            </button>
          </header>
          {children}
        </article>
      )}
    </dialog>
  );
}
