import { useState } from 'react';
import { Modal } from './Modal';

/**
 * Copies the address of the current view (filters, month, graph). Needed because inside a
 * SharePoint page the browser's address bar shows SharePoint's address, not the site's.
 */
export function CopyLink() {
  const [copied, setCopied] = useState(false);
  // The address to show for copying by hand, when the browser refuses to copy for us.
  const [manual, setManual] = useState<string | null>(null);

  async function copy() {
    const link = window.location.href;
    try {
      await navigator.clipboard.writeText(link);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      setManual(link);
    }
  }

  return (
    <>
      <button type="button" onClick={copy}>
        {copied ? 'הקישור הועתק' : 'העתקת קישור לתצוגה'}
      </button>
      {manual && (
        <Modal open title="קישור לתצוגה הזו" onClose={() => setManual(null)}>
          <div className="form">
            <label>
              יש לסמן את הכתובת ולהעתיק אותה
              <input readOnly dir="ltr" value={manual} onFocus={(e) => e.target.select()} />
            </label>
          </div>
        </Modal>
      )}
    </>
  );
}
