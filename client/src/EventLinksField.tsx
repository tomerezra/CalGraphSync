// The event form's "קישורים" (SharePoint version): the links of an event, row by row (an empty row is
// left out on saving).
import { MAX_LINK_NAME, MAX_LINKS } from './links';
import type { EventLink } from './types';

export function LinksField({ links, badLinkRow, setLink, removeLink, addLink }: {
  links: EventLink[];
  /** The row named by the error on saving (-1 for none). */
  badLinkRow: number;
  setLink: (index: number, changes: { url?: string; name?: string }) => void;
  removeLink: (index: number) => void;
  addLink: () => void;
}) {
  return (
    <div className="links-field">
      <span className="links-heading">קישורים</span>
      {/* The column names once, above the rows (each input is named for screen readers). */}
      {links.length > 0 && (
        <div className="link-grid">
          <div className="link-row link-columns" aria-hidden="true">
            <span>שם (לא חובה)</span>
            <span>כתובת</span>
            <span />
          </div>
          {links.map((link, index) => (
            <div className="link-row" key={index}>
              <input
                value={link.name}
                maxLength={MAX_LINK_NAME}
                aria-label={`שם קישור ${index + 1}`}
                onChange={(e) => setLink(index, { name: e.target.value })}
              />
              <input
                value={link.url}
                dir="ltr"
                placeholder="https://"
                aria-label={`כתובת קישור ${index + 1}`}
                aria-invalid={index === badLinkRow ? true : undefined}
                onChange={(e) => setLink(index, { url: e.target.value })}
              />
              <button type="button" onClick={() => removeLink(index)} aria-label={`הסרת קישור ${index + 1}`}>
                הסרה
              </button>
            </div>
          ))}
        </div>
      )}
      {links.length < MAX_LINKS ? (
        <button type="button" className="link add-link" onClick={addLink}>+ הוספת קישור</button>
      ) : (
        <p className="field-hint">אפשר להוסיף עד {MAX_LINKS} קישורים.</p>
      )}
    </div>
  );
}
