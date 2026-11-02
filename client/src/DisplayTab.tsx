import { useEffect, useState } from 'react';
import { updateSettings } from './api';
import { errorClass } from './notices';
import { DEFAULT_SITE_NAME, type SiteSettings } from './types';
import { message as errorMessage } from './helpers';

const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

const LOGO_HEIGHT = 96;
const LOGO_MAX_WIDTH = 320;
const MAX_LOGO_LENGTH = 30000;

/**
 * A picture made small enough to keep in the data file, its proportions kept: at most 96 pixels
 * high and 320 wide, and smaller still if needed to stay under the size the data file allows.
 */
async function toLogo(file: File): Promise<string> {
  const image = await createImageBitmap(file);
  for (let height = LOGO_HEIGHT; height >= 24; height = Math.round(height * 0.75)) {
    const scale = Math.min(height / image.height, LOGO_MAX_WIDTH / image.width, 1);
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(image.width * scale));
    canvas.height = Math.max(1, Math.round(image.height * scale));
    canvas.getContext('2d')!.drawImage(image, 0, 0, canvas.width, canvas.height);
    const png = canvas.toDataURL('image/png');
    if (png.length <= MAX_LOGO_LENGTH) return png;
    const jpeg = canvas.toDataURL('image/jpeg', 0.85);
    if (jpeg.length <= MAX_LOGO_LENGTH) return jpeg;
  }
  throw new Error('too large');
}

/** What the site looks like for everyone: its name and logo, and the yearly graph's pinned rows. */
export function DisplayTab({ settings, onChanged }: { settings: SiteSettings; onChanged: () => void }) {
  const [name, setName] = useState(settings.siteName);
  const [error, setError] = useState<string | null>(null);
  const [saved, setSaved] = useState<string | null>(null);
  useEffect(() => setName(settings.siteName), [settings.siteName]);

  function save(changes: Partial<SiteSettings>, done: string) {
    setError(null);
    setSaved(null);
    updateSettings(changes).then(
      () => {
        setSaved(done);
        onChanged();
      },
      (e) => setError(message(e)),
    );
  }

  async function chooseLogo(file: File | undefined) {
    setError(null);
    if (!file) return;
    try {
      save({ siteLogo: await toLogo(file) }, 'הסמל נשמר.');
    } catch {
      setError('לא ניתן לקרוא את הקובץ כתמונה');
    }
  }

  return (
    <>
      <div className="panel">
        <header>
          <h2>שם האתר וסמל</h2>
        </header>
        <form
          className="form inline-form"
          onSubmit={(e) => {
            e.preventDefault();
            save({ siteName: name }, 'השם נשמר.');
          }}
        >
          <label>
            שם האתר
            <input value={name} maxLength={60} placeholder={DEFAULT_SITE_NAME} onChange={(e) => setName(e.target.value)} />
          </label>
          <button type="submit" className="primary" disabled={name === settings.siteName}>שמירה</button>
        </form>
        <p className="hint">השם מופיע בראש העמוד ובלשונית של הדפדפן. שדה ריק מחזיר את השם "{DEFAULT_SITE_NAME}".</p>
        <div className="icon-field">
          <label>
            סמל (מופיע מימין לשם, בראש העמוד)
            <input type="file" accept="image/png,image/jpeg,image/webp" aria-label="סמל האתר" onChange={(e) => chooseLogo(e.target.files?.[0])} />
          </label>
          {settings.siteLogo && (
            <span className="icon-preview">
              <img className="site-logo" src={settings.siteLogo} alt="הסמל הנוכחי" />
              <button type="button" onClick={() => save({ siteLogo: '' }, 'הסמל הוסר.')}>הסרת הסמל</button>
            </span>
          )}
        </div>
        <p className="hint">התמונה מוקטנת אוטומטית, והפרופורציות שלה נשמרות.</p>
        {saved && <p className="success" role="status">{saved}</p>}
        {error && <p className={errorClass(error)} role="alert">{error}</p>}
      </div>

      <div className="panel">
        <header>
          <h2>תצוגת הגרף השנתי</h2>
        </header>
        <label className="checkbox">
          <input
            type="checkbox"
            checked={settings.pinTopUnits}
            onChange={(e) => save({ pinTopUnits: e.target.checked }, 'ההגדרה נשמרה.')}
          />
          קיבוע המסגרות העליונות בגרף
        </label>
        <p className="hint">
          כשהאפשרות מסומנת, השורות של המסגרות העליונות (מסגרות ללא מסגרת אב) נשארות בראש הגרף גם כשגוללים
          למטה. ההגדרה חלה על כל המשתמשים.
        </p>
      </div>
    </>
  );
}
