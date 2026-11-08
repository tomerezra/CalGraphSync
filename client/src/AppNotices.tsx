// The lines under the header (moved out of App.tsx): the demo, new-version, connection and split
// banners, a failed load, a done action, and a failed action with its "פתיחה מחדש".
import { errorClass } from './notices';
import type { EventDraft } from './types';
import type { SiteState } from './api';
import { DAMAGED_NOTICE } from './files/rules.ts';

/** A background save of a new or changed event that failed: its form, to open again from the notice. */
export type Reopen = { message: string; draft: EventDraft; userId: string };

export function AppNotices({
  demo, newVersion, unreachable, damaged, needsSplit, isAdmin, error, info, onCloseInfo, notice, onCloseNotice, reopen, reopenRefused, onReopen,
}: {
  demo: boolean;
  newVersion: boolean;
  unreachable: boolean;
  /** Events files that could not be read: a notice for each, shown to everyone. */
  damaged: SiteState['damaged'];
  needsSplit: boolean;
  isAdmin: boolean;
  error: string | null;
  info: string | null;
  onCloseInfo: () => void;
  notice: string | null;
  onCloseNotice: () => void;
  reopen: Reopen | null;
  reopenRefused: boolean;
  onReopen: (reopen: Reopen) => void;
}) {
  return (
    <>
      {demo && (
        <p className="demo-banner">
          סביבת התנסות עם נתוני הדגמה. מה שמוזן כאן נמחק כשהשרת נרדם (אחרי כרבע שעה בלי שימוש), ואין
          להזין מידע אמיתי של הארגון.
        </p>
      )}
      {newVersion && (
        <p className="demo-banner" role="alert">
          הועלתה גרסה חדשה – יש לרענן את העמוד. עד אז אפשר רק לצפות.{' '}
          <button type="button" onClick={() => window.location.reload()}>רענון</button>
        </p>
      )}
      {unreachable && (
        <p className="error warning connection-notice" role="status">
          אין חיבור ל-SharePoint, המידע עשוי להיות לא מעודכן
        </p>
      )}
      {damaged.map((file) => (
        <p key={file.file} className="error warning damaged-notice" role="status">
          {DAMAGED_NOTICE(file.units)}
        </p>
      ))}
      {needsSplit && !isAdmin && (
        <p className="demo-banner">
          האתר עודכן לגרסה חדשה, ומנהל מערכת צריך לפתוח אותו ולאשר את עדכון קובצי הנתונים. עד אז אפשר לצפות
          אבל לא לשמור.
        </p>
      )}
      {error && (
        <p className={errorClass(error)} role="alert">
          {error}
        </p>
      )}
      {info && (
        <p className="info notice" role="status">
          {info}
          <button type="button" className="close" aria-label="סגירה" onClick={onCloseInfo}>
            ×
          </button>
        </p>
      )}
      {notice && (
        <p className={`${errorClass(notice)} notice`} role="alert">
          {notice}
          {/* The change that could not be saved is not lost: its form opens again as it was filled in. */}
          {reopen?.message === notice && (
            <button type="button" onClick={() => onReopen(reopen)}>
              פתיחה מחדש
            </button>
          )}
          {reopen?.message === notice && reopenRefused && (
            <span> אפשר לפתוח מחדש רק בהתחברות של מי שהקליד את המופע.</span>
          )}
          <button type="button" className="close" aria-label="סגירה" onClick={onCloseNotice}>
            ×
          </button>
        </p>
      )}
    </>
  );
}
