// The page's header (moved out of App.tsx): the site's name, the buttons beside it, and the account
// buttons at the other end.
import type { User } from './types';

export function AppHeader({
  siteName, siteLogo, changesCount, onOpenChanges, onExport, onOutlook, printable, showRequestsButton, pendingRequests, onShowRequests,
  saving, user, showSettings, isAdmin, managesPlaces = false, onToggleSettings, onChangePassword, onSignOut, signingOut, onLogin, onHelp,
}: {
  siteName: string;
  siteLogo: string;
  changesCount: number;
  onOpenChanges: () => void;
  onExport: () => void;
  /** "הוספה ל-Outlook (לפי הסינון)" - given only where it is offered (see App.tsx). */
  onOutlook?: () => void;
  printable: boolean;
  showRequestsButton: boolean;
  pendingRequests: number;
  onShowRequests: () => void;
  saving: number;
  user: User | null;
  showSettings: boolean;
  isAdmin: boolean;
  /** SharePoint version: an editor who also manages the places of the list (the "מיקומים" tab). */
  managesPlaces?: boolean;
  onToggleSettings: () => void;
  onChangePassword: () => void;
  onSignOut: () => void;
  signingOut: boolean;
  onLogin: () => void;
  onHelp: () => void;
}) {
  return (
    <header className="app-header">
      <div className="title">
        <h1>
          {siteLogo && <img className="site-logo" src={siteLogo} alt="" />}
          {siteName}
        </h1>
        {/* Kept here, apart from everything that comes and goes, so it is always in the same place. */}
        <button type="button" className="changes-button" onClick={onOpenChanges}>
          שינויים אחרונים
          {changesCount > 0 && <span className="count">{changesCount}</span>}
        </button>
        <button type="button" onClick={onExport}>
          ייצוא לאקסל
        </button>
        {onOutlook && (
          <button type="button" onClick={onOutlook}>
            📅 הוספה ל-Outlook (לפי הסינון)
          </button>
        )}
        {printable && (
          <button type="button" onClick={() => window.print()}>
            הדפסה
          </button>
        )}
        {showRequestsButton && (
          <button type="button" className="changes-button" onClick={onShowRequests}>
            בקשות
            {pendingRequests > 0 && <span className="count">{pendingRequests}</span>}
          </button>
        )}
        {saving > 0 && (
          <span className="saving" role="status">
            שומר…
          </span>
        )}
      </div>
      <nav className="account">
        {user ? (
          <>
            <span className="who">
              {user.fullName} · {user.role}
            </span>
            <button type="button" onClick={onToggleSettings}>
              {showSettings ? 'חזרה ללוח' : isAdmin ? 'הגדרות' : managesPlaces ? 'ניהול מסגרות ומיקומים' : 'ניהול מסגרות'}
            </button>
            <button type="button" onClick={onChangePassword}>החלפת סיסמה</button>
            <button type="button" onClick={onSignOut} disabled={signingOut}>
              {signingOut ? 'מתנתק…' : 'התנתקות'}
            </button>
          </>
        ) : (
          <button type="button" onClick={onLogin}>התחברות לעריכה</button>
        )}
        {/* At the far (left) end of the header. */}
        <button type="button" className="help-button" aria-label="מדריך למשתמש" title="מדריך למשתמש" onClick={onHelp}>
          ?
        </button>
      </nav>
    </header>
  );
}
