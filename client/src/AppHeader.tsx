// The page's header (moved out of App.tsx): the site's name, the buttons beside it, and the account
// buttons at the other end.
import type { User } from './types';

export function AppHeader({
  siteName, siteLogo, changesCount, onOpenChanges, onExport, onOutlook, printable, showRequestsButton, pendingRequests, onShowRequests,
  saving, user, showSettings, settingsLabel, onToggleSettings, onChangePassword, onSignOut, signingOut, onLogin, onHelp,
}: {
  siteName: string;
  siteLogo: string;
  changesCount: number;
  onOpenChanges: () => void;
  /** The server version's "ייצוא לאקסל" (by the filters); the SharePoint version exports from the settings. */
  onExport?: () => void;
  /** "הוספה ל-Outlook (לפי הסינון)" - given only where it is offered (see App.tsx). */
  onOutlook?: () => void;
  printable: boolean;
  showRequestsButton: boolean;
  pendingRequests: number;
  onShowRequests: () => void;
  saving: number;
  user: User | null;
  showSettings: boolean;
  /** The name of the button that opens the settings (see settingsButtonLabel). */
  settingsLabel: string;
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
        {onExport && (
          <button type="button" onClick={onExport}>
            ייצוא לאקסל
          </button>
        )}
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
              {showSettings ? 'חזרה ללוח' : settingsLabel}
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
