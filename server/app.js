import path from 'node:path';
import express from 'express';
import { authenticate, requirePasswordChosen } from './auth/middleware.js';
import { createSessions } from './auth/sessions.js';
import { HttpError } from './httpError.js';
import { authRouter } from './routes/auth.js';
import { changesRouter } from './routes/changes.js';
import { eventsRouter } from './routes/events.js';
import { requestsRouter } from './routes/requests.js';
import { categoriesRouter, layersRouter, siteSettingsRouter, statusesRouter, unitsRouter } from './routes/settings.js';
import { transferRouter } from './routes/transfer.js';
import { usersRouter } from './routes/users.js';

/**
 * `embedOrigins` are the sites allowed to show this one inside their pages (the organisation's
 * SharePoint); `sharePoint` is the SharePoint data folder, when one is configured; `demo` marks a
 * trial installation with sample content.
 */
export function createApp(
  store,
  { sessionSecret, staticDir, trustProxy = false, embedOrigins = [], sharePoint = null, demo = false },
) {
  // The site loads nothing from other origins, and only the listed sites may frame it.
  const securityHeaders = {
    'Content-Security-Policy': [
      "default-src 'self'",
      "style-src 'self' 'unsafe-inline'",
      "img-src 'self' data:",
      "font-src 'self' data:",
      `frame-ancestors ${embedOrigins.length ? ["'self'", ...embedOrigins].join(' ') : "'none'"}`,
    ].join('; '),
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'same-origin',
  };
  const sessions = createSessions(sessionSecret, { embedded: embedOrigins.length > 0 });
  const app = express();
  app.disable('x-powered-by');
  // Behind a reverse proxy that terminates HTTPS, this is what marks the session cookie Secure.
  app.set('trust proxy', trustProxy);
  app.use((req, res, next) => {
    res.set(securityHeaders);
    next();
  });
  // Changes are accepted only from the site's own pages, never from a page of another site.
  app.use('/api', (req, res, next) => {
    const origin = req.headers.origin;
    if (!origin || ['GET', 'HEAD'].includes(req.method)) return next();
    // Behind a reverse proxy the address the browser used arrives in X-Forwarded-Host.
    const ownHosts = [req.headers.host, trustProxy ? req.headers['x-forwarded-host'] : null];
    if (!ownHosts.includes(URL.parse(origin)?.host)) {
      return next(new HttpError(403, 'הבקשה הגיעה מאתר אחר ונדחתה'));
    }
    next();
  });
  app.use(express.json({ limit: '1mb' }));
  app.use('/api', authenticate(store, sessions));
  app.use('/api', requirePasswordChosen);

  // `demo` tells the site it is a trial with sample content, so it can say so on screen.
  app.get('/api/health', (req, res) => res.json({ ok: true, demo }));
  app.use('/api/auth', authRouter(store, sessions));
  app.use('/api/users', usersRouter(store));
  app.use('/api/events', eventsRouter(store));
  app.use('/api/changes', changesRouter(store));
  app.use('/api', transferRouter(store, sharePoint));
  app.use('/api/units', unitsRouter(store));
  app.use('/api/categories', categoriesRouter(store));
  app.use('/api/settings', siteSettingsRouter(store));
  app.use('/api/statuses', statusesRouter(store));
  app.use('/api/layers', layersRouter(store));
  app.use('/api/requests', requestsRouter(store));

  app.use('/api', (req, res) => res.status(404).json({ error: 'הנתיב לא נמצא' }));

  // The built site (npm run build). During development Vite serves it instead.
  if (staticDir) {
    // Asset file names contain a hash of their content, so they can be cached for good;
    // the page itself is always fetched fresh, to pick up a new version at once.
    app.use('/assets', express.static(path.join(staticDir, 'assets'), { immutable: true, maxAge: '1y' }));
    app.use(express.static(staticDir, { index: false }));
    app.get(/.*/, (req, res) => {
      res.set('Cache-Control', 'no-cache');
      res.sendFile(path.join(staticDir, 'index.html'));
    });
  }

  app.use((error, req, res, next) => {
    if (error instanceof HttpError) return res.status(error.status).json({ error: error.message });
    if (error.type === 'entity.parse.failed') return res.status(400).json({ error: 'בקשה לא תקינה' });
    console.error(error);
    res.status(500).json({ error: 'שגיאת שרת' });
  });

  return app;
}
