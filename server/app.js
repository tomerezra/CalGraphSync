import path from 'node:path';
import express from 'express';
import { authenticate } from './auth/middleware.js';
import { createSessions } from './auth/sessions.js';
import { HttpError } from './httpError.js';
import { authRouter } from './routes/auth.js';
import { changesRouter } from './routes/changes.js';
import { eventsRouter } from './routes/events.js';
import { categoriesRouter, unitsRouter } from './routes/settings.js';
import { transferRouter } from './routes/transfer.js';
import { usersRouter } from './routes/users.js';

export function createApp(store, { sessionSecret, staticDir }) {
  const sessions = createSessions(sessionSecret);
  const app = express();
  app.use(express.json({ limit: '1mb' }));
  app.use('/api', authenticate(store, sessions));

  app.get('/api/health', (req, res) => res.json({ ok: true }));
  app.use('/api/auth', authRouter(store, sessions));
  app.use('/api/users', usersRouter(store));
  app.use('/api/events', eventsRouter(store));
  app.use('/api/changes', changesRouter(store));
  app.use('/api', transferRouter(store));
  app.use('/api/units', unitsRouter(store));
  app.use('/api/categories', categoriesRouter(store));

  app.use('/api', (req, res) => res.status(404).json({ error: 'הנתיב לא נמצא' }));

  // The built site (npm run build). During development Vite serves it instead.
  if (staticDir) {
    app.use(express.static(staticDir));
    app.get(/.*/, (req, res) => res.sendFile(path.join(staticDir, 'index.html')));
  }

  app.use((error, req, res, next) => {
    if (error instanceof HttpError) return res.status(error.status).json({ error: error.message });
    if (error.type === 'entity.parse.failed') return res.status(400).json({ error: 'בקשה לא תקינה' });
    console.error(error);
    res.status(500).json({ error: 'שגיאת שרת' });
  });

  return app;
}
