import { Router } from 'express';
import { requireAdmin } from '../auth/middleware.js';
import { createUser, publicUser, updateUser } from '../users.js';

export function usersRouter(store) {
  const router = Router();
  router.use(requireAdmin);

  router.get('/', (req, res) => {
    res.json(store.table('users').map(publicUser));
  });

  router.post('/', async (req, res) => {
    res.status(201).json(publicUser(await createUser(store, req.body ?? {})));
  });

  // Users are deactivated rather than deleted, so the audit log keeps pointing at a real user.
  router.put('/:id', async (req, res) => {
    res.json(publicUser(await updateUser(store, req.params.id, req.body ?? {})));
  });

  return router;
}
