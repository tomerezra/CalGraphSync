import { Router } from 'express';
import { requireAdmin } from '../auth/middleware.js';
import { createUser, deleteUser, publicUser, updateUser } from '../users.js';

export function usersRouter(store) {
  const router = Router();
  router.use(requireAdmin);

  router.get('/', (req, res) => {
    res.json(store.table('users').map(publicUser));
  });

  router.post('/', async (req, res) => {
    res.status(201).json(publicUser(await createUser(store, req.body ?? {})));
  });

  router.put('/:id', async (req, res) => {
    // Only choosing a password clears this, as in the version without a server.
    const { mustChangePassword, ...changes } = req.body ?? {};
    res.json(publicUser(await updateUser(store, req.params.id, changes)));
  });

  // A user who left can be deactivated instead, which keeps the account for later.
  router.delete('/:id', async (req, res) => {
    await deleteUser(store, req.params.id, req.user);
    res.status(204).end();
  });

  return router;
}
