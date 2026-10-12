import { randomBytes } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

export function loadConfig(env = process.env) {
  const dataDir = path.resolve(env.DATA_DIR ?? path.join(root, 'data'));
  return {
    port: Number(env.PORT ?? 3000),
    // The address to listen on; unset means every network interface of the machine.
    host: env.HOST || undefined,
    // Set to 1 when the site sits behind one reverse proxy (IIS, nginx) that provides HTTPS.
    trustProxy: env.TRUST_PROXY ? Number(env.TRUST_PROXY) || env.TRUST_PROXY : false,
    // A path on this machine that is the organisation's SharePoint folder (a synced library or a
    // mapped drive). The workbook and the backups are copied there after every save.
    sharePointDir: env.SHAREPOINT_DIR ? path.resolve(env.SHAREPOINT_DIR) : null,
    // Addresses of the pages allowed to show the site inside them, e.g. the SharePoint site:
    // "https://contoso.sharepoint.com". Several are separated by spaces.
    embedOrigins: (env.EMBED_ORIGINS ?? '').split(/[\s,]+/).filter(Boolean),
    file: path.join(dataDir, 'calendar.xlsx'),
    backupDir: path.join(dataDir, 'backups'),
    maxBackups: 30,
    secretFile: path.join(dataDir, 'session-secret'),
    staticDir: path.join(root, 'dist'),
  };
}

/** The key that signs session cookies. Generated on first run and kept next to the data. */
export function loadSessionSecret(config, env = process.env) {
  if (env.SESSION_SECRET) return env.SESSION_SECRET;
  try {
    return fs.readFileSync(config.secretFile, 'utf8');
  } catch {
    const secret = randomBytes(32).toString('hex');
    fs.mkdirSync(path.dirname(config.secretFile), { recursive: true });
    fs.writeFileSync(config.secretFile, secret, { mode: 0o600 });
    return secret;
  }
}
