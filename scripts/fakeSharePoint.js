// A stand-in for a SharePoint document library, for developing and testing the file-only site
// without access to the organisation's network. It serves a folder as a library folder and
// answers the handful of SharePoint REST calls the site uses.
//
//   node scripts/fakeSharePoint.js [port]          (default 3300)
//   FAKE_SP_DIR=...   where the library folder's files are kept (default: sharepoint-demo)
//
// The site's own files are served from ./sharepoint, as if they had been uploaded to the folder.
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
export const WEB = '/sites/demo';
export const FOLDER = `${WEB}/Shared Documents/לוח שנה`;
const DIGEST = 'fake-form-digest';
const TYPES = { '.html': 'text/html; charset=utf-8', '.aspx': 'text/html; charset=utf-8', '.js': 'text/javascript', '.css': 'text/css', '.txt': 'text/plain', '.json': 'application/json' };

const readBody = (req) =>
  new Promise((resolve) => {
    const chunks = [];
    req.on('data', (chunk) => chunks.push(chunk));
    req.on('end', () => resolve(Buffer.concat(chunks)));
  });

// 'O''Brien' -> O'Brien, as SharePoint writes quoted strings in REST addresses.
const unquote = (text) => decodeURIComponent(text).replace(/''/g, "'");

function localFile(serverRelative) {
  if (!serverRelative.startsWith(`${FOLDER}/`)) return null;
  const name = serverRelative.slice(FOLDER.length + 1);
  return name.includes('/') || name.includes('..') ? null : name;
}

/**
 * Options imitate the ways real SharePoint installations differ:
 *   rest: false      no REST interface at all (only plain GET and PUT of files)
 *   ifMatch: false   saves ignore the version mark, so a stale save is not refused
 *   delayMs          every request takes this long, to widen race windows in tests
 *   pageSize         the folder's file list comes in pages of this many files
 */
export function createFakeSharePoint({ dataDir, siteDir = path.join(root, 'sharepoint'), options = {} }) {
  fs.mkdirSync(dataDir, { recursive: true });
  const versions = new Map();
  const etag = (name) => `"{FAKE-${Buffer.from(name).toString('hex').slice(0, 12)}},${versions.get(name) ?? 1}"`;
  const bump = (name) => versions.set(name, (versions.get(name) ?? 0) + 1);
  // A file's properties, as SharePoint gives them (Length as a string, the time in UTC).
  const describe = (name) => {
    const stat = fs.statSync(path.join(dataDir, name));
    return { Name: name, ETag: etag(name), Length: String(stat.size), TimeLastModified: stat.mtime.toISOString() };
  };
  // Only the properties asked for with $select, when it is given (as SharePoint does).
  const selected = (url, row) => {
    const wanted = url.searchParams.get('$select');
    if (!wanted) return row;
    const keys = wanted.split(',').map((key) => key.trim());
    return Object.fromEntries(Object.entries(row).filter(([key]) => keys.includes(key)));
  };

  const server = http.createServer(async (req, res) => {
      if (options.delayMs) await new Promise((resolve) => setTimeout(resolve, options.delayMs));
    const url = new URL(req.url, `http://${req.headers.host}`);
    const pathname = decodeURIComponent(url.pathname);
    const json = (status, body) => {
      res.writeHead(status, { 'content-type': 'application/json;odata=verbose' });
      res.end(JSON.stringify(body));
    };
    const error = (status, message) => json(status, { error: { message: { value: message } } });
    const needsDigest = () => req.headers['x-requestdigest'] !== DIGEST && (error(403, 'The security validation for this page is invalid.'), true);

    const api = options.rest === false ? -1 : pathname.indexOf('/_api/');
    if (api !== -1) {
      // Like SharePoint, /_api answers under the site and under any folder inside it.
      if (!pathname.startsWith(WEB)) return error(404, 'no web here');
      const call = pathname.slice(api + 6);

      if (call === 'contextinfo' && req.method === 'POST') {
        return json(200, { d: { GetContextWebInformation: { FormDigestValue: DIGEST, WebFullUrl: `http://${req.headers.host}${WEB}`, LibraryVersion: '16.0.0.fake' } } });
      }
      if (call === 'web/currentuser') return json(200, { d: { Title: 'משתמש בדיקה', LoginName: 'i:0#.w|corp\\tester', Id: 7 } });

      const add = call.match(/^web\/GetFolderByServerRelativeUrl\('(.*)'\)\/Files\/add\(url='(.*)',overwrite=(true|false)\)$/i);
      if (add && req.method === 'POST') {
        if (needsDigest()) return;
        const name = localFile(`${unquote(add[1])}/${unquote(add[2])}`);
        if (!name) return error(404, 'folder not found');
        fs.writeFileSync(path.join(dataDir, name), await readBody(req));
        bump(name);
        return json(200, { d: { Name: name, ETag: etag(name) } });
      }

      // The files of the folder, with their version marks.
      const list = call.match(/^web\/GetFolderByServerRelativeUrl\('(.*)'\)\/Files$/i);
      if (list && req.method === 'GET') {
        if (unquote(list[1]) !== FOLDER) return error(404, 'folder not found');
        const names = fs.readdirSync(dataDir).filter((name) => !name.startsWith('.'));
        const rows = names.map((name) => selected(url, describe(name)));
        if (!options.pageSize) return json(200, { d: { results: rows } });
        // In pages, each naming the next one's address, as SharePoint does with long listings.
        const skip = Number(url.searchParams.get('$skip') ?? 0);
        const next = new URL(url);
        next.searchParams.set('$skip', String(skip + options.pageSize));
        const more = skip + options.pageSize < rows.length;
        return json(200, { d: { results: rows.slice(skip, skip + options.pageSize), ...(more ? { __next: next.href } : {}) } });
      }

      const file = call.match(/^web\/GetFileByServerRelativeUrl\('(.*)'\)(\/\$value|\/recycle\(\))?$/i);
      if (file) {
        const name = localFile(unquote(file[1]));
        const onDisk = name && path.join(dataDir, name);
        if (!name || !fs.existsSync(onDisk)) return error(404, 'File Not Found.');

        if (file[2] === '/$value' && req.method === 'GET') {
          res.writeHead(200, { 'content-type': 'application/octet-stream', etag: etag(name) });
          return res.end(fs.readFileSync(onDisk));
        }
        if (file[2] === '/$value' && req.method === 'POST' && req.headers['x-http-method'] === 'PUT') {
          if (needsDigest()) return;
          // Like SharePoint: the whole save is received first, then checked and committed in one
          // step (nothing awaited in between), so two saves on the same version never both get through.
          const body = await readBody(req);
          if (!fs.existsSync(onDisk)) return error(404, 'File Not Found.');
          const expected = req.headers['if-match'];
          if (options.ifMatch !== false && expected && expected !== '*' && expected !== etag(name)) {
            return error(412, 'The file has been modified.');
          }
          fs.writeFileSync(onDisk, body);
          bump(name);
          res.writeHead(204, { etag: etag(name) });
          return res.end();
        }
        if (file[2] === '/recycle()' && req.method === 'POST') {
          if (needsDigest()) return;
          fs.unlinkSync(onDisk);
          return json(200, { d: { Recycle: 'fake-recycle-id' } });
        }
        if (!file[2] && req.method === 'GET') {
          return json(200, { d: selected(url, { ...describe(name), CheckOutType: 2 }) });
        }
      }
      return error(400, `unsupported call: ${req.method} ${call}`);
    }

    // Plain files of the library folder: the data, or the site's own files.
    const name = localFile(pathname);
    if (name && req.method === 'PUT') {
      // Received whole first, then checked and committed in one step (see the REST save above).
      const body = await readBody(req);
      const expected = req.headers['if-match'];
      const exists = fs.existsSync(path.join(dataDir, name));
      if (options.ifMatch !== false && expected && exists && expected !== etag(name)) {
        res.writeHead(412);
        return res.end();
      }
      fs.writeFileSync(path.join(dataDir, name), body);
      bump(name);
      res.writeHead(201);
      return res.end();
    }
    if (name && (req.method === 'GET' || req.method === 'HEAD')) {
      const onDisk = [path.join(dataDir, name), path.join(siteDir, name)].find((candidate) => fs.existsSync(candidate));
      if (onDisk) {
        const stat = fs.statSync(onDisk);
        res.writeHead(200, {
          'content-type': TYPES[path.extname(name)] ?? 'application/octet-stream', 'cache-control': 'no-store', etag: etag(name),
          'last-modified': stat.mtime.toUTCString(), 'content-length': stat.size,
        });
        return res.end(req.method === 'HEAD' ? undefined : fs.readFileSync(onDisk));
      }
    }
    // The site's address is the file inside the folder; the bare addresses lead there.
    if (pathname === '/' || pathname === FOLDER || pathname === `${FOLDER}/`) {
      res.writeHead(302, { location: encodeURI(`${FOLDER}/calendar.html`) });
      return res.end();
    }
    res.writeHead(404, { 'content-type': 'text/plain; charset=utf-8' });
    res.end('לא נמצא');
  });

  return server;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const port = Number(process.argv[2] ?? 3300);
  const dataDir = path.resolve(process.env.FAKE_SP_DIR ?? path.join(root, 'sharepoint-demo'));
  createFakeSharePoint({ dataDir }).listen(port, () => {
    console.log(`האתר (בספריית SharePoint מדומה): http://127.0.0.1:${port}${encodeURI(FOLDER)}/calendar.html`);
    console.log(`או בקיצור: http://127.0.0.1:${port}`);
    console.log(`הקבצים נשמרים ב: ${dataDir}`);
  });
}
