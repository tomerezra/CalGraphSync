// The stand-in SharePoint library (scripts/fakeSharePoint.js) used by the tests: like the real
// one, it receives a whole save before checking its version mark and committing it, so two saves
// based on the same version can never both get through.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { describe, test } from 'node:test';
import { createFakeSharePoint, FOLDER, WEB } from '../scripts/fakeSharePoint.js';

const NAME = 'calendar-race.txt';

/** Sends one request whose body arrives in two parts, ~50ms apart. Resolves with the status. */
function slowRequest(port: number, method: string, url: string, headers: Record<string, string>, parts: [string, string]) {
  return new Promise<number>((resolve, reject) => {
    const req = http.request({ host: '127.0.0.1', port, method, path: encodeURI(url), headers }, (res) => {
      res.resume();
      res.on('end', () => resolve(res.statusCode ?? 0));
    });
    req.on('error', reject);
    req.write(parts[0]);
    setTimeout(() => req.end(parts[1]), 50);
  });
}

async function withLibrary(options: Record<string, unknown>, run: (port: number, dataDir: string) => Promise<void>) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-fake-'));
  const server = createFakeSharePoint({ dataDir, options });
  await new Promise((resolve) => server.listen(0, () => resolve(undefined)));
  try {
    await run((server.address() as any).port, dataDir);
  } finally {
    await new Promise((resolve) => server.close(() => resolve(undefined)));
    await fs.rm(dataDir, { recursive: true, force: true });
  }
}

/** Creates the file and gives its version mark. */
async function created(port: number) {
  const base = `http://127.0.0.1:${port}${encodeURI(`${FOLDER}/${NAME}`)}`;
  assert.equal((await fetch(base, { method: 'PUT', body: 'first' })).status, 201);
  const mark = (await fetch(base, { method: 'HEAD' })).headers.get('etag');
  assert.ok(mark);
  return mark;
}

const outcome = (statuses: number[]) => [...statuses].sort().map((status) => (status >= 200 && status < 300 ? '2xx' : status));

describe('the stand-in SharePoint library: two saves on the same version at once', () => {
  test('plain PUT: exactly one is written, the other is refused (412)', async () => {
    await withLibrary({ rest: false }, async (port, dataDir) => {
      const mark = await created(port);
      const statuses = await Promise.all(['A', 'B'].map((who) =>
        slowRequest(port, 'PUT', `${FOLDER}/${NAME}`, { 'If-Match': mark }, [`${who}-part1 `, `${who}-part2`])));
      assert.deepEqual(outcome(statuses), ['2xx', 412]);
      const kept = await fs.readFile(path.join(dataDir, NAME), 'utf8');
      assert.ok(['A-part1 A-part2', 'B-part1 B-part2'].includes(kept), kept);
    });
  });

  test('REST $value PUT: exactly one is written, the other is refused (412)', async () => {
    await withLibrary({}, async (port, dataDir) => {
      const mark = await created(port);
      const url = `${WEB}/_api/web/GetFileByServerRelativeUrl('${FOLDER}/${NAME}')/$value`;
      const headers = { 'If-Match': mark, 'X-HTTP-Method': 'PUT', 'X-RequestDigest': 'fake-form-digest' };
      const statuses = await Promise.all(['A', 'B'].map((who) =>
        slowRequest(port, 'POST', url, headers, [`${who}-part1 `, `${who}-part2`])));
      assert.deepEqual(outcome(statuses), ['2xx', 412]);
      const kept = await fs.readFile(path.join(dataDir, NAME), 'utf8');
      assert.ok(['A-part1 A-part2', 'B-part1 B-part2'].includes(kept), kept);
    });
  });
});
