// Reading and writing files in the SharePoint folder the site itself sits in, straight from the
// browser and in the name of whoever is browsing. There is no server of our own.
//
// SharePoint installations differ, and this cannot be tried against the real one in advance, so
// every operation has fallbacks: the REST interface first, then a plain PUT/GET of the file's
// address. What was tried and how it went is kept in `log`, to be shown on the diagnostics screen.

export interface StoredFile {
  text: string;
  /** SharePoint's version mark for the file, when it could be had. */
  etag: string | null;
}

export class StorageError extends Error {
  status: number;

  constructor(message: string, status = 0) {
    super(message);
    this.status = status;
  }
}

interface Reply {
  status: number;
  ok: boolean;
  text: string;
  json: any;
  etag: string | null;
}

const NOT_FOUND = /FileNotFound|File Not Found|-2147024894|-2130575338|does not exist|cannot find/i;
const DIGEST_LIFETIME_MS = 10 * 60 * 1000;

export class FolderStorage {
  /** Recent requests and their outcome, newest last. */
  log: string[] = [];

  private folderUrl: string;
  private folderPath: string;
  private origin: string;
  private doFetch: typeof fetch;
  /** The SharePoint site address, null when there is no REST interface, undefined until looked for. */
  private web: string | null | undefined;
  private digest = '';
  private digestAt = 0;
  private strict: Promise<boolean> | undefined;
  /** Whether a saved file is left checked out and must be checked in; undefined until seen. */
  private checkOutRequired: boolean | undefined;
  /** The page was opened as a file on the computer, not from SharePoint: there is nowhere to save. */
  private fromDisk: boolean;

  /** `folderUrl` is the full address of the folder, e.g. https://portal/sites/x/Documents/Calendar */
  constructor(folderUrl: string, doFetch: typeof fetch = (...args) => fetch(...args)) {
    const url = new URL(folderUrl.replace(/\/$/, ''));
    this.folderUrl = url.origin + url.pathname;
    this.folderPath = decodeURIComponent(url.pathname);
    this.origin = url.origin;
    this.fromDisk = url.protocol === 'file:';
    this.doFetch = doFetch;
  }

  /** A short description of how the folder is being reached, for the diagnostics screen. */
  describe() {
    if (this.web === undefined) return 'עדיין לא נבדק';
    return this.web ? `SharePoint REST (${this.web})` : 'קריאה וכתיבה ישירה של קבצים (ללא REST)';
  }

  private note(line: string) {
    this.log.push(`${new Date().toISOString().slice(11, 19)} ${line}`);
    if (this.log.length > 60) this.log.shift();
  }

  private async call(method: string, url: string, init: { headers?: Record<string, string>; body?: BodyInit } = {}): Promise<Reply> {
    if (this.fromDisk) {
      throw new StorageError(
        'הקובץ נפתח ישירות מהמחשב, ולכן אין לו איפה לשמור נתונים. האתר עובד רק כשפותחים אותו מתוך התיקייה ב-SharePoint (בכתובת שמתחילה ב-http).',
      );
    }
    const headers: Record<string, string> = { Accept: 'application/json;odata=verbose', ...init.headers };
    let response: Response;
    try {
      response = await this.doFetch(url, { method, headers, body: init.body, credentials: 'same-origin', cache: 'no-store' });
    } catch (error) {
      this.note(`${method} ${this.short(url)} -> ${(error as Error).message}`);
      throw new StorageError('אין תקשורת עם SharePoint. יש לבדוק את החיבור לרשת ולנסות שוב.');
    }
    const text = await response.text();
    let json: any = null;
    try {
      json = JSON.parse(text);
    } catch {
      // Not JSON: file content, or an error page.
    }
    this.note(`${method} ${this.short(url)} -> ${response.status}`);
    return { status: response.status, ok: response.ok, text, json, etag: response.headers.get('etag') };
  }

  private short(url: string) {
    return decodeURIComponent(url.replace(this.origin, '')).slice(0, 140);
  }

  private quote(path: string) {
    return `'${encodeURIComponent(path.replace(/'/g, "''"))}'`;
  }

  private fileApi(name: string) {
    return `${this.web}/_api/web/GetFileByServerRelativeUrl(${this.quote(`${this.folderPath}/${name}`)})`;
  }

  private fileUrl(name: string) {
    return `${this.folderUrl}/${encodeURIComponent(name)}`;
  }

  /** Finds the SharePoint site this folder belongs to, by asking each level above it. */
  private async connect() {
    if (this.web !== undefined) return;
    const parts = new URL(this.folderUrl).pathname.split('/').filter(Boolean);
    for (let depth = parts.length; depth >= 0; depth--) {
      const base = this.origin + (depth ? `/${parts.slice(0, depth).join('/')}` : '');
      const reply = await this.call('POST', `${base}/_api/contextinfo`).catch(() => null);
      const info = reply?.json?.d?.GetContextWebInformation ?? reply?.json;
      if (reply?.ok && info?.FormDigestValue) {
        this.web = String(info.WebFullUrl ?? base).replace(/\/$/, '');
        this.digest = info.FormDigestValue;
        this.digestAt = Date.now();
        return;
      }
    }
    this.web = null;
  }

  /** SharePoint accepts changes only with a recent "form digest"; they expire after a while. */
  private async freshDigest(force = false) {
    if (!this.web) return;
    if (!force && Date.now() - this.digestAt < DIGEST_LIFETIME_MS) return;
    const reply = await this.call('POST', `${this.web}/_api/contextinfo`);
    const info = reply.json?.d?.GetContextWebInformation ?? reply.json;
    if (reply.ok && info?.FormDigestValue) {
      this.digest = info.FormDigestValue;
      this.digestAt = Date.now();
    }
  }

  private async etagOf(name: string): Promise<string | null> {
    if (!this.web) return null;
    const reply = await this.call('GET', `${this.fileApi(name)}?$select=ETag`).catch(() => null);
    const d = reply?.json?.d ?? reply?.json;
    return (reply?.ok && (d?.ETag ?? d?.__metadata?.etag)) || null;
  }

  /** The file's current version mark, without fetching its content. Null when it cannot be had. */
  async etag(name: string): Promise<string | null> {
    await this.connect();
    if (this.web) return this.etagOf(name);
    const reply = await this.call('HEAD', `${this.fileUrl(name)}?nocache=${Date.now()}`).catch(() => null);
    return reply?.ok ? reply.etag : null;
  }

  /**
   * The version marks of all the files in the folder, by name, in a single request - so that
   * looking for changes costs one request however many files there are. Null when it cannot be
   * had (no REST interface); then each file is asked about on its own.
   */
  async etags(): Promise<Map<string, string> | null> {
    await this.connect();
    if (!this.web) return null;
    const url = `${this.web}/_api/web/GetFolderByServerRelativeUrl(${this.quote(this.folderPath)})/Files?$select=Name,ETag`;
    const reply = await this.call('GET', url).catch(() => null);
    const rows = reply?.json?.d?.results ?? reply?.json?.value;
    if (!reply?.ok || !Array.isArray(rows)) return null;
    return new Map(rows.map((row: any) => [String(row.Name), String(row.ETag ?? row.__metadata?.etag ?? '')]));
  }

  /**
   * Whether this SharePoint really refuses a save that is based on an old version of a file.
   * Found out once, by trying it on a small scratch file. When it does, two people can never
   * overwrite each other; when it does not, the database takes extra care instead.
   */
  refusesStaleSaves(): Promise<boolean> {
    this.strict ??= (async () => {
      const probe = 'calendar-probe.txt';
      try {
        await this.write(probe, `probe ${Date.now()}`);
        const mark = await this.etag(probe);
        if (!mark) return false;
        if ((await this.write(probe, 'second', mark)) !== 'ok') return false;
        const refused = (await this.write(probe, 'third - must be refused', mark)) === 'conflict';
        this.note(`stale saves are ${refused ? 'refused' : 'NOT refused'} by this SharePoint`);
        return refused;
      } catch {
        return false;
      }
    })();
    return this.strict;
  }

  /** The file's content, or null when there is no such file. */
  async read(name: string): Promise<StoredFile | null> {
    await this.connect();
    if (this.web) {
      const [content, etag] = await Promise.all([
        this.call('GET', `${this.fileApi(name)}/$value`, { headers: { Accept: '*/*' } }),
        this.etagOf(name),
      ]);
      if (content.ok) return { text: content.text, etag };
      if (content.status === 404 || NOT_FOUND.test(content.text)) return null;
      // Anything else: fall through to the file's plain address.
    }
    const plain = await this.call('GET', `${this.fileUrl(name)}?nocache=${Date.now()}`, { headers: { Accept: '*/*' } });
    if (plain.status === 404 || plain.status === 410) return null;
    if (!plain.ok) throw this.failure('הקריאה מ-SharePoint נכשלה', plain);
    return { text: plain.text, etag: plain.etag };
  }

  /**
   * Saves the file. With `ifMatch` (the mark from `read`), SharePoint is asked to refuse the save
   * if the file changed in the meantime; then 'conflict' is returned and nothing was written.
   * Not every installation honours that, so callers must not rely on it alone.
   */
  async write(name: string, text: string, ifMatch: string | null = null): Promise<'ok' | 'conflict'> {
    await this.connect();
    const body = () => new Blob([text], { type: 'text/plain;charset=utf-8' });
    let last: Reply | null = null;

    if (this.web) {
      for (const retry of [false, true]) {
        await this.freshDigest(retry);
        const digest = { 'X-RequestDigest': this.digest };

        if (ifMatch) {
          last = await this.call('POST', `${this.fileApi(name)}/$value`, {
            headers: { ...digest, 'X-HTTP-Method': 'PUT', 'If-Match': ifMatch },
            body: body(),
          });
          if (last.ok) return this.afterSave(name);
          if (last.status === 412 || last.status === 409) return 'conflict';
        }
        if (!last || last.status !== 403) {
          const folder = `${this.web}/_api/web/GetFolderByServerRelativeUrl(${this.quote(this.folderPath)})`;
          last = await this.call('POST', `${folder}/Files/add(url=${this.quote(name)},overwrite=true)`, {
            headers: digest,
            body: body(),
          });
          if (last.ok) return this.afterSave(name);
        }
        if (last.status === 423) throw this.locked();
        // 403 is what an expired digest looks like: try once more with a new one.
        if (last.status !== 403) break;
      }
    }

    // The older way: send the file straight to its address.
    const headers: Record<string, string> = {};
    if (this.digest) headers['X-RequestDigest'] = this.digest;
    if (ifMatch && !this.web) headers['If-Match'] = ifMatch;
    const put = await this.call('PUT', this.fileUrl(name), { headers, body: body() });
    if (put.ok) return 'ok';
    if (put.status === 412) return 'conflict';
    if (put.status === 423) throw this.locked();
    throw this.failure('השמירה ל-SharePoint נכשלה', last && last.status !== 404 ? last : put);
  }

  // In a library that requires check-out, a new version stays private to its author until it is
  // checked in - so nobody else would see the save. Check it in when that is the case.
  // Asked after the first save only: once a saved file turns out not to be left checked out, the
  // library does not require check-out, and asking again on every save would only slow it down.
  private async afterSave(name: string): Promise<'ok'> {
    if (this.checkOutRequired === false) return 'ok';
    const reply = await this.call('GET', `${this.fileApi(name)}?$select=CheckOutType`).catch(() => null);
    const type = (reply?.json?.d ?? reply?.json)?.CheckOutType;
    // 2 means "not checked out".
    if (reply?.ok && type === 2) this.checkOutRequired = false;
    if (reply?.ok && type !== undefined && type !== 2) {
      this.checkOutRequired = true;
      await this.call('POST', `${this.fileApi(name)}/checkin(comment='',checkintype=0)`, {
        headers: { 'X-RequestDigest': this.digest },
      }).catch(() => null);
    }
    return 'ok';
  }

  /** Moves a file to the recycle bin. Best effort: an old backup left behind harms nothing. */
  async remove(name: string) {
    await this.connect();
    if (!this.web) return;
    await this.freshDigest();
    await this.call('POST', `${this.fileApi(name)}/recycle()`, { headers: { 'X-RequestDigest': this.digest } }).catch(() => null);
  }

  private locked() {
    return new StorageError('קובץ הנתונים נעול כרגע (ייתכן שמישהו פתח אותו ב-SharePoint). יש לנסות שוב בעוד רגע.', 423);
  }

  private failure(what: string, reply: Reply) {
    const reason =
      reply.status === 401 || reply.status === 403
        ? 'אין הרשאה. נדרשת הרשאת עריכה לתיקייה ב-SharePoint.'
        : `קוד ${reply.status}.`;
    const detail = String(reply.json?.error?.message?.value ?? reply.text).replace(/\s+/g, ' ').slice(0, 200);
    this.note(`FAILED: ${detail}`);
    return new StorageError(`${what}: ${reason}`, reply.status);
  }
}
