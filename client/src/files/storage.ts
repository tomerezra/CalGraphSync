// Reading and writing files in the SharePoint folder the site itself sits in, straight from the
// browser and in the name of whoever is browsing. There is no server of our own.
//
// SharePoint installations differ, and this cannot be tried against the real one in advance, so
// every operation has fallbacks: the REST interface first, then a plain PUT/GET of the file's
// address. What was tried and how it went is kept in `log`, to be shown on the diagnostics screen.

import { israelFileStamp } from '../dates.ts';

export interface StoredFile {
  text: string;
  /** SharePoint's version mark for the file, when it could be had. */
  etag: string | null;
  /** The text as JSON, when it is JSON - read once here, so that it is not read again (see dataDecode.ts). */
  json?: unknown;
}

/** A file in the folder, as listed. */
export interface FileInfo {
  name: string;
  etag: string;
  /** ISO timestamp of the last save; "" when it could not be had. */
  modified: string;
  /** Bytes; 0 when it could not be had. */
  size: number;
}

export class StorageError extends Error {
  status: number;
  /**
   * SharePoint could not be reached at all (no answer). Only this kind of failure may be passed
   * by as "not confirmed yet" once a save was written (see Database.save) - unlike an answer that
   * refuses (4xx/5xx) or a file that cannot be read, which have status 0 too when there is no code.
   */
  network: boolean;

  constructor(message: string, status = 0, network = false) {
    super(message);
    this.status = status;
    this.network = network;
  }
}

/**
 * SharePoint answered a file read with a page instead of the file - a sign-in page after the
 * connection expired, or an error page: the answer is not JSON (a data file always is) and was
 * redirected elsewhere or came as HTML (see isPage). Treated as "could not be read", like no
 * connection - never taken for a damaged file, so nothing is written over it.
 */
export class SignedOutError extends StorageError {
  constructor() {
    super('ייתכן שפג תוקף החיבור ל-SharePoint; יש לרענן את העמוד.', 401, false);
  }
}

interface Reply {
  status: number;
  ok: boolean;
  text: string;
  json: any;
  /** Whether the text is JSON (`json` holds it; null may be either). */
  isJson: boolean;
  etag: string | null;
  /** The Last-Modified and Content-Length headers, for a file asked about without REST. */
  modified: string | null;
  length: string | null;
  /** The answer came from another address than the one asked (redirected, say to a sign-in page). */
  moved: boolean;
  /** The Content-Type header. */
  type: string;
}

/** The address's origin and path, decoded, so that two spellings of the same address compare equal. */
const place = (url: string) => {
  try {
    const parsed = new URL(url);
    return parsed.origin + decodeURIComponent(parsed.pathname);
  } catch {
    return url;
  }
};

/**
 * Whether a file read was answered with a page instead of the file (see SignedOutError): not JSON
 * (every data file is), and redirected (or from another address) or served as HTML. Not JSON with
 * neither sign - say, a file whose text starts with "<" served as the file - is the file itself,
 * damaged (see Database.loadFiles); JSON is the file, even after a redirect.
 */
const isPage = (reply: Reply) => !reply.isJson && (reply.moved || /text\/html/i.test(reply.type));

const NOT_FOUND = /FileNotFound|File Not Found|-2147024894|-2130575338|does not exist|cannot find/i;
const DIGEST_LIFETIME_MS = 10 * 60 * 1000;
/** A folder listing longer than this many pages is not relied on. */
const MAX_PAGES = 50;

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
    // The time of day in Israel, with seconds.
    this.log.push(`${israelFileStamp(new Date()).slice(11).replace(/-/g, ':')} ${line}`);
    if (this.log.length > 60) this.log.shift();
  }

  /** A line of your own on the diagnostics screen (say, a summary of many quiet requests). */
  remark(line: string) {
    this.note(line);
  }

  /** `quiet`: an answer of "not found" is expected, and is not written to the log. */
  private async call(
    method: string, url: string, init: { headers?: Record<string, string>; body?: BodyInit; quiet?: boolean } = {},
  ): Promise<Reply> {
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
      throw new StorageError('אין תקשורת עם SharePoint. יש לבדוק את החיבור לרשת ולנסות שוב.', 0, true);
    }
    const text = await response.text();
    let json: any = null;
    let isJson = false;
    try {
      json = JSON.parse(text);
      isJson = true;
    } catch {
      // Not JSON: file content, or an error page.
    }
    if (!(init.quiet && (response.status === 404 || response.status === 410))) this.note(`${method} ${this.short(url)} -> ${response.status}`);
    const moved = response.redirected || (!!response.url && place(response.url) !== place(url));
    return {
      status: response.status, ok: response.ok, text, json, isJson, etag: response.headers.get('etag'),
      modified: response.headers.get('last-modified'), length: response.headers.get('content-length'),
      moved, type: response.headers.get('content-type') ?? '',
    };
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
   * The files in the folder - name, version mark, when last saved and size - in a single request,
   * so that looking for changes costs one request however many files there are. Null when it
   * cannot be had (no REST interface); then each file is asked about on its own.
   */
  async list(): Promise<FileInfo[] | null> {
    await this.connect();
    if (!this.web) return null;
    const folder = `${this.web}/_api/web/GetFolderByServerRelativeUrl(${this.quote(this.folderPath)})`;
    const files: FileInfo[] = [];
    // A long listing may come in pages, each naming the address of the next.
    let url: string | null = `${folder}/Files?$select=Name,ETag,TimeLastModified,Length`;
    for (let page = 0; url && page < MAX_PAGES; page++) {
      const reply: Reply | null = await this.call('GET', url).catch(() => null);
      const rows = reply?.json?.d?.results ?? reply?.json?.value;
      if (!reply?.ok || !Array.isArray(rows)) return null;
      for (const row of rows) {
        files.push({
          name: String(row.Name),
          etag: String(row.ETag ?? row.__metadata?.etag ?? ''),
          modified: row.TimeLastModified ? String(row.TimeLastModified) : '',
          size: Number(row.Length) || 0,
        });
      }
      const next: unknown = reply.json?.d?.__next ?? reply.json?.['odata.nextLink'] ?? reply.json?.['@odata.nextLink'] ?? null;
      url = next ? new URL(String(next), this.web).href : null;
    }
    // Still more pages after MAX_PAGES: the listing is not whole, so it is not relied on.
    return url ? null : files;
  }

  /** The version marks of all the files in the folder, by name (see `list`). */
  async etags(): Promise<Map<string, string> | null> {
    const files = await this.list();
    return files && new Map(files.map((file) => [file.name, file.etag]));
  }

  /**
   * One file's details without its content, or null when there is no such file (or it cannot be
   * told). Without REST, from the headers of the file's plain address.
   */
  async info(name: string, quiet = false): Promise<FileInfo | null> {
    await this.connect();
    if (this.web) {
      const reply = await this.call('GET', `${this.fileApi(name)}?$select=Name,ETag,TimeLastModified,Length`, { quiet }).catch(() => null);
      const d = reply?.json?.d ?? reply?.json;
      if (!reply?.ok || !d) return null;
      return {
        name, etag: String(d.ETag ?? d.__metadata?.etag ?? ''), modified: d.TimeLastModified ? String(d.TimeLastModified) : '', size: Number(d.Length) || 0,
      };
    }
    const reply = await this.call('HEAD', `${this.fileUrl(name)}?nocache=${Date.now()}`, { quiet }).catch(() => null);
    if (!reply?.ok) return null;
    const modified = Date.parse(reply.modified ?? '');
    return { name, etag: reply.etag ?? '', modified: Number.isNaN(modified) ? '' : new Date(modified).toISOString(), size: Number(reply.length) || 0 };
  }

  /**
   * Whether the file is there: true, false only when SharePoint says there is no such file, and
   * null when it cannot be told (no connection, a server error, an unclear answer).
   */
  async exists(name: string): Promise<boolean | null> {
    await this.connect();
    const reply = this.web
      ? await this.call('GET', `${this.fileApi(name)}?$select=Name`, { quiet: true }).catch(() => null)
      : await this.call('HEAD', `${this.fileUrl(name)}?nocache=${Date.now()}`, { quiet: true }).catch(() => null);
    if (!reply) return null;
    if (reply.ok) return true;
    if (reply.status === 404 || reply.status === 410) return false;
    // SharePoint's REST interface tells of a missing file in its error message.
    if (this.web && NOT_FOUND.test(reply.text)) return false;
    return null;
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

  /**
   * The file's content, or null when there is no such file. A page instead of the file (a sign-in
   * or error page) throws SignedOutError.
   */
  async read(name: string): Promise<StoredFile | null> {
    await this.connect();
    if (this.web) {
      const [content, etag] = await Promise.all([
        this.call('GET', `${this.fileApi(name)}/$value`, { headers: { Accept: '*/*' } }),
        this.etagOf(name),
      ]);
      if (content.ok) return this.storedFile(name, content, etag);
      if (content.status === 404 || NOT_FOUND.test(content.text)) return null;
      // Anything else: fall through to the file's plain address.
    }
    const plain = await this.call('GET', `${this.fileUrl(name)}?nocache=${Date.now()}`, { headers: { Accept: '*/*' } });
    if (plain.status === 404 || plain.status === 410) return null;
    if (!plain.ok) throw this.failure('הקריאה מ-SharePoint נכשלה', plain);
    return this.storedFile(name, plain, plain.etag);
  }

  /** A file read, with its JSON as read once (see StoredFile.json). */
  private storedFile(name: string, reply: Reply, etag: string | null): StoredFile {
    const text = this.fileText(name, reply);
    return reply.isJson ? { text, etag, json: reply.json } : { text, etag };
  }

  /** The text of a file read, unless it is a page instead of the file (see SignedOutError). */
  private fileText(name: string, reply: Reply) {
    if (!isPage(reply)) return reply.text;
    this.note(`READ ${name}: a page instead of the file (${reply.moved ? 'redirected' : reply.type})`);
    throw new SignedOutError();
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
