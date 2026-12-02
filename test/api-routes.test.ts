// SharePoint version only (code scan finding 22): every request the screens send through
// client/src/api.ts reaches an address the in-browser API answers (client/src/files/backend.ts),
// with the same method - so a mistyped address is caught here, not only in the browser. And the
// other way: every address the in-browser API answers is asked for by api.ts.
// api.ts itself cannot run under Node (it reads Vite's import.meta.env), so both files are read as text:
// each `request(method, url)` of api.ts, and each `route(method, /pattern/)` of backend.ts, matched the
// way backend.ts matches them (the address without "/api" and without its query).
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { readSource } from './source.ts';

/** The index just past the string or template literal that starts at `at` (templates with ${...} inside them too). */
function skipLiteral(text: string, at: number): number {
  const quote = text[at];
  let i = at + 1;
  while (i < text.length && text[i] !== quote) {
    if (text[i] === '\\') i += 2;
    else if (quote === '`' && text.startsWith('${', i)) i = skipBalanced(text, i + 1);
    else i += 1;
  }
  return i + 1;
}

/** The index just past the bracket that closes the one at `at` (strings and templates skipped). */
function skipBalanced(text: string, at: number): number {
  const close: Record<string, string> = { '(': ')', '{': '}', '[': ']', '<': '>' };
  const stack = [close[text[at]]];
  let i = at + 1;
  while (i < text.length && stack.length) {
    const char = text[i];
    if (char === "'" || char === '"' || char === '`') {
      i = skipLiteral(text, i);
      continue;
    }
    if (char === '=' && text[i + 1] === '>') i += 1; // an arrow is not a closing ">"
    else if (char in close && (char !== '<' || stack[stack.length - 1] === '>')) stack.push(close[char]);
    else if (char === stack[stack.length - 1]) stack.pop();
    i += 1;
  }
  return i;
}

/** The first two arguments of the call whose "(" is at `at`, as source text. */
function firstTwoArgs(text: string, at: number) {
  const args: string[] = [];
  let start = at + 1;
  let i = start;
  while (args.length < 2) {
    const char = text[i];
    if (char === "'" || char === '"' || char === '`') i = skipLiteral(text, i);
    else if (char === '(' || char === '{' || char === '[') i = skipBalanced(text, i);
    else if (char === ',' || char === ')') {
      args.push(text.slice(start, i).trim());
      if (char === ')') break;
      start = i + 1;
      i += 1;
    } else i += 1;
  }
  return args;
}

/** Sample values for the parts of an address that are not fixed ("x1" for an id). */
const SAMPLES: Record<string, string[]> = { decision: ['approve', 'reject'] };

/** The addresses a URL argument can make: each ${...} given a sample; a ${...} that adds a query left out; the query cut off. */
function addressesOf(arg: string): string[] {
  if (arg.startsWith("'")) return [arg.slice(1, -1).split('?')[0]];
  assert.ok(arg.startsWith('`'), `an address that is not a literal: ${arg}`);
  let paths = [''];
  let i = 1;
  while (i < arg.length - 1) {
    if (arg.startsWith('${', i)) {
      const end = skipBalanced(arg, i + 1);
      const expression = arg.slice(i + 2, end - 1).trim();
      // A query, or an optional query (`${shown ? `?${shown}` : ''}`): not part of the path.
      const values = /['`]\?/.test(expression) ? [''] : SAMPLES[expression] ?? ['x1'];
      paths = paths.flatMap((path) => values.map((value) => path + value));
      i = end;
    } else {
      paths = paths.map((path) => path + arg[i]);
      i += 1;
    }
  }
  return paths.map((path) => path.split('?')[0]);
}

const api = readSource('api.ts');
const backend = readSource('files/backend.ts');

/** Every request of api.ts: its methods (one, or two for `dryRun ? 'GET' : 'POST'`) and its addresses. */
const calls = [...api.matchAll(/\brequest(?=[<(])/g)]
  .map((found) => {
    let at = found.index! + 'request'.length;
    if (api[at] === '<') at = skipBalanced(api, at);
    const [method, url] = firstTwoArgs(api, at);
    return { method, url, line: api.slice(0, found.index).split('\n').length };
  })
  // The definition `async function request<T>(method: string, url: string, ...)` itself.
  .filter(({ method }) => !/^\w+: /.test(method));

/** Every address the in-browser API answers: its method and pattern (on the address without "/api"). */
const routes = [...backend.matchAll(/route\('(GET|POST|PUT|DELETE)', \/(\^.*?\$)\/\)/g)].map(([, method, pattern]) => ({
  method,
  pattern: new RegExp(pattern.replace(/\\\//g, '/')),
}));

describe('api.ts and the in-browser API agree on every address (SharePoint version)', () => {
  test('the two lists were read', () => {
    assert.ok(calls.length >= 80, `requests found in api.ts: ${calls.length}`);
    assert.ok(routes.length >= 80, `routes found in backend.ts: ${routes.length}`);
    for (const { method, url } of calls) {
      assert.match(method, /^(?:'(?:GET|POST|PUT|DELETE)'|\w+ \? '(?:GET|POST|PUT|DELETE)' : '(?:GET|POST|PUT|DELETE)')$/, `method of ${url}`);
      assert.match(url, /^['`]\/api\//, `address ${url}`);
    }
  });

  test('every request of api.ts reaches a route of the same method', () => {
    const unanswered: string[] = [];
    for (const { method, url, line } of calls) {
      for (const verb of method.match(/GET|POST|PUT|DELETE/g)!) {
        for (const address of addressesOf(url)) {
          const path = address.replace(/^\/api/, '');
          if (!routes.some((route) => route.method === verb && route.pattern.test(path))) unanswered.push(`api.ts:${line} ${verb} ${address}`);
        }
      }
    }
    assert.deepEqual(unanswered, []);
  });

  test('every route of the in-browser API is asked for by api.ts', () => {
    const sent = calls.flatMap(({ method, url }) =>
      method.match(/GET|POST|PUT|DELETE/g)!.flatMap((verb) => addressesOf(url).map((address) => ({ verb, path: address.replace(/^\/api/, '') }))));
    const unused = routes.filter((route) => !sent.some(({ verb, path }) => verb === route.method && route.pattern.test(path)));
    assert.deepEqual(unused.map((route) => `${route.method} ${route.pattern.source}`), []);
  });

  test('the two addresses api.ts uses without request(): the export link and the import send() - server version only, answered by the server', () => {
    // Every "/api/..." in api.ts that is not the address of a request(): exactly these two.
    const others = [...api.matchAll(/(?:link\.href = |send<[^>]*>\()(['`]\/api\/[^'`?$]*)/g)].map((found) => found[1].slice(1));
    assert.deepEqual(others, ['/api/export', '/api/import']);
    const all = [...api.matchAll(/['`](\/api\/[^'`?$]*)/g)].map((found) => found[1]);
    const viaRequest = calls.flatMap(({ url }) => addressesOf(url).map((address) => address.replace(/x1.*$/, '')));
    const outside = all.filter((address) => !viaRequest.some((sent) => sent === address || address.startsWith(sent)));
    assert.deepEqual([...new Set(outside)], ['/api/export', '/api/import']);
    // The export link: in exportEvents, the server version's header button only (the SharePoint version exports from the settings).
    const exportEvents = api.slice(api.indexOf('export function exportEvents('), api.indexOf('export interface ExcelExportChoice'));
    assert.match(exportEvents, /link\.href = `\/api\/export\?\$\{filterParams\(filters\)\}`;/);
    assert.match(api, /export async function exportExcel\(choice: ExcelExportChoice\) \{\s*const file = await \(await local\(\)\)\.backend\.exportFile\(choice\);/);
    // The import: the SharePoint version reads the file in the browser; only the server version send()s it, as POST.
    assert.match(api, /FILE_ONLY\s*\? \(await local\(\)\)\.backend\.importFile\(await file\.arrayBuffer\(\), dryRun\)\s*: send<ImportReport>\(`\/api\/import\$\{dryRun \? '\?dryRun=1' : ''\}`, \{\s*method: 'POST',/);
    // Not routes of the in-browser API (so never sent in the SharePoint version) ...
    for (const path of ['/export', '/import']) assert.ok(!routes.some((route) => route.pattern.test(path)), path);
    // ... but answered by the server: GET /api/export and POST /api/import (its transfer routes, under "/api").
    const app = fs.readFileSync(new URL('../server/app.js', import.meta.url), 'utf8');
    assert.match(app, /app\.use\('\/api', transferRouter\(/);
    const transfer = fs.readFileSync(new URL('../server/routes/transfer.js', import.meta.url), 'utf8');
    assert.match(transfer, /router\.get\('\/export',/);
    assert.match(transfer, /router\.post\(\s*'\/import',/);
  });

  test('the parsing itself: a sample per kind of address', () => {
    assert.deepEqual(addressesOf("'/api/events?internal=1'"), ['/api/events']);
    assert.deepEqual(addressesOf('`/api/layers/${id}${withEvents ? \'?withEvents=1\' : \'\'}`'), ['/api/layers/x1']);
    assert.deepEqual(addressesOf('`/api/changes${shown ? `?${shown}` : \'\'}`'), ['/api/changes']);
    assert.deepEqual(addressesOf('`/api/requests/${id}/${decision}`'), ['/api/requests/x1/approve', '/api/requests/x1/reject']);
    assert.deepEqual(addressesOf('`/api/stays/${stay.id}?version=${stay.version}`'), ['/api/stays/x1']);
    // A typo is caught: no route answers it.
    const path = '/evnts/x1';
    assert.ok(!routes.some((route) => route.method === 'GET' && route.pattern.test(path)));
  });
});
