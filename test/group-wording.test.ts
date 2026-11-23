// SharePoint version wording: the word "ענף" (and its forms - הענף, בענף, ענפים...) is replaced
// with "קבוצה" everywhere users can see it. The scan covers whole files (strings and comments) in
// client/src, except version.ts, whose old release notes keep their original wording.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, test } from 'node:test';

const SRC = fileURLToPath(new URL('../client/src/', import.meta.url));

function sourceFiles(dir: string): string[] {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) return sourceFiles(full);
    return /\.(ts|tsx|css|html)$/.test(entry.name) ? [full] : [];
  });
}

describe('wording: "קבוצה", never "ענף"', () => {
  test('no client/src file except version.ts contains "ענף" or "ענפ"', () => {
    const files = sourceFiles(SRC).filter((file) => path.basename(file) !== 'version.ts');
    assert.ok(files.length > 20, 'client/src files were not found');
    const hits = files.filter((file) => /ענף|ענפ/.test(fs.readFileSync(file, 'utf8')));
    assert.deepEqual(hits.map((file) => path.relative(SRC, file)), []);
  });
});
