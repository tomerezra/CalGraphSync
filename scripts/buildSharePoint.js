// Builds the file-only version of the site, to be uploaded to a SharePoint folder:
//   sharepoint/calendar.html    the whole site in one file (script and styles folded in)
//   sharepoint/calendar.aspx    the same file, for a SharePoint that downloads .html instead of showing it
//   sharepoint/multi-file/      the same site as separate files, should one large file be refused
// Run with: npm run build:sharepoint
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const built = path.join(root, 'dist-files');
const target = path.join(root, 'sharepoint');
const bin = (name) => path.join(root, 'node_modules', '.bin', process.platform === 'win32' ? `${name}.cmd` : name);
const run = (command, args) => execFileSync(command, args, { cwd: root, stdio: 'inherit' });

run(bin('tsc'), ['-p', 'client']);
run(bin('vite'), ['build', '--config', 'vite.files.config.ts', '--mode', 'files']);

const assets = fs.readdirSync(path.join(built, 'assets'));
const scripts = assets.filter((name) => name.endsWith('.js'));
const styles = assets.filter((name) => name.endsWith('.css'));
if (scripts.length !== 1 || styles.length !== 1) {
  throw new Error(`Expected one script and one stylesheet, found: ${assets.join(', ')}`);
}
const read = (name) => fs.readFileSync(path.join(built, 'assets', name), 'utf8');

// Inside an HTML page, a script ends at the first "</script" - even one inside a string.
const script = read(scripts[0]).replace(/<\/script/gi, '<\\/script').replace(/<!--/g, '<\\!--');
const style = read(styles[0]).replace(/<\/style/gi, '<\\/style');

let html = fs.readFileSync(path.join(built, 'index.html'), 'utf8');
const without = (pattern) => {
  if (!pattern.test(html)) throw new Error(`index.html does not contain ${pattern}`);
  html = html.replace(pattern, '');
};
without(/\s*<script type="module"[^>]*src="[^"]*"[^>]*><\/script>/);
without(/\s*<link rel="stylesheet"[^>]*>/);
// Function replacements: the code may contain "$&" and the like, which a plain string would expand.
html = html.replace('</head>', () => `  <style>${style}</style>\n  </head>`);
html = html.replace('</body>', () => `  <script type="module">${script}</script>\n  </body>`);

fs.mkdirSync(target, { recursive: true });
fs.writeFileSync(path.join(target, 'calendar.html'), html);
fs.writeFileSync(path.join(target, 'calendar.aspx'), html);

const multi = path.join(target, 'multi-file');
fs.rmSync(multi, { recursive: true, force: true });
fs.cpSync(built, multi, { recursive: true });
fs.renameSync(path.join(multi, 'index.html'), path.join(multi, 'calendar.html'));

const size = (file) => `${(fs.statSync(file).size / 1024 / 1024).toFixed(1)} MB`;
console.log(`\nנוצר: sharepoint/calendar.html (${size(path.join(target, 'calendar.html'))}) – קובץ אחד שמכיל את כל האתר.`);
console.log('הוראות: docs/sharepoint.md');
