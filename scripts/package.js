// Builds a self-contained release for a server without internet access: npm run package
// The zip holds the built site, the server and its libraries. The target machine needs only Node.js.
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const { name, version } = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const releaseDir = path.join(root, 'release');
const folder = `${name}-${version}`;
const staging = path.join(releaseDir, folder);
const npm = process.platform === 'win32' ? 'npm.cmd' : 'npm';
const run = (command, args, cwd) => execFileSync(command, args, { cwd, stdio: 'inherit' });

run(npm, ['run', 'build'], root);

fs.rmSync(releaseDir, { recursive: true, force: true });
fs.mkdirSync(path.join(staging, 'scripts'), { recursive: true });
for (const item of ['server', 'dist', 'docs', 'package.json', 'package-lock.json']) {
  fs.cpSync(path.join(root, item), path.join(staging, item), { recursive: true });
}
fs.copyFileSync(path.join(root, 'scripts', 'createAdmin.js'), path.join(staging, 'scripts', 'createAdmin.js'));

// Only what the server needs to run - no build or test tools.
run(npm, ['ci', '--omit=dev', '--no-audit', '--no-fund'], staging);

const zip = `${folder}.zip`;
if (process.platform === 'win32') {
  run('powershell', ['-Command', `Compress-Archive -Path '${folder}' -DestinationPath '${zip}'`], releaseDir);
} else {
  run('zip', ['-qr', zip, folder], releaseDir);
}
const megabytes = (fs.statSync(path.join(releaseDir, zip)).size / 1024 / 1024).toFixed(1);
console.log(`\nנוצר: release/${zip} (${megabytes} MB). הוראות התקנה: docs/install.md`);
