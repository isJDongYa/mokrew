import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { createInstaller } from '../scripts/release-installers.mjs';
import { fileAssociations } from '../scripts/file-associations.mjs';
import { cliNames } from '../scripts/cli-registration.mjs';

const version = '0.5.0';
const selections = [['xlsx'], ['docx', 'pptx', 'pdf'], []];
const hasTool = (file, arg) => spawnSync(file, [arg]).status === 0;

// Build real containers with inert files. Native install/upgrade tests run
// separately and must use a release signed for the target, never these fixtures.
function sample(t, platform, formats) {
  const stage = mkdtempSync(join(tmpdir(), 'mokrew package $-'));
  t.after(() => rmSync(stage, { recursive: true, force: true }));
  const app = join(stage, 'program');
  mkdirSync(join(app, 'bin'), { recursive: true });
  for (const file of [...cliNames.map(name => 'bin/' + name),
    ...(platform === 'linux' ? ['chrome-sandbox', 'mokrew'] : ['mokrew.exe'])]) {
    writeFileSync(join(app, file), 'fixture', { mode: 0o755 });
  }
  return { app, stage, version, target: { platform, arch: 'x64' }, associations: fileAssociations({ browser: true, formats }) };
}

test('installer rejects unsupported targets and missing sandbox before consuming input', t => {
  const source = sample(t, 'linux', []);
  assert.throws(() => createInstaller({ ...source, target: { platform: 'unknown', arch: 'x64' } }), /Mokrew/);
  rmSync(join(source.app, 'chrome-sandbox'));
  assert.throws(() => createInstaller(source));
  assert.ok(existsSync(source.app));
});

test('NSIS compiles per-installation associations, update and removal with a spaced build path', {
  skip: !hasTool(process.env.MOKREW_MAKENSIS || 'makensis', '-VERSION'),
}, t => {
  for (const formats of selections) {
    const source = sample(t, 'win32', formats);
    const installer = createInstaller(source);
    assert.equal(readFileSync(installer, 'ascii').slice(0, 2), 'MZ');
    const program = readFileSync(join(source.stage, 'installer.nsi'), 'utf8');
    const types = [...program.matchAll(/WriteRegStr HKCU "[^"]+SupportedTypes" "([^"]+)"/gu)].map(match => match[1]);
    assert.deepEqual(types, source.associations.windowsOpenWithExtensions);
    for (const key of ['docx', 'xlsx', 'pptx', 'pdf']) assert.equal(types.includes('.' + key), formats.includes(key));
    assert.equal(program.match(/EnumRegValue /gu)?.length, 2);
    assert.ok(program.includes('Rename "$INSTDIR\\app" "$PreviousApp"'));
    assert.ok(program.indexOf('Rename "$INSTDIR\\app" "$PreviousApp"') < program.indexOf('File /r'));
    assert.ok(program.includes('Rename "$PreviousApp" "$INSTDIR\\app"'));
  }
});

test('Debian archive carries executable launchers, owned sandbox and only selected associations', {
  skip: !hasTool('dpkg-deb', '--version'),
}, t => {
  for (const formats of selections) {
    const source = sample(t, 'linux', formats);
    const file = createInstaller(source);
    const read = (...args) => execFileSync('dpkg-deb', args, { encoding: 'utf8' });
    assert.equal(read('--field', file, 'Architecture').trim(), 'amd64');
    assert.equal(read('--field', file, 'Version').trim(), version);
    assert.match(read('--contents', file), /^-rwsr-xr-x root\/root\s+.*\.\/opt\/mokrew\/chrome-sandbox$/mu);
    const root = join(source.stage, 'inspect');
    read('--extract', file, root);
    const desktop = readFileSync(join(root, 'usr/share/applications/mokrew.desktop'), 'utf8');
    assert.ok(desktop.includes('Exec=/opt/mokrew/mokrew -- %F\n'));
    assert.equal(desktop.match(/^MimeType=(.*)$/mu)?.[1], source.associations.linuxOpenWithMimes);
    assert.equal(desktop.includes('application/pdf;'), formats.includes('pdf'));
    for (const name of cliNames) {
      const launcher = readFileSync(join(root, 'usr/bin', name), 'utf8');
      assert.equal(launcher, '#!/bin/sh\nexec /opt/mokrew/bin/' + name + ' "$@"\n');
    }
  }
});
