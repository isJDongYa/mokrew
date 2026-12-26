/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { NtExecutable, NtExecutableResource, Resource } from 'resedit';
import { iconPng, macIcon, setWindowsIcon, windowsIcon } from '../scripts/app-icons.mjs';
import { macTargetTriple, nativeTarget, validateTarget } from '../scripts/native-target.mjs';
import { createInstaller } from '../scripts/release-installers.mjs';
import { fileAssociations } from '../scripts/file-associations.mjs';
import { checkHeader, nativeNotice, stripHeader } from '../scripts/license-headers.mjs';
import { cliNames } from '../scripts/cli-registration.mjs';

const { version } = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
const selections = [['xlsx'], ['docx', 'pptx', 'pdf'], []];
const hasTool = (file, arg) => spawnSync(file, [arg]).status === 0;

// Build real containers with inert files. Native install/upgrade tests run
// separately and must use a release signed for the target, never these fixtures.
function sample(t, platform, formats, arch = 'x64') {
  const stage = mkdtempSync(join(tmpdir(), 'mokrew 安装包 $-'));
  t.after(() => rmSync(stage, { recursive: true, force: true, maxRetries: 5 }));
  const app = join(stage, 'program');
  mkdirSync(join(app, 'bin'), { recursive: true });
  for (const file of [...cliNames.map(name => 'bin/' + name),
    ...(platform === 'linux' ? ['chrome-sandbox', 'mokrew'] : ['mokrew.exe'])]) {
    writeFileSync(join(app, file), 'fixture', { mode: 0o755 });
  }
  mkdirSync(join(app, 'resources/app'), { recursive: true });
  for (const file of ['NOTICE', 'LICENSE']) writeFileSync(join(app, 'resources/app', file), file + '\n');
  return { app, stage, version, target: { platform, arch }, associations: fileAssociations({ browser: true, formats }) };
}

test('only the five shipped platform pairs are accepted and local builds follow the host', () => {
  for (const platform of ['darwin', 'win32', 'linux']) {
    for (const arch of ['arm', 'ia32', 'arm64', 'x64']) {
      const target = { platform, arch };
      if (['darwin-arm64', 'darwin-x64', 'win32-x64', 'linux-x64', 'linux-arm64'].includes(platform + '-' + arch)) {
        assert.deepEqual(validateTarget(target), target);
      } else assert.throws(() => validateTarget(target), /Mokrew/);
    }
  }
  assert.deepEqual(nativeTarget(), { platform: process.platform, arch: process.arch });
});

test('macOS native helpers use Apple compiler targets for both Node architectures', () => {
  for (const minimum of ['12.0', '12.3']) {
    assert.equal(macTargetTriple('x64', minimum), 'x86_64-apple-macosx' + minimum);
    assert.equal(macTargetTriple('arm64', minimum), 'arm64-apple-macosx' + minimum);
  }
  assert.throws(() => macTargetTriple('ia32', '12.0'), /Mokrew/);
});

test('installer rejects unsupported targets and missing sandbox before consuming input', t => {
  const source = sample(t, 'linux', []);
  assert.throws(() => createInstaller({ ...source, target: { platform: 'unknown', arch: 'x64' } }), /Mokrew/);
  rmSync(join(source.app, 'chrome-sandbox'));
  assert.throws(() => createInstaller(source));
  assert.ok(existsSync(source.app));
});

test('macOS app icon includes standard and Retina renditions', { skip: process.platform !== 'darwin' }, t => {
  const stage = mkdtempSync(join(tmpdir(), 'mokrew icons '));
  t.after(() => rmSync(stage, { recursive: true, force: true }));
  const icon = join(stage, 'mokrew.icns');
  const extracted = join(stage, 'check.iconset');
  macIcon(stage, icon);
  execFileSync('/usr/bin/iconutil', ['-c', 'iconset', '-o', extracted, icon]);
  for (const size of [16, 32, 128, 256, 512]) {
    for (const scale of ['', '@2x']) assert.ok(existsSync(join(extracted, `icon_${size}x${size}${scale}.png`)));
  }
});

test('Windows application resources keep the original copyright alongside Mokrew', t => {
  const { app } = sample(t, 'win32', []);
  const file = join(app, 'mokrew.exe');
  const image = NtExecutable.createEmpty();
  const resources = NtExecutableResource.from(image);
  const lang = { lang: 1033, codepage: 1200 };
  Resource.IconGroupEntry.replaceIconsForResource(resources.entries, 1, lang.lang, [windowsIcon().icons[0].data]);
  Resource.VersionInfo.create(lang.lang, {}, [{ ...lang, values: { LegalCopyright: 'Upstream' } }])
    .outputToResourceEntries(resources.entries);
  resources.outputResource(image);
  writeFileSync(file, Buffer.from(image.generate()));
  setWindowsIcon(file);
  const installed = NtExecutableResource.from(NtExecutable.from(readFileSync(file)));
  const [info] = Resource.VersionInfo.fromEntries(installed.entries);
  assert.equal(info.getStringValues(lang).LegalCopyright, nativeNotice + ' Upstream');
});

test('NSIS compiles per-installation associations, update and removal with a spaced build path', {
  skip: !hasTool(process.env.MOKREW_MAKENSIS || 'makensis', '-VERSION'),
}, t => {
  for (const formats of selections) {
    const source = sample(t, 'win32', formats);
    const installer = createInstaller(source);
    const { entries } = NtExecutableResource.from(NtExecutable.from(readFileSync(installer)));
    const [versionInfo] = Resource.VersionInfo.fromEntries(entries);
    const [language] = versionInfo.getAllLanguagesForStringValues();
    assert.equal(versionInfo.getStringValues(language).LegalCopyright, nativeNotice);
    const [group] = Resource.IconGroupEntry.fromEntries(entries);
    const icons = group.getIconItemsFromEntries(entries);
    for (const size of [16, 20, 24, 32, 40, 48, 64, 128, 256]) {
      const expected = iconPng(size);
      assert.ok(icons.some(icon => Buffer.from(icon.bin).equals(expected)), `missing ${size}px installer icon`);
    }
    const program = readFileSync(join(source.stage, 'installer.nsi'), 'utf8');
    assert.match(program, /^UninstallIcon "mokrew\.ico"$/mu);
    const types = [...program.matchAll(/WriteRegStr HKCU "[^"]+SupportedTypes" "([^"]+)"/gu)].map(match => match[1]);
    assert.deepEqual(types, source.associations.windowsOpenWithExtensions);
    for (const key of ['docx', 'xlsx', 'pptx', 'pdf']) assert.equal(types.includes('.' + key), formats.includes(key));
    assert.equal(program.match(/EnumRegValue /gu)?.length, 2);
    const [setup, removal] = program.split('Section "Uninstall"');
    for (const section of [setup, removal]) {
      assert.ok(section.includes('Rename "$INSTDIR\\app" "$PreviousApp"'));
      assert.ok(section.includes('Rename "$PreviousApp" "$INSTDIR\\app"'));
      assert.match(section, /IfErrors 0 save_app_done[^]*ExecWait /u);
      assert.match(section, /Sleep 250\s+Goto save_app/u);
      assert.match(section, /StrCmp \$PreviousApp "" remove_previous_done\s+StrCpy \$4 120\s+remove_previous:/u);
      assert.match(section, /RMDir \/r "\$PreviousApp"\s+IfErrors remove_previous_retry\s+IfFileExists "\$PreviousApp" remove_previous_retry remove_previous_done/u);
      assert.match(section, /StrCmp \$4 0 cleanup_failed[^]*Sleep 250\s+Goto remove_previous/u);
      assert.match(section, /cleanup_failed:\s+SetErrorLevel 32\s+Abort /u);
    }
    assert.match(setup, /IfFileExists "\$INSTDIR\\Uninstall\.exe" location_error/u);
    assert.match(setup, /RMDir \/r "\$INSTDIR\\app"[^]*Sleep 250\s+Goto remove_partial[^]*restore_app:/u);
    assert.ok(program.indexOf('Rename "$INSTDIR\\app" "$PreviousApp"') < program.indexOf('File /r'));
    assert.ok(removal.includes('"$PreviousApp\\mokrew.exe"'));
    assert.match(removal, /Delete "\$INSTDIR\\Uninstall\.exe"[^]*Sleep 250\s+Goto remove_uninstaller/u);
    assert.deepEqual(removal.match(/RMDir \/r .*/gu), ['RMDir /r "$PreviousApp"']);
    assert.ok(removal.includes('RMDir "$INSTDIR"'));
  }
});

test('Debian archive carries executable launchers, owned sandbox and only selected associations', {
  skip: !hasTool('dpkg-deb', '--version'),
}, t => {
  for (const [arch, debArch] of [['x64', 'amd64'], ['arm64', 'arm64']]) for (const formats of selections) {
    const source = sample(t, 'linux', formats, arch);
    const file = createInstaller(source);
    const read = (...args) => execFileSync('dpkg-deb', args, { encoding: 'utf8' });
    assert.equal(file, join(source.stage, 'mokrew-' + version + '-linux-' + arch + '.deb'));
    assert.equal(read('--field', file, 'Architecture').trim(), debArch);
    assert.equal(read('--field', file, 'Version').trim(), version);
    assert.match(read('--contents', file), /^-rwsr-xr-x root\/root\s+.*\.\/opt\/mokrew\/chrome-sandbox$/mu);
    const root = join(source.stage, 'inspect');
    read('--extract', file, root);
    assert.equal(readFileSync(join(root, 'usr/share/doc/mokrew/copyright'), 'utf8'), 'NOTICE\n\nLICENSE\n');
    const desktop = readFileSync(join(root, 'usr/share/applications/mokrew.desktop'), 'utf8');
    assert.ok(desktop.includes('Exec=/opt/mokrew/mokrew -- %F\n'));
    assert.match(desktop, /^Icon=mokrew$/mu);
    for (const size of [16, 24, 32, 48, 64, 128, 256, 512]) {
      const icon = join(root, 'usr/share/icons/hicolor', `${size}x${size}`, 'apps/mokrew.png');
      assert.ok(readFileSync(icon).equals(iconPng(size)), icon);
    }
    assert.equal(desktop.match(/^MimeType=(.*)$/mu)?.[1], source.associations.linuxOpenWithMimes);
    assert.equal(desktop.includes('application/pdf;'), formats.includes('pdf'));
    for (const name of cliNames) {
      const launcher = readFileSync(join(root, 'usr/bin', name), 'utf8');
      checkHeader('cli.sh', launcher);
      assert.equal(stripHeader('cli.sh', launcher), '#!/bin/sh\nexec /opt/mokrew/bin/' + name + ' "$@"\n');
    }
  }
});
