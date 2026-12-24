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
import { nativeNotice, withHeader } from './license-headers.mjs';
import { cliNames } from './cli-registration.mjs';
import { validateTarget } from './native-target.mjs';
import { linuxIcons, windowsIcon } from './app-icons.mjs';
import { execFileSync } from 'node:child_process';
import { chmodSync, lstatSync, mkdirSync, readFileSync, renameSync, symlinkSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';

function run(program, args) {
  execFileSync(program, args, { stdio: 'inherit' });
}

export function createInstaller({ app, stage, target, version, identity, notaryProfile, keychain, associations }) {
  validateTarget(target);
  const { windowsOpenWithExtensions, linuxOpenWithMimes } = associations;
  const platform = { darwin: 'macos', win32: 'windows', linux: 'linux' }[target.platform];
  const filename = `mokrew-${version}-${platform}-${target.arch}`;
  if (target.platform === 'darwin') {
    const payload = join(stage, 'dmg');
    mkdirSync(payload);
    renameSync(app, join(payload, basename(app)));
    symlinkSync('/Applications', join(payload, 'Applications'));
    const file = join(stage, filename + '.dmg');
    run('hdiutil', ['create', '-volname', 'Mokrew', '-srcfolder', payload, '-format', 'UDZO', file]);
    if (identity) run('codesign', ['--sign', identity, ...(keychain ? ['--keychain', keychain] : []), '--timestamp', file]);
    if (notaryProfile) {
      run('xcrun', ['notarytool', 'submit', file, '--keychain-profile', notaryProfile,
        ...(keychain ? ['--keychain', keychain] : []), '--wait']);
      run('xcrun', ['stapler', 'staple', file]);
    }
    return file;
  }
  if (target.platform === 'win32') {
    const file = join(stage, filename + '-setup.exe');
    const script = join(stage, 'installer.nsi');
    writeFileSync(join(stage, 'mokrew.ico'), Buffer.from(windowsIcon().generate()));
    const nsiPath = value => value.replaceAll('$', '$$');
    writeFileSync(script, windowsInstaller(nsiPath(app), nsiPath(file), version, windowsOpenWithExtensions));
    run(process.env.MOKREW_MAKENSIS || 'makensis', [script]);
    return file;
  }
  const file = join(stage, filename + '.deb');
  if (!lstatSync(join(app, 'chrome-sandbox')).isFile()) throw new Error('缺少 Linux 沙箱程序');
  const payload = join(stage, 'deb');
  const program = join(payload, 'opt/mokrew');
  mkdirSync(join(payload, 'opt'), { recursive: true });
  renameSync(app, program);
  chmodSync(join(program, 'chrome-sandbox'), 0o4755);
  const docs = join(payload, 'usr/share/doc/mokrew');
  mkdirSync(docs, { recursive: true });
  const licenseFiles = ['NOTICE', 'LICENSE'].map(file => readFileSync(join(program, 'resources/app', file), 'utf8'));
  writeFileSync(join(docs, 'copyright'), licenseFiles.join('\n'));
  const bin = join(payload, 'usr/bin');
  mkdirSync(bin, { recursive: true });
  for (const name of cliNames) {
    writeFileSync(join(bin, name), withHeader('cli.sh', `#!/bin/sh\nexec /opt/mokrew/bin/${name} "$@"\n`), { mode: 0o755 });
  }
  const applications = join(payload, 'usr/share/applications');
  linuxIcons(join(payload, 'usr/share/icons/hicolor'));
  mkdirSync(applications, { recursive: true });
  writeFileSync(join(applications, 'mokrew.desktop'), [
    '[Desktop Entry]', 'Type=Application', 'Name=Mokrew', 'TryExec=/opt/mokrew/mokrew', 'Exec=/opt/mokrew/mokrew -- %F',
    'Icon=mokrew', 'Terminal=false', 'Categories=Office;Development;', ...(linuxOpenWithMimes ? ['MimeType=' + linuxOpenWithMimes] : []), '',
  ].join('\n'));
  mkdirSync(join(payload, 'DEBIAN'));
  writeFileSync(join(payload, 'DEBIAN/control'), [
    'Package: mokrew', `Version: ${version}`, `Architecture: ${target.arch === 'arm64' ? 'arm64' : 'amd64'}`, 'Maintainer: Mokrew',
    'Depends: libgtk-3-0t64 | libgtk-3-0, libglib2.0-bin, libnss3, libasound2t64 | libasound2, libgbm1, libxss1, libx11-xcb1, libxshmfence1, libxtst6, libnotify4, xdg-utils, libgnutls30t64 | libgnutls30, zlib1g, fonts-liberation | fonts-liberation2, python3',
    'Recommends: desktop-file-utils, fonts-noto-cjk, python3-gi, gir1.2-atspi-2.0, xdg-desktop-portal, gstreamer1.0-tools, gstreamer1.0-pipewire, gstreamer1.0-plugins-good',
    'Description: Mokrew desktop and command-line workbench', '',
  ].join('\n'));
  run('dpkg-deb', ['--root-owner-group', '--build', payload, file]);
  return file;
}

function windowsInstaller(app, output, version, windowsOpenWithExtensions) {
  const appClass = 'Software\\Classes\\Applications\\mokrew.exe';
  const fileClass = 'Software\\Classes\\Mokrew.Document';
  const openCommand = '"$INSTDIR\\app\\mokrew.exe" -- "%1"';
  const openWithKey = ext => 'Software\\Classes\\' + ext + '\\OpenWithProgids';
  const registerTypes = windowsOpenWithExtensions.flatMap(ext => [
    `  WriteRegStr HKCU "${appClass}\\SupportedTypes" "${ext}" ""`,
    `  WriteRegStr HKCU "${openWithKey(ext)}" "Mokrew.Document" ""`,
  ]).join('\n');
  // Enumerate the previous install's own values. An update can remove a
  // document format that the new build has never heard of.
  const clearTypes = String.raw`  StrCpy $2 0
  association_loop:
    ClearErrors
    EnumRegValue $3 HKCU "${appClass}\SupportedTypes" $2
    IfErrors associations_done
    StrCmp $3 "" associations_done
    DeleteRegValue HKCU "Software\Classes\$3\OpenWithProgids" "Mokrew.Document"
    IntOp $2 $2 + 1
    Goto association_loop
  associations_done:
  DeleteRegKey HKCU "${appClass}\SupportedTypes"`;
  const command = action => String.raw`  StrCpy $0 1
  System::Call 'Kernel32::SetEnvironmentVariableW(t "ELECTRON_RUN_AS_NODE", t "1") i .r1'
  StrCmp $1 0 registration_done
  ClearErrors
  ExecWait '"$INSTDIR\app\mokrew.exe" "$INSTDIR\app\resources\app\cli-registration.mjs" ${action} "$INSTDIR\app\bin"' $0
  IfErrors 0 +2
  StrCpy $0 1
  System::Call 'Kernel32::SetEnvironmentVariableW(t "ELECTRON_RUN_AS_NODE", p 0) i .r1'
  registration_done:`;
  return String.raw`Unicode True
Name "Mokrew"
VIProductVersion "${version}.0"
VIAddVersionKey "ProductName" "Mokrew"
VIAddVersionKey "FileDescription" "Mokrew Installer"
VIAddVersionKey "FileVersion" "${version}"
VIAddVersionKey "LegalCopyright" "${nativeNotice}"
Icon "mokrew.ico"
UninstallIcon "mokrew.ico"
OutFile "${output}"
InstallDir "$LOCALAPPDATA\Programs\Mokrew"
InstallDirRegKey HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "InstallLocation"
RequestExecutionLevel user
SilentInstall normal
Page directory
Page instfiles
UninstPage uninstConfirm
UninstPage instfiles

Var PreviousApp
Section "Mokrew"
  StrCpy $PreviousApp ""
  SetOutPath "$INSTDIR"
  ReadRegStr $1 HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "InstallLocation"
  StrCmp $1 "" check_new
  StrCmp $1 "$INSTDIR" 0 location_error
  IfFileExists "$INSTDIR\app\*.*" 0 extract
  ClearErrors
  GetTempFileName $PreviousApp "$INSTDIR"
  IfErrors location_error
  Delete "$PreviousApp"
  Rename "$INSTDIR\app" "$PreviousApp"
  IfErrors location_error extract
  check_new:
    IfFileExists "$INSTDIR\app\*.*" location_error extract
  location_error:
    SetErrorLevel 1
    Abort "The destination is in use or belongs to another installation."
  extract:
  ClearErrors
  SetOutPath "$INSTDIR\app"
  File /r "${app}\*.*"
  IfErrors restore
${command('install')}
  StrCmp $0 0 registered
  restore:
    SetOutPath "$INSTDIR"
    RMDir /r "$INSTDIR\app"
    StrCmp $PreviousApp "" registration_failed
    Rename "$PreviousApp" "$INSTDIR\app"
  registration_failed:
    SetErrorLevel 1
    Abort "Unable to install Mokrew and register its commands."
  registered:
  StrCmp $PreviousApp "" +2
  RMDir /r "$PreviousApp"
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "DisplayName" "Mokrew"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "DisplayIcon" '"$INSTDIR\app\mokrew.exe",0'
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "DisplayVersion" "${version}"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  CreateShortCut "$SMPROGRAMS\Mokrew.lnk" "$INSTDIR\app\mokrew.exe"
${clearTypes}
  WriteRegStr HKCU "${appClass}" "FriendlyAppName" "Mokrew"
  WriteRegStr HKCU "${appClass}\shell\open\command" "" '${openCommand}'
  WriteRegStr HKCU "${fileClass}" "" "Mokrew document"
  WriteRegStr HKCU "${fileClass}\shell\open\command" "" '${openCommand}'
${registerTypes}
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
SectionEnd

Section "Uninstall"
  SetOutPath "$TEMP"
  ReadRegStr $1 HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "InstallLocation"
  StrCmp $1 "$INSTDIR" 0 uninstall_failed
${command('uninstall')}
  StrCmp $0 0 unregistered
  uninstall_failed:
    SetErrorLevel 1
    Abort "Unable to unregister this installation. Its files were kept."
  unregistered:
  Delete "$SMPROGRAMS\Mokrew.lnk"
${clearTypes}
  DeleteRegKey HKCU "${appClass}"
  DeleteRegKey HKCU "${fileClass}"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
  DeleteRegKey HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew"
  RMDir /r "$INSTDIR\app"
  Delete "$INSTDIR\Uninstall.exe"
  RMDir "$INSTDIR"
SectionEnd
`;
}
