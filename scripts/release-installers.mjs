import { execFileSync } from 'node:child_process';
import { chmodSync, mkdirSync, renameSync, symlinkSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';

function run(program, args) {
  execFileSync(program, args, { stdio: 'inherit' });
}

export function createInstaller({ app, stage, target, version, identity, notaryProfile, keychain, associations }) {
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
    const nsiPath = value => value.replaceAll('$', '$$');
    writeFileSync(script, windowsInstaller(nsiPath(app), nsiPath(file), version, windowsOpenWithExtensions));
    run(process.env.MOKREW_MAKENSIS || 'makensis', [script]);
    return file;
  }
  const file = join(stage, filename + '.deb');
  const payload = join(stage, 'deb');
  const program = join(payload, 'opt/mokrew');
  mkdirSync(join(payload, 'opt'), { recursive: true });
  renameSync(app, program);
  chmodSync(join(program, 'chrome-sandbox'), 0o4755);
  const bin = join(payload, 'usr/bin');
  mkdirSync(bin, { recursive: true });
  for (const name of ['mokrew', 'mk']) {
    writeFileSync(join(bin, name), `#!/bin/sh\nexec /opt/mokrew/bin/${name} "$@"\n`, { mode: 0o755 });
  }
  const applications = join(payload, 'usr/share/applications');
  mkdirSync(applications, { recursive: true });
  writeFileSync(join(applications, 'mokrew.desktop'), [
    '[Desktop Entry]', 'Type=Application', 'Name=Mokrew', 'Exec=/opt/mokrew/mokrew -- %F',
    'Terminal=false', 'Categories=Office;Development;', 'MimeType=' + linuxOpenWithMimes, '',
  ].join('\n'));
  mkdirSync(join(payload, 'DEBIAN'));
  writeFileSync(join(payload, 'DEBIAN/control'), [
    'Package: mokrew', `Version: ${version}`, 'Architecture: amd64', 'Maintainer: Mokrew',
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
  const unregisterTypes = windowsOpenWithExtensions.map(ext =>
    `  DeleteRegValue HKCU "${openWithKey(ext)}" "Mokrew.Document"`).join('\n');
  return String.raw`Unicode True
Name "Mokrew"
OutFile "${output}"
InstallDir "$LOCALAPPDATA\Programs\Mokrew"
InstallDirRegKey HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "InstallLocation"
RequestExecutionLevel user
SilentInstall normal
Page directory
Page instfiles
UninstPage uninstConfirm
UninstPage instfiles

Section "Mokrew"
  SetOutPath "$INSTDIR\app"
  File /r "${app}\*.*"
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "DisplayName" "Mokrew"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "DisplayVersion" "${version}"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\Mokrew" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  CreateShortCut "$SMPROGRAMS\Mokrew.lnk" "$INSTDIR\app\mokrew.exe"
  System::Call 'Kernel32::SetEnvironmentVariableW(t "ELECTRON_RUN_AS_NODE", t "1") i .r1'
  StrCpy $0 1
  ExecWait '"$INSTDIR\app\mokrew.exe" "$INSTDIR\app\resources\app\cli-registration.mjs" install "$INSTDIR\app\bin"' $0
  System::Call 'Kernel32::SetEnvironmentVariableW(t "ELECTRON_RUN_AS_NODE", p 0) i .r1'
  IntCmp $0 0 cli_registered
  SetErrorLevel 1
  Abort "Unable to register the mokrew and mk commands."
  cli_registered:
  WriteRegStr HKCU "${appClass}" "FriendlyAppName" "Mokrew"
  WriteRegStr HKCU "${appClass}\shell\open\command" "" '${openCommand}'
  WriteRegStr HKCU "${fileClass}" "" "Mokrew document"
  WriteRegStr HKCU "${fileClass}\shell\open\command" "" '${openCommand}'
${registerTypes}
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
SectionEnd

Section "Uninstall"
  SetOutPath "$TEMP"
  System::Call 'Kernel32::SetEnvironmentVariableW(t "ELECTRON_RUN_AS_NODE", t "1") i .r1'
  ExecWait '"$INSTDIR\app\mokrew.exe" "$INSTDIR\app\resources\app\cli-registration.mjs" uninstall "$INSTDIR\app\bin"'
  System::Call 'Kernel32::SetEnvironmentVariableW(t "ELECTRON_RUN_AS_NODE", p 0) i .r1'
  Delete "$SMPROGRAMS\Mokrew.lnk"
${unregisterTypes}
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
