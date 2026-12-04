import { execFileSync } from 'node:child_process';
import { chmodSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseArgs } from 'node:util';
import { stageMacQpdf } from './stage-qpdf.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const packagePath = join(root, 'package.json');
const pkg = JSON.parse(readFileSync(packagePath, 'utf8'));
const suffix = [pkg.version, process.platform, process.arch].join('-');
const { values, positionals } = parseArgs({
  allowPositionals: true, allowNegative: true,
  options: { 'app-only': { type: 'boolean', default: process.platform === 'darwin' } },
});
const appOnly = values['app-only'] === true;
if (appOnly && process.platform !== 'darwin') throw new Error('--app-only 仅用于 macOS 应用包');
const release = join(root, 'release');
const output = resolve(positionals[0] ?? (process.platform === 'darwin' && !appOnly ? join(root, 'dist', 'installers') : release));
mkdirSync(output, { recursive: true });
const result = join(output, appOnly ? 'mokrew.app' : 'mokrew-' + suffix);
if (!appOnly && existsSync(result)) throw new Error('发行目录已存在 ' + result);

const electron = join(root, 'node_modules/electron/dist');
const electronExecutable = process.platform === 'darwin' ? 'Electron.app/Contents/MacOS/Electron'
  : process.platform === 'win32' ? 'electron.exe' : 'electron';
const appExecutable = process.platform === 'darwin' ? 'Contents/MacOS/mokrew'
  : process.platform === 'win32' ? 'mokrew.exe' : 'mokrew';
if (!existsSync(join(electron, electronExecutable))) throw new Error('请先为本机平台准备 Electron 二进制文件');
const stage = mkdtempSync(join(appOnly && output === release ? join(root, 'dist') : output, '.stage-'));
let keepStage = false;

function run(program, args, options = {}) {
  return execFileSync(program, args, { cwd: root, encoding: 'utf8', ...options });
}
function macInfo(file, key, value) {
  run('/usr/libexec/PlistBuddy', ['-c', 'Set :' + key + ' "' + value + '"', file]);
}
function executable(file, value) { writeFileSync(file, value, { mode: 0o755 }) }
function signMacApp(app) {
  const info = join(app, 'Contents/Info.plist');
  macInfo(info, 'CFBundleName', 'mokrew');
  macInfo(info, 'CFBundleDisplayName', 'mokrew');
  macInfo(info, 'CFBundleExecutable', 'mokrew');
  macInfo(info, 'CFBundleIdentifier', 'app.mokrew.desktop');
  macInfo(info, 'CFBundleShortVersionString', pkg.version);
  macInfo(info, 'CFBundleVersion', pkg.version);
  run('codesign', ['--force', '--deep', '--sign', '-', app], { stdio: ['ignore', 'inherit', 'inherit'] });
  run('codesign', ['--verify', '--deep', '--strict', app]);
}

function publishApp(app) {
  const previous = join(stage, 'previous.app');
  try { renameSync(result, previous) } catch (error) { if (error.code !== 'ENOENT') throw error }
  try {
    renameSync(app, result);
  } catch (error) {
    if (existsSync(previous) && !existsSync(result)) {
      try {
        renameSync(previous, result);
      } catch (restoreError) {
        keepStage = true;
        throw new AggregateError([error, restoreError], '旧版应用保存在 ' + previous);
      }
    }
    throw error;
  }
}

try {
  const app = process.platform === 'darwin' ? join(stage, 'mokrew.app') : join(stage, 'app');
  if (process.platform === 'darwin') cpSync(join(electron, 'Electron.app'), app, { recursive: true, verbatimSymlinks: true });
  else cpSync(electron, app, { recursive: true, verbatimSymlinks: true });
  renameSync(join(app, process.platform === 'darwin' ? 'Contents/MacOS/Electron' : electronExecutable), join(app, appExecutable));
  const appResources = join(app, process.platform === 'darwin' ? 'Contents/Resources' : 'resources');
  for (const license of ['LICENSE', 'LICENSES.chromium.html']) {
    if (existsSync(join(electron, license))) cpSync(join(electron, license), join(appOnly ? appResources : stage, license));
  }
  const program = join(appResources, 'app');
  mkdirSync(program, { recursive: true });
  cpSync(join(root, 'dist', 'tree'), program, { recursive: true });

  const dependencies = join(program, 'node_modules');
  const packages = JSON.parse(readFileSync(join(root, 'package-lock.json'), 'utf8')).packages;
  for (const [path, entry] of Object.entries(packages)) {
    const prefix = 'node_modules/';
    if (!path.startsWith(prefix) || entry.dev || entry.link) continue;
    const directory = join(root, path);
    if (!existsSync(directory)) continue;
    const name = path.slice(prefix.length);
    if (name === 'electron' || name.startsWith('electron/') || name.startsWith('@electron') || name.startsWith('@mokrew/') || name === '@types/node') continue;
    const target = join(dependencies, name);
    if (existsSync(target)) continue;
    mkdirSync(dirname(target), { recursive: true });
    cpSync(directory, target, { recursive: true });
  }
  const helper = join(dependencies, 'node-pty/prebuilds', process.platform + '-' + process.arch, 'spawn-helper');
  if (existsSync(helper)) chmodSync(helper, 0o755);

  if (process.platform === 'darwin') {
    const bin = join(appResources, 'bin');
    mkdirSync(bin);
    for (const [entry, target] of Object.entries(pkg.bin)) {
      executable(join(bin, entry), [
        '#!/bin/sh', 'set -eu', 'resources=$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)',
        'export ELECTRON_RUN_AS_NODE=1',
        'exec "$resources/../MacOS/mokrew" "$resources/app/' + basename(target) + '" "$@"', '',
      ].join('\n'));
    }
    stageMacQpdf(root,program,process.arch,path=>run('codesign',['--force','--sign','-',path]));
    signMacApp(app);
  }
  if (appOnly) publishApp(app);
  else {
    const work = mkdtempSync(join(tmpdir(), 'mokrew-release-'));
    try { addReleaseFiles(app, work) } finally { rmSync(work, { recursive: true, force: true }) }
    renameSync(stage, result);
  }
  console.log(result);
} finally {
  if (!keepStage) rmSync(stage, { recursive: true, force: true });
}

function addReleaseFiles(app, work) {
  const cli = join(stage, 'bin');
  const completions = join(stage, 'completions');
  mkdirSync(cli);
  mkdirSync(completions);
  for (const shell of ['zsh', 'bash']) {
    writeFileSync(join(completions, shell === 'zsh' ? '_mokrew' : 'mokrew.bash'),
      run(process.execPath, ['dist/tree/cli.js', 'completion', shell]));
  }
  if (process.platform === 'win32') {
    for (const [entry, target] of Object.entries(pkg.bin)) {
      writeFileSync(join(cli, entry + '.cmd'), [
        '@echo off', 'setlocal', 'set ELECTRON_RUN_AS_NODE=1',
        '"%~dp0..\\app\\mokrew.exe" "%~dp0..\\app\\resources\\app\\' + basename(target) + '" %*',
        'exit /b %errorlevel%', '',
      ].join('\r\n'));
    }
    const installer = join(work, 'mokrew.nsi');
    const installPath = join(stage, 'mokrew-' + suffix + '-Setup.exe');
    writeFileSync(installer, [
      'Unicode True', 'Name "mokrew"', 'OutFile "' + installPath + '"',
      'InstallDir "$LOCALAPPDATA\\mokrew"', 'RequestExecutionLevel user', 'Section',
      'SetOutPath "$INSTDIR\\app"', 'File /r "' + app + '\\*.*"',
      'SetOutPath "$INSTDIR\\bin"', 'File /r "' + cli + '\\*.*"',
      'SetOutPath "$INSTDIR\\completions"', 'File /r "' + completions + '\\*.*"',
      'SetOutPath "$INSTDIR"', 'File "' + join(stage, 'LICENSE') + '"',
      'CreateShortCut "$SMPROGRAMS\\mokrew.lnk" "$INSTDIR\\app\\mokrew.exe"', 'SectionEnd', '',
    ].join('\r\n'));
    if (process.env.MOKREW_MAKENSIS) run(process.env.MOKREW_MAKENSIS, [installer]);
  } else {
    const binary = (process.platform === 'darwin' ? 'mokrew.app/' : 'app/') + appExecutable;
    const bundle = process.platform === 'darwin' ? 'mokrew.app/Contents/Resources/app' : 'app/resources/app';
    for (const [entry, target] of Object.entries(pkg.bin)) {
      executable(join(cli, entry), [
        '#!/bin/sh', 'set -eu', 'root=$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)',
        'export ELECTRON_RUN_AS_NODE=1', 'exec "$root/' + binary + '" "$root/' + bundle + '/' + basename(target) + '" "$@"', '',
      ].join('\n'));
    }
  }
  if (process.platform === 'darwin') {
    const installerRoot = join(work, 'install');
    mkdirSync(installerRoot);
    cpSync(app, join(installerRoot, basename(app)), { recursive: true, verbatimSymlinks: true });
    cpSync(cli, join(installerRoot, 'bin'), { recursive: true });
    cpSync(completions, join(installerRoot, 'completions'), { recursive: true });
    for (const license of ['LICENSE', 'LICENSES.chromium.html']) {
      if (existsSync(join(stage, license))) cpSync(join(stage, license), join(installerRoot, license));
    }
    run('pkgbuild', ['--root', installerRoot, '--identifier', 'app.mokrew.desktop', '--version', pkg.version,
      '--install-location', '/Applications/mokrew', join(stage, 'mokrew-' + suffix + '.pkg')],
    { env: { ...process.env, COPYFILE_DISABLE: '1' } });
  } else if (process.platform === 'linux' && existsSync('/usr/bin/dpkg-deb')) {
    const packageRoot = join(work, 'deb');
    const data = join(packageRoot, 'opt/mokrew');
    mkdirSync(data, { recursive: true });
    for (const part of ['app', 'bin', 'completions', 'LICENSE', 'LICENSES.chromium.html']) {
      if (existsSync(join(stage, part))) cpSync(join(stage, part), join(data, part), { recursive: true });
    }
    const control = join(packageRoot, 'DEBIAN');
    mkdirSync(control);
    const arch = process.arch === 'x64' ? 'amd64' : process.arch;
    writeFileSync(join(control, 'control'), 'Package: mokrew\nVersion: ' + pkg.version + '\nArchitecture: ' + arch
      + '\nMaintainer: mokrew\nDescription: mokrew local Agent workbench\n');
    run('/usr/bin/dpkg-deb', ['--root-owner-group', '--build', packageRoot, join(stage, 'mokrew-' + suffix + '.deb')]);
  }
}
