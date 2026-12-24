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
import { execFileSync } from 'node:child_process';
import { chmodSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, relative, resolve, sep } from 'node:path';
import { release } from 'node:os';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { refreshSignedTree } from './signed-tree.mjs';
import { parseArgs } from 'node:util';
import { transformSync } from 'esbuild';
import { cliNames, commandFile } from './cli-registration.mjs';
import { registerDevelopmentCommands, stageLocalLaunchers } from './local-launchers.mjs';
import { verifyTreeLicenses } from './stage-licenses.mjs';
import { nativeNotice, withHeader } from './license-headers.mjs';
import { revision, validatePolicy } from './license-policy.mjs';
import { nativeTarget } from './native-target.mjs';
import { createInstaller } from './release-installers.mjs';
import { macIcon, setWindowsIcon } from './app-icons.mjs';
import { fileAssociations } from './file-associations.mjs';
import { qpdfVersion, smokeQpdf, stageQpdf } from './stage-qpdf.mjs';
import { copyTerminalRuntime, runtimeDependencies, verifyPlatformContents } from './package-runtime.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const read = path => JSON.parse(readFileSync(path, 'utf8'));
const { version } = read(join(root, 'package.json'));
const { values, positionals } = parseArgs({ allowPositionals: true, options: {
  release: { type: 'boolean' }, isolated: { type: 'boolean' }, tree: { type: 'string', default: 'tree' },
} });
if (positionals.length > 1 || values.release && values.isolated || values.isolated && !positionals.length
  || !/^tree(?:-[a-z][a-z0-9]*)*$/u.test(values.tree)) {
  throw new Error('用法为 package.mjs [--tree=tree] [--release | --isolated] [输出目录]。隔离打包需要指定输出目录。');
}
const tree = join(root, 'dist', values.tree);
const target = nativeTarget();
const built = read(join(tree, 'tree-lock.json'));
if (built.version !== version || built.target?.platform !== target.platform || built.target.arch !== target.arch) {
  throw new Error('请先构建当前平台的 Mokrew');
}
const headless = built.selection?.profile === 'headless';
if (built.schema !== 3 || !built.launchers?.cli || (!headless && !built.launchers.desktop)) {
  throw new Error('安装组合缺少可运行的入口');
}
if (headless && !values.isolated) throw new Error('无界面安装使用 --isolated 和独立输出目录');
const { installation } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/installation.js')));
installation(tree);
validatePolicy(Boolean(values.release));
if (values.release && read(join(tree,'LICENSES/release.json')).commit !== revision()) {
  throw new Error('正式发行必须从当前提交重新构建许可证和源码入口');
}
verifyTreeLicenses(tree,built);
const associations = fileAssociations(built.selection);
const local = !values.release;
const output = resolve(positionals[0] ?? join(root, local ? 'release' : 'dist/installers'));
const mac = target.platform === 'darwin';
const windows = target.platform === 'win32';
const bundleName = mac ? 'mokrew.app' : `mokrew-${target.platform}-${target.arch}`;
const identity = local ? undefined : process.env.MOKREW_MAC_SIGNING_IDENTITY;
const notaryProfile = local ? undefined : process.env.MOKREW_MAC_NOTARY_PROFILE;
const keychain = local ? undefined : process.env.MOKREW_MAC_KEYCHAIN;
if (notaryProfile && !identity) throw new Error('公证需要 Developer ID 签名身份');

function run(program, args, options = {}) {
  return execFileSync(program, args, { cwd: root, encoding: 'utf8', ...options });
}

function macInfo(file, key, value) {
  run('/usr/libexec/PlistBuddy', ['-c', `Set :${key} "${value}"`, file]);
}

async function finishMacApp(app, program) {
  const info = join(app, 'Contents/Info.plist');
  macInfo(info, 'CFBundleName', 'Mokrew');
  macInfo(info, 'CFBundleDisplayName', 'Mokrew');
  macInfo(info, 'CFBundleExecutable', 'mokrew');
  macInfo(info, 'CFBundleIdentifier', 'app.mokrew.desktop');
  macIcon(dirname(app), join(app, 'Contents/Resources/mokrew.icns'));
  macInfo(info, 'CFBundleIconFile', 'mokrew.icns');
  rmSync(join(app, 'Contents/Resources/electron.icns'), { force: true });
  macInfo(info, 'CFBundleShortVersionString', version);
  macInfo(info, 'CFBundleVersion', version);
  run('/usr/bin/plutil', ['-replace', 'NSMicrophoneUsageDescription', '-string', '仅在选择录制讲解声音时使用麦克风。', info]);
  const plist = JSON.parse(run('/usr/bin/plutil', ['-convert', 'json', '-o', '-', info]));
  const key = 'NSHumanReadableCopyright';
  run('/usr/bin/plutil', [Object.hasOwn(plist, key) ? '-replace' : '-insert', key, '-string',
    [nativeNotice, plist[key]].filter(Boolean).join(' '), info]);
  const associationOption = Object.hasOwn(plist, 'CFBundleDocumentTypes') ? '-replace' : '-insert';
  run('/usr/bin/plutil', [associationOption, 'CFBundleDocumentTypes', '-json', JSON.stringify(associations.macDocumentTypes), info]);
  if (identity) {
    const { sign } = await import('@electron/osx-sign');
    await sign({ app, identity, keychain, preAutoEntitlements: false });
    refreshSignedTree(program, built);
    run('codesign', ['--force', '--sign', identity, ...(keychain ? ['--keychain', keychain] : []),
      '--timestamp', '--options', 'runtime', '--preserve-metadata=entitlements', app]);
  } else {
    run('codesign', ['--force', '--deep', '--sign', '-', app], { stdio: ['ignore', 'inherit', 'inherit'] });
    refreshSignedTree(program, built);
    run('codesign', ['--force', '--sign', '-', app]);
  }
  run('codesign', ['--verify', '--deep', '--strict', app]);
}

function bundleBin(app) { return join(app, mac ? 'Contents/Resources/bin' : 'bin') }

function addCommands(app) {
  const directory = bundleBin(app);
  mkdirSync(directory, { recursive: true });
  const unix = mac ? '../MacOS/mokrew' : 'mokrew';
  const program = mac ? 'app/cli.js' : 'resources/app/cli.js';
  for (const name of cliNames) {
    const source = windows
      ? ['@echo off', 'setlocal DisableDelayedExpansion', 'set ELECTRON_RUN_AS_NODE=1',
        String.raw`"%~dp0..\mokrew.exe" "%~dp0..\resources\app\cli.js" %*`, 'exit /b %errorlevel%', ''].join('\r\n')
      : ['#!/bin/sh', 'set -eu', 'root=$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)',
        'export ELECTRON_RUN_AS_NODE=1', `exec "$root/${unix}" "$root/${program}" "$@"`, ''].join('\n');
    writeFileSync(join(directory, commandFile(name)), withHeader(windows ? 'cli.cmd' : 'cli.sh', source), { mode: 0o755 });
  }
}

async function assemble(app) {
  // The npm package provisions its platform binary on first use, including after a fresh npm ci.
  const { default: runtime } = await import('electron');
  const electron = fileURLToPath(new URL('./dist/', import.meta.resolve('electron')));
  const source = mac ? join(electron, 'Electron.app') : electron;
  const binary = mac ? 'Contents/MacOS/Electron' : windows ? 'electron.exe' : 'electron';
  if (resolve(runtime) !== join(source, binary) || !existsSync(runtime)) {
    throw new Error('打包需要当前项目锁定的 Electron 平台程序');
  }
  cpSync(source, app, { recursive: true, verbatimSymlinks: true });
  const executable = join(app, dirname(binary), windows ? 'mokrew.exe' : 'mokrew');
  renameSync(join(app, binary), executable);
  if (windows) setWindowsIcon(executable);
  const resources = join(app, mac ? 'Contents/Resources' : 'resources');
  for (const name of ['LICENSE', 'LICENSES.chromium.html']) {
    if (!readFileSync(join(electron,name)).length) throw new Error('Electron 许可为空 '+name);
    cpSync(join(electron,name),join(resources,name));
  }
  const ffmpeg = mac ? 'Contents/Frameworks/Electron Framework.framework/Libraries/libffmpeg.dylib'
    : windows ? 'ffmpeg.dll' : 'libffmpeg.so';
  if (!existsSync(join(app,ffmpeg))) throw new Error('Electron 缺少共享 FFmpeg 库');
  const program = join(resources, 'app');
  await stageProgram(program);
  addCommands(app);
  if (mac) await finishMacApp(app, program);
  run(executable, [join(program, 'cli.js'), 'version', '--json'], { env: { ...process.env, ELECTRON_RUN_AS_NODE: '1' } });
}

async function stageProgram(program) {
  cpSync(tree, program, { recursive: true });
  // The build stages use private directories. An installed application needs traversable resources.
  chmodSync(program, 0o755);
  for (const entry of readdirSync(program, { recursive: true, withFileTypes: true })) {
    if (entry.isDirectory()) chmodSync(join(entry.parentPath, entry.name), 0o755);
  }
  const registration = readFileSync(join(root, 'scripts/cli-registration.mjs'), 'utf8');
  const compiled = transformSync(registration, {
    format: 'esm', minifySyntax: true, treeShaking: true, target: 'node24',
    define: { 'process.platform': JSON.stringify(target.platform) },
  }).code;
  writeFileSync(join(program, 'cli-registration.mjs'), withHeader('cli-registration.mjs', compiled));

  const dependencies = join(program, 'node_modules');
  const packages = read(join(root, 'package-lock.json')).packages;
  const selected = Object.keys(built.packages).map(name => read(join(dependencies, name, 'package.json')));
  for (const { name, from, to, entry } of runtimeDependencies(packages, selected, target)) {
    const directory = join(root, from);
    if (entry.optional && !existsSync(directory)) continue;
    const installed = read(join(directory, 'package.json'));
    if (installed.version !== entry.version) throw new Error('本地依赖版本与锁定值不符 ' + from);
    const destination = join(program, to);
    mkdirSync(dirname(destination), { recursive: true });
    if (name === 'node-pty') copyTerminalRuntime(directory, destination, target);
    else cpSync(directory, destination, { recursive: true,
      filter: file => !relative(directory, file).split(sep).includes('node_modules') });
    // A vendor's test tools are unrelated to the installed runtime. Retain its
    // license, exports, platform metadata and all production dependencies.
    if (installed.devDependencies) {
      delete installed.devDependencies;
      writeFileSync(join(destination, 'package.json'), JSON.stringify(installed, null, 2) + '\n');
    }
  }
  await stageQpdf(root, program, target.platform, path => run('codesign', ['--force', '--sign', '-', path]));
  verifyPlatformContents(program, target);
  verifyTreeLicenses(program,built);
  if (!mac || Number.parseInt(release(), 10) >= 24) {
    const qpdf = join(dependencies, '@mokrew/sand.process/qpdf', windows ? 'qpdf.exe' : 'bin/qpdf');
    if (run(qpdf, ['--version'], { timeout: 10_000 }).split(/\r?\n/u)[0] !== 'qpdf version ' + qpdfVersion) {
      throw new Error('安装包内的 qpdf 无法运行');
    }
    // Run the packaged binary in an empty directory. Exercise real PDF
    // operations and Unicode paths without relying on a developer's PATH.
    const cwd=mkdtempSync(join(stage,'qpdf-'));
    try {
      smokeQpdf(qpdf,cwd,run,windows ? {...process.env,PATH:join(process.env.SystemRoot,'System32')} : process.env);
    } finally { rmSync(cwd,{recursive:true,force:true}) }
  }
}

mkdirSync(output, { recursive: true });
const stage = mkdtempSync(join(output, '.stage-'));
let keepStage = false;
function publish(products, setup) {
  const moved = [];
  try {
    for (const product of products) {
      const result = join(output, basename(product));
      const previous = join(stage, 'previous-' + basename(product));
      if (existsSync(result)) renameSync(result, previous);
      const move = { product, result, previous, published: false };
      moved.push(move);
      renameSync(product, result);
      move.published = true;
    }
    setup?.();
  } catch (error) {
    try {
      for (const { product, result, previous, published } of moved.reverse()) {
        if (published) renameSync(result, product);
        if (existsSync(previous)) renameSync(previous, result);
      }
    } catch (restoreError) {
      keepStage = true;
      throw new AggregateError([error, restoreError], '请从此目录恢复旧包 ' + stage);
    }
    throw error;
  }
  for (const { result } of moved) console.log(result);
}

try {
  if (headless) {
    const program = join(stage, values.tree);
    await stageProgram(program);
    installation(program);
    run(process.execPath, [join(program, 'cli.js'), 'version', '--json'], { cwd: program });
    publish([program]);
  } else {
    const app = join(stage, bundleName);
    await assemble(app);
    if (local) {
      const launchers = stageLocalLaunchers(stage, bundleName, target.platform);
      publish([app, ...launchers], () => {
        if (values.isolated) return;
        const bin = registerDevelopmentCommands(join(output, basename(launchers[1])));
        console.log(`开发命令已注册到 ${bin} · mokrewd / mkd`);
      });
    } else publish([createInstaller({ app, stage, target, version, identity, notaryProfile, keychain, associations })]);
  }
} finally {
  if (!keepStage) rmSync(stage, { recursive: true, force: true, maxRetries: 5 });
}
