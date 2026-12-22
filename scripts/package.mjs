import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { chmodSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, relative, resolve, sep } from 'node:path';
import { release } from 'node:os';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { packageEvidence } from '@mokrew/growth/manifest';
import { parseArgs } from 'node:util';
import { transformSync } from 'esbuild';
import { cliNames, commandFile } from './cli-registration.mjs';
import { registerDevelopmentCommands, stageLocalLaunchers } from './local-launchers.mjs';
import { nativeTarget } from './native-target.mjs';
import { createInstaller } from './release-installers.mjs';
import { fileAssociations } from './file-associations.mjs';
import { qpdfVersion, stageQpdf } from './stage-qpdf.mjs';
import { copyTerminalRuntime, runtimeDependency, verifyPlatformContents } from './package-runtime.mjs';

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

function checksum(value) { return createHash('sha256').update(value).digest('hex') }

function refreshSignedTree(program) {
  const manifest = join(program, 'tree-lock.json');
  const locked = read(manifest);
  // Distribution signing changes the bytes of native helpers inside the locked Tree.
  for (const path of Object.keys(locked.materials)) locked.materials[path] = checksum(readFileSync(join(program, path)));
  for (const [name, entry] of Object.entries(locked.packages)) {
    const members = entry.files.map(file => [file, locked.materials[`node_modules/${name}/${file}`]]);
    entry.evidence = packageEvidence(members);
  }
  const payload = JSON.stringify(locked, null, 2) + '\n';
  writeFileSync(manifest, payload);
  writeFileSync(join(program, 'tree-lock.sha256'), checksum(payload) + '\n');
}

async function finishMacApp(app, program) {
  const info = join(app, 'Contents/Info.plist');
  macInfo(info, 'CFBundleName', 'Mokrew');
  macInfo(info, 'CFBundleDisplayName', 'Mokrew');
  macInfo(info, 'CFBundleExecutable', 'mokrew');
  macInfo(info, 'CFBundleIdentifier', 'app.mokrew.desktop');
  macInfo(info, 'CFBundleShortVersionString', version);
  macInfo(info, 'CFBundleVersion', version);
  run('/usr/bin/plutil', ['-replace', 'NSMicrophoneUsageDescription', '-string', '仅在选择录制讲解声音时使用麦克风。', info]);
  const plist = JSON.parse(run('/usr/bin/plutil', ['-convert', 'json', '-o', '-', info]));
  const associationOption = Object.hasOwn(plist, 'CFBundleDocumentTypes') ? '-replace' : '-insert';
  run('/usr/bin/plutil', [associationOption, 'CFBundleDocumentTypes', '-json', JSON.stringify(associations.macDocumentTypes), info]);
  if (identity) {
    const { sign } = await import('@electron/osx-sign');
    await sign({ app, identity, keychain, preAutoEntitlements: false });
    refreshSignedTree(program);
    run('codesign', ['--force', '--sign', identity, ...(keychain ? ['--keychain', keychain] : []),
      '--timestamp', '--options', 'runtime', '--preserve-metadata=entitlements', app]);
  } else {
    run('codesign', ['--force', '--deep', '--sign', '-', app], { stdio: ['ignore', 'inherit', 'inherit'] });
    refreshSignedTree(program);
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
    writeFileSync(join(directory, commandFile(name)), source, { mode: 0o755 });
  }
}

async function assemble(app) {
  const electron = join(root, 'node_modules/electron/dist');
  const source = mac ? join(electron, 'Electron.app') : electron;
  const binary = mac ? 'Contents/MacOS/Electron' : windows ? 'electron.exe' : 'electron';
  if (!existsSync(join(source, binary))) throw new Error('请先为本机平台安装 Electron');
  cpSync(source, app, { recursive: true, verbatimSymlinks: true });
  const executable = join(app, dirname(binary), windows ? 'mokrew.exe' : 'mokrew');
  renameSync(join(app, binary), executable);
  const resources = join(app, mac ? 'Contents/Resources' : 'resources');
  for (const name of ['LICENSE', 'LICENSES.chromium.html']) {
    if (existsSync(join(electron, name))) cpSync(join(electron, name), join(resources, name));
  }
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
  writeFileSync(join(program, 'cli-registration.mjs'), transformSync(registration, {
    format: 'esm', minifySyntax: true, treeShaking: true, target: 'node24',
    define: { 'process.platform': JSON.stringify(target.platform) },
  }).code);

  const dependencies = join(program, 'node_modules');
  const packages = read(join(root, 'package-lock.json')).packages;
  for (const [path, entry] of Object.entries(packages)) {
    const prefix = 'node_modules/';
    if (!path.startsWith(prefix) || entry.dev || entry.link || !runtimeDependency(entry, target)) continue;
    const directory = join(root, path);
    if (!existsSync(directory)) continue;
    const name = path.slice(prefix.length);
    if (name === 'electron' || name.startsWith('electron/') || name.startsWith('@electron') || name.startsWith('@mokrew/') || name === '@types/node') continue;
    const destination = join(dependencies, name);
    if (existsSync(destination)) continue;
    mkdirSync(dirname(destination), { recursive: true });
    if (name === 'node-pty') copyTerminalRuntime(directory, destination, target);
    else cpSync(directory, destination, { recursive: true,
      filter: file => !relative(directory, file).split(sep).includes('node_modules') });
  }
  await stageQpdf(root, program, target.platform, path => run('codesign', ['--force', '--sign', '-', path]));
  verifyPlatformContents(program, target);
  if (!mac || Number.parseInt(release(), 10) >= 24) {
    const qpdf = join(dependencies, '@mokrew/sand.process/qpdf', windows ? 'qpdf.exe' : 'bin/qpdf');
    if (run(qpdf, ['--version'], { timeout: 10_000 }).split(/\r?\n/u)[0] !== 'qpdf version ' + qpdfVersion) {
      throw new Error('安装包内的 qpdf 无法运行');
    }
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
