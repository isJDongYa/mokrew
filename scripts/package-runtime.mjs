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
import { createHash } from 'node:crypto';
import { chmodSync, cpSync, existsSync, lstatSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { basename, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { omittedDependencies } from './runtime-vendors.mjs';
import { transformSync } from 'esbuild';

export const electronNotices = ['LICENSE', 'LICENSES.chromium.html'];

// A clean npm ci installs the loader. Its first import provisions the platform distribution.
export async function electronDistribution() {
  const { default: runtime } = await import('electron');
  const directory = fileURLToPath(new URL('./dist/', import.meta.resolve('electron')));
  const mac = process.platform === 'darwin';
  const source = mac ? join(directory, 'Electron.app') : directory;
  const binary = mac ? 'Contents/MacOS/Electron' : process.platform === 'win32' ? 'electron.exe' : 'electron';
  if (resolve(runtime) !== join(source, binary) || !existsSync(runtime)) {
    throw new Error('打包需要当前项目锁定的 Electron 平台程序');
  }
  for (const file of electronNotices) {
    if (!readFileSync(join(directory, file)).length) throw new Error('Electron 许可为空 ' + file);
  }
  return { directory, source, binary };
}

function supports(allowed, actual) {
  return !allowed || !allowed.includes('!' + actual) && (allowed.includes(actual) || allowed.every(value => value.startsWith('!')));
}

function runtimeDependency(entry, target) {
  return supports(entry.os, target.platform) && supports(entry.cpu, target.arch)
    && supports(entry.libc, target.platform === 'linux' ? 'glibc' : '');
}

// Resolve the same nested/hoisted versions npm assigned to each installed
// workspace. A package in a different build profile is not a runtime root.
export function runtimeDependencies(packages, manifests, target) {
  const files = new Map();
  const pending = [];
  const installed = new Map(manifests.map(pkg => [pkg.name, pkg]));
  for (const { name, version, dependencies } of manifests) {
    const path = 'node_modules/' + name;
    const owner = packages[path]?.resolved;
    const match = /^packages\/([a-z][a-z0-9.-]*)(?:\/libraries\/([a-z][a-z0-9.-]*))?$/u.exec(owner);
    if (!packages[path]?.link || !match || name !== '@mokrew/' + (match[2] ?? match[1])
        || packages[owner]?.name !== name || packages[owner].version !== version) {
      throw new Error('安装组件与依赖锁不一致 ' + name);
    }
    if (match[2]) {
      const parent = installed.get('@mokrew/' + match[1]);
      if (parent?.dependencies?.[name] !== version || packages['packages/' + match[1]]?.dependencies?.[name] !== version) {
        throw new Error('私有库未由已安装的所属包引用 ' + name);
      }
    }
    pending.push({ from: owner, to: path, entry: { dependencies } });
  }
  for (const { from, to, name: parent, entry } of pending) {
    const omitted = omittedDependencies(parent, entry.version);
    const deps = new Set([entry.dependencies, entry.peerDependencies, entry.optionalDependencies]
      .flatMap(fields => Object.keys(fields ?? {})));
    for (const name of deps) {
      if (name.startsWith('@mokrew/') || name === 'electron' || name === '@types/node' || omitted.includes(name)) continue;
      if (!/^(?:@[\w.-]+\/)?[\w-][\w.-]*$/u.test(name)) throw new Error('运行依赖名称无效 ' + name);
      const optional = Object.hasOwn(entry.optionalDependencies ?? {}, name)
        || (!Object.hasOwn(entry.dependencies ?? {}, name) && entry.peerDependenciesMeta?.[name]?.optional);
      let base = from, destination = to;
      const tail = 'node_modules/' + name;
      while (base && !Object.hasOwn(packages, base + '/' + tail)) {
        base = base.slice(0, Math.max(0, base.lastIndexOf('/node_modules/')));
        destination = base ? destination.slice(0, destination.lastIndexOf('/node_modules/')) : '';
      }
      const source = base ? base + '/' + tail : tail;
      const output = destination ? destination + '/' + tail : tail;
      const dependency = packages[source];
      if (!dependency || !runtimeDependency(dependency, target)) {
        if (optional) continue;
        throw new Error('缺少当前平台的运行依赖 ' + from + ' → ' + name);
      }
      if (dependency.dev || dependency.link) throw new Error('运行依赖指向开发包或链接 ' + source);
      if (files.has(output)) continue;
      const item = { from: source, to: output, name, entry: dependency };
      files.set(output, item);
      pending.push(item);
    }
  }
  return [...files.values()];
}

// Keep the upstream notices and verify the exact node-pty 1.1.0 sources, even
// when a previous build has already applied some or all of the changes.
function patchConptyFile(directory, name, digest, changes) {
  const file = join(directory, 'lib', name);
  const source = readFileSync(file, 'utf8');
  const original = changes.reduce((text, [from, to]) => text.replace(to, from), source);
  if (createHash('sha256').update(original).digest('hex') !== digest) {
    throw new Error('node-pty 已变更，请重新检查 Windows 终端退出流程 ' + name);
  }
  const updated = changes.reduce((text, [from, to]) => {
    if (!text.includes(from)) throw new Error('无法应用 Windows 终端修复 ' + name);
    return text.replace(from, to);
  }, original);
  if (updated !== source) writeFileSync(file, updated);
}

function prepareConpty(directory) {
  const end = '        this._outSocket.destroy();';
  const cleanup = [end, '        // Mokrew: release ConPTY resources after natural exit.',
    '        this._inSocket.destroy();', '        this._conoutSocketWorker.dispose();'].join('\n');
  // The console-list helper needs a live console to attach to. Closing it
  // before the helper replies races AttachConsole and leaves a delayed PID kill.
  const enumerate = '                this._getConsoleProcessList().then(function (consoleProcessList) {';
  const terminate = `                });
                this._ptyNative.kill(this._pty, this._useConptyDll);
                this._conoutSocketWorker.dispose();`;
  const exit = '        this._exitCode = exitCode;';
  patchConptyFile(directory, 'windowsPtyAgent.js', '8636d16b38266112204061a22b135734177c242837982fd3a4055be726efa64a', [
    [end, cleanup],
    [enumerate, `                // Mokrew: enumerate before closing the console, at most once.
                if (this._closing || this._exitCode !== undefined) return;
                this._closing = true;
${enumerate}
                    if (_this._exitCode !== undefined) return;`],
    [terminate, `                    _this._ptyNative.kill(_this._pty, _this._useConptyDll);
                    _this._conoutSocketWorker.dispose();
                });`],
    [exit, exit + "\n        this._outSocket.emit('conpty-exit-code', exitCode);"],
  ]);
  // ConPTY closes its output pipe and delivers the native process exit code
  // independently. Report an exit only after both, in either order.
  const emit = "                _this.emit('exit', _this._agent.exitCode);";
  const connected = "        _this._socket.on('ready_datapipe', function () {";
  const kill = `        this._deferNoArgs(function () {
            if (signal) {
                throw new Error('Signals not supported on windows.');
            }
            _this._close();
            _this._agent.kill();
        });`;
  patchConptyFile(directory, 'windowsTerminal.js', 'c3a65716f53fed0135a8a633373d5f9c2ab092544d651f27ef0a67096dd3bcd9', [
    [connected, connected + '\n            _this._pipeReady = true;'],
    [kill, `        // Mokrew: a silent shell may never write the first frame.
        if (signal) throw new Error('Signals not supported on windows.');
        const stop = () => {
            _this._deferreds = [];
            _this._close();
            _this._agent.kill();
        };
        if (!this._agent._useConpty) this._deferNoArgs(stop);
        else if (this._pipeReady) stop();
        else this._socket.once('ready_datapipe', stop);`],
    [emit, `                // Mokrew: the output pipe can close before the native exit callback.
                if (_this._agent._useConpty && _this._agent.exitCode === undefined) {
                    _this._socket.once('conpty-exit-code', code => _this.emit('exit', code));
                } else {
                    _this.emit('exit', _this._agent.exitCode);
                }`],
  ]);
  // The parent can close its output pipe while the worker still has buffered
  // ConPTY data. Stop forwarding on FIN, but keep draining the native pipe so
  // ClosePseudoConsole cannot block on a full output buffer.
  const forward = '        conoutSocket.pipe(workerSocket);';
  patchConptyFile(directory, 'worker/conoutSocketWorker.js', '3e4bac095ac3870c3248a7302f5d10217de625f30c32b7000fe48a34788e47ac', [
    [forward, `        // Mokrew: detach a closed consumer before the next output chunk.
        const detach = () => {
            conoutSocket.unpipe(workerSocket);
            conoutSocket.resume();
        };
        workerSocket.once('end', detach);
        workerSocket.once('close', detach);
        workerSocket.on('error', error => {
            if ((!workerSocket.readableEnded && !workerSocket.destroyed) ||
                (error.code !== 'EPIPE' && error.code !== 'ECONNRESET')) throw error;
            detach();
        });
        workerSocket.resume();
${forward}`],
  ]);
}

// Local builds and packaged apps launch the same native child.
export function prepareTerminalRuntime(directory, target) {
  if (target.platform === 'win32') return prepareConpty(directory);
  if (target.platform !== 'darwin') return;
  // Some package managers unpack the prebuilt macOS helper without its execute bit.
  for (const folder of ['prebuilds/' + target.platform + '-' + target.arch, 'build/Release', 'build/Debug']) {
    const helper = join(directory, folder, 'spawn-helper');
    const info = lstatSync(helper, { throwIfNoEntry: false });
    if (!info) continue;
    if (!info.isFile()) throw new Error('终端启动程序必须为普通文件 ' + helper);
    if (!(info.mode & 0o100)) chmodSync(helper, (info.mode & 0o777) | 0o100);
  }
}

export function copyTerminalRuntime(source, destination, target) {
  const active = target.platform + '-' + target.arch;
  const windows = target.platform === 'win32';
  const binaries = windows ? ['pty.node', 'conpty.node', 'conpty_console_list.node', 'winpty-agent.exe', 'winpty.dll', 'conpty']
    : ['pty.node', 'spawn-helper'];
  cpSync(source, destination, { recursive: true, filter(file) {
    const [top, next, ...rest] = relative(source, file).split(sep);
    if (!top || top === 'package.json' || top === 'LICENSE') return true;
    if (top === 'lib') {
      if (!next) return true;
      if (next === 'unixTerminal.js') return !windows;
      if (next === 'worker' || next === 'shared' || /^(?:windows|conpty_)/u.test(next)) {
        return windows && !/\.(?:map|test\.js)$/u.test(file);
      }
      return next.endsWith('.js') && !next.endsWith('.test.js');
    }
    if (/\.(?:pdb|lib|obj|exp|map)$/iu.test(file)) return false;
    if (top === 'prebuilds') return !next || next === active;
    if (top === 'build') return !next || ['Release', 'Debug'].includes(next)
      && (rest.length === 0 || binaries.includes(rest[0]));
    return false;
  } });
  if (windows) {
    cpSync(join(source,'deps/winpty/LICENSE'),join(destination,'LICENSE-winpty.txt'));
    cpSync(fileURLToPath(new URL('../LICENSES/third-party/native/conpty.txt',import.meta.url)),join(destination,'LICENSE-ConPTY.txt'));
  }
  prepareTerminalRuntime(destination, target);
  for (const name of windows ? ['index.js'] : ['index.js', 'unixTerminal.js']) {
    const file = join(destination, 'lib', name);
    const source = readFileSync(file, 'utf8').replace(/\n\/\/# sourceMappingURL=.*$/u, '');
    writeFileSync(file, transformSync(source, { format: 'cjs', minifySyntax: true,
      define: { 'process.platform': JSON.stringify(target.platform) }, target: 'node24' }).code);
  }
}

const helpers = {
  'growth.computer/dist/computer-macos': 'darwin',
  'growth.desktop/dist/word-grammar': 'darwin',
  'growth.desktop/dist/print-slides-macos': 'darwin',
  'growth.computer/dist/computer-windows.ps1': 'win32',
  'growth.computer/dist/computer-linux.py': 'linux',
  'growth.computer/dist/computer-wayland.py': 'linux',
  'document/dist/vision-ocr': 'darwin',
  'sand.file/dist/trash-macos': 'darwin',
  'sand.file/dist/trash-windows.ps1': 'win32',
  'tree/dist/ssh-askpass-windows.exe': 'win32',
};

const documentHelpers = new Map([
  ['growth.desktop/dist/word-grammar', 'docx'],
  ['growth.desktop/dist/print-slides-macos', 'pptx'],
]);

export function includeHelper(path, target, selection) {
  const format = documentHelpers.get(path);
  return helpers[path] === target.platform && (!format || selection.browser && selection.formats.includes(format));
}

export function verifyPlatformContents(program, target) {
  const modules = join(program, 'node_modules');
  const { packages, selection } = JSON.parse(readFileSync(join(program, 'tree-lock.json'), 'utf8'));
  for (const name of ['pdfjs-dist', 'jpeg2000', '@mokrew/sand.process/qpdf']) {
    if (existsSync(join(modules, name))) throw new Error('安装程序包含不应随附的 PDF 依赖 ' + name);
  }
  const pdf = '@mokrew/growth.document.pdf';
  if (existsSync(join(modules, pdf, 'assets/codecs/mokrew-pdf.wasm')) !== Object.hasOwn(packages, pdf)) {
    throw new Error('PDF 编解码模块与已安装的组件不符');
  }
  for (const path of Object.keys(helpers)) {
    const owner = '@mokrew/' + path.split('/')[0];
    const expected = Object.hasOwn(packages, owner) && includeHelper(path, target, selection);
    if (existsSync(join(modules, '@mokrew', path)) !== expected) {
      throw new Error('安装包原生程序与当前平台不符 ' + path);
    }
  }
  const terminal = join(modules, 'node-pty');
  const prebuilds = join(terminal, 'prebuilds');
  const platform = target.platform + '-' + target.arch;
  if (existsSync(prebuilds) && readdirSync(prebuilds).some(name => name !== platform)) {
    throw new Error('安装包包含其他平台的 node-pty 二进制');
  }
  const windows = target.platform === 'win32';
  if (windows) {
    for (const name of ['LICENSE-winpty.txt','LICENSE-ConPTY.txt']) {
      if (!existsSync(join(terminal,name))) throw new Error('Windows 终端缺少许可 '+name);
    }
  }
  const takes = windows ? 'conpty.node' : 'pty.node';
  if (!['prebuilds/' + platform, 'build/Release', 'build/Debug'].some(directory => existsSync(join(terminal, directory, takes)))) {
    throw new Error('安装包缺少当前平台的 node-pty 二进制');
  }
  for (const entry of readdirSync(modules, { withFileTypes: true, recursive: true })) {
    if (!entry.isFile() || entry.name !== 'package.json') continue;
    const directory = entry.parentPath;
    // Optional native dependencies in npm may exist on the build machine for another target.
    const native = /-(darwin|linux|win32)-(arm64|x64)(?:-|$)/u.exec(basename(directory));
    if (native && (native[1] !== target.platform || native[2] !== target.arch
      || target.platform === 'linux' && basename(directory).endsWith('-musl'))) {
      throw new Error('安装包包含其他平台的运行依赖 ' + directory);
    }
  }
}
