import { chmodSync, cpSync, existsSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { basename, join, relative, sep } from 'node:path';
import { transformSync } from 'esbuild';

function supports(allowed, actual) {
  return !allowed || !allowed.includes('!' + actual) && (allowed.includes(actual) || allowed.every(value => value.startsWith('!')));
}

export function runtimeDependency(entry, target) {
  return supports(entry.os, target.platform) && supports(entry.cpu, target.arch)
    && supports(entry.libc, target.platform === 'linux' ? 'glibc' : '');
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
  for (const directory of ['prebuilds/' + active, 'build/Release', 'build/Debug']) {
    const helper = join(destination, directory, 'spawn-helper');
    if (existsSync(helper)) chmodSync(helper, 0o755);
  }
  for (const name of windows ? ['index.js'] : ['index.js', 'unixTerminal.js']) {
    const file = join(destination, 'lib', name);
    const source = readFileSync(file, 'utf8').replace(/\n\/\/# sourceMappingURL=.*$/u, '');
    writeFileSync(file, transformSync(source, { format: 'cjs', minifySyntax: true,
      define: { 'process.platform': JSON.stringify(target.platform) }, target: 'node24' }).code);
  }
}

const helpers = {
  'growth.computer/dist/computer-macos': 'darwin',
  'growth.computer/dist/computer-windows.ps1': 'win32',
  'growth.computer/dist/computer-linux.py': 'linux',
  'growth.computer/dist/computer-wayland.py': 'linux',
  'document/dist/vision-ocr': 'darwin',
  'sand.file/dist/trash-macos': 'darwin',
  'sand.file/dist/trash-windows.ps1': 'win32',
  'tree/dist/ssh-askpass-windows.exe': 'win32',
  'sand.process/qpdf/qpdf.exe': 'win32',
  'sand.process/qpdf/lib/libqpdf.30.dylib': 'darwin',
  'sand.process/qpdf/lib/libqpdf.so.30': 'linux',
  'sand.process/qpdf/lib/libjpeg.so.8': 'linux',
};

export function verifyPlatformContents(program, target) {
  const modules = join(program, 'node_modules');
  const { packages } = JSON.parse(readFileSync(join(program, 'tree-lock.json'), 'utf8'));
  for (const [path, platform] of Object.entries(helpers)) {
    const owner = '@mokrew/' + path.split('/')[0];
    const expected = target.platform === platform && Object.hasOwn(packages, owner);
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
