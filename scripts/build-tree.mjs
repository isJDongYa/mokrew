import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildSync, transformSync } from 'esbuild';
import ts from 'typescript';
import { bundleDocumentSkill } from './bundle-document-skill.mjs';
import { nativeTarget } from './native-target.mjs';

const target = nativeTarget();
const base = fileURLToPath(new URL('..', import.meta.url));
const read = path => JSON.parse(readFileSync(path, 'utf8'));
const hash = data => createHash('sha256').update(data).digest('hex');
const slash = path => path.split(sep).join('/');
const root = read(join(base, 'package.json'));
const assembly = read(join(base, 'tree.json'));
const source = join(base, 'packages');
const dist = join(base, 'dist');
const packageNames = new Map(readdirSync(source, { withFileTypes: true }).filter(entry => entry.isDirectory()).map(entry => {
  const directory = join(source, entry.name);
  const manifest = read(join(directory, 'package.json'));
  if (manifest.name !== '@mokrew/' + entry.name) throw new Error('包名称与目录不符 ' + entry.name);
  return [manifest.name, { manifest, directory }];
}));
const kinds = ['sand', 'soil', 'seed', 'growth'];
const platformAdapters = {
  '@mokrew/document': ['canvas/imageRecognition.js'],
  '@mokrew/growth.cli': ['terminal-context.js'],
  '@mokrew/growth.computer': ['native.js'],
  '@mokrew/growth.desktop': ['desktop.js', 'word-spelling.js'],
  '@mokrew/growth.document.pdf': ['engine/pdfRuntime/font/pdfSystemFonts.js'],
  '@mokrew/growth.server': ['index.js'],
  '@mokrew/growth.workspaces': ['user-locations.js'],
  '@mokrew/sand.file': ['trash.js'],
  '@mokrew/sand.process': ['external-terminal.js'],
  '@mokrew/sand.window': ['chrome-extension.js', 'windows.js'],
  '@mokrew/tree': ['ssh-transport.js', 'runtime-service.js'],
};
const diagnostics = result => {
  if (!result.length) return;
  throw new Error(ts.formatDiagnosticsWithColorAndContext(result, {
    getCurrentDirectory: () => base, getCanonicalFileName: path => path, getNewLine: () => '\n',
  }));
};

function compile(directory) {
  const path = join(directory, 'tsconfig.json');
  const config = ts.readConfigFile(path, ts.sys.readFile);
  if (config.error) diagnostics([config.error]);
  const parsed = ts.parseJsonConfigFileContent(config.config, ts.sys, directory);
  diagnostics(parsed.errors);
  const temporary = mkdtempSync(join(directory, '.compile-'));
  try {
    const program = ts.createProgram(parsed.fileNames, { ...parsed.options, outDir: temporary });
    diagnostics(program.getSyntacticDiagnostics());
    diagnostics(program.emit().diagnostics);
    const output = join(directory, 'dist');
    if (existsSync(output)) rmSync(output, { recursive: true, force: true });
    renameSync(temporary, output);
  } finally { if (existsSync(temporary)) rmSync(temporary, { recursive: true, force: true }) }
}

function files(directory) {
  return readdirSync(directory, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name)).flatMap(entry => {
    const path = join(directory, entry.name);
    if (entry.isDirectory()) return files(path);
    if (!entry.isFile()) throw new Error('组件制品包含无法核验的路径 ' + path);
    return [path];
  });
}

function bundleFileIcons(packageDirectory) {
  const themeDirectory = join(base, 'node_modules', 'material-icon-theme');
  const { file, fileNames, fileExtensions, languageIds, iconDefinitions } = read(join(themeDirectory, 'dist', 'material-icons.json'));
  const fallback = languageIds.plaintext ?? file;
  const ids = new Set([fallback, ...Object.values(fileNames), ...Object.values(fileExtensions)]);
  const icons = Object.fromEntries([...ids].map(id => [id, basename(iconDefinitions[id].iconPath)]));
  const directory = join(packageDirectory, 'assets', 'file-icons');
  mkdirSync(directory, { recursive: true });
  for (const name of new Set(Object.values(icons))) cpSync(join(themeDirectory, 'icons', name), join(directory, name));
  cpSync(join(themeDirectory, 'LICENSE'), join(directory, 'LICENSE'));
  writeFileSync(join(directory, 'theme.json'), JSON.stringify({ fallback, fileNames, fileExtensions, icons }));
}

function bundleMermaid(packageDirectory) {
  const source = join(base, 'node_modules', 'mermaid');
  const directory = join(packageDirectory, 'assets', 'preview-mermaid');
  const chunks = join('chunks', 'mermaid.esm.min');
  mkdirSync(join(directory, chunks), { recursive: true });
  cpSync(join(source, 'LICENSE'), join(directory, 'LICENSE'));
  cpSync(join(source, 'dist', 'mermaid.esm.min.mjs'), join(directory, 'mermaid.esm.min.mjs'));
  for (const name of readdirSync(join(source, 'dist', chunks)).filter(name => name.endsWith('.mjs'))) {
    cpSync(join(source, 'dist', chunks, name), join(directory, chunks, name));
  }
}

function bundleWebEngine(directory, name) {
  const outfile = join(directory, 'dist', 'ui', name + '.js');
  const { metafile } = buildSync({
    absWorkingDir: base, entryPoints: [join(directory, 'src', 'ui', name + '.ts')],
    outfile, bundle: true, platform: 'browser', format: 'esm', target: 'es2024',
    minify: true, metafile: true, legalComments: 'eof',
  });
  rmSync(outfile + '.map', { force: true });
  const modules = new Set();
  const nodeModules = sep + 'node_modules' + sep;
  for (const input of Object.keys(metafile.inputs)) {
    const path = resolve(base, input);
    const index = path.lastIndexOf(nodeModules);
    if (index < 0) continue;
    const prefix = path.slice(0, index + nodeModules.length);
    const parts = path.slice(prefix.length).split(sep);
    const name = parts.slice(0, parts[0].startsWith('@') ? 2 : 1).join(sep);
    modules.add(join(prefix, name));
  }
  const notices = [...modules].sort().flatMap(packageDirectory => {
    const { name, version } = read(join(packageDirectory, 'package.json'));
    return readdirSync(packageDirectory).filter(file => /^licen[cs]e(?:\.\w+)?$/iu.test(file))
      .map(file => name + '@' + version + '\n\n' + readFileSync(join(packageDirectory, file), 'utf8').trim());
  });
  writeFileSync(join(dirname(outfile), name + '.LICENSE.txt'), notices.join('\n\n') + '\n');
}

function bindPlatform(name, directory) {
  const define = { 'process.platform': JSON.stringify(target.platform) };
  for (const entry of platformAdapters[name] ?? []) {
    const path = join(directory, 'dist', entry);
    const source = readFileSync(path, 'utf8').replace(/\n\/\/# sourceMappingURL=.*$/u, '');
    // The Linux Wayland client is part of the desktop driver only on Linux.
    const code = name === '@mokrew/growth.computer'
      ? buildSync({ stdin: { contents: source, sourcefile: entry, resolveDir: dirname(path) },
        platform: 'node', packages: 'external', bundle: true, format: 'esm', target: 'node24',
        define, minifySyntax: true, write: false }).outputFiles[0].text
      : transformSync(source, { format: 'esm', target: 'node24', define, minifySyntax: true, treeShaking: true }).code;
    writeFileSync(path, code);
    rmSync(path + '.map', { force: true });
  }
  if (name === '@mokrew/growth.computer') for (const entry of ['wayland.js', 'wayland.js.map']) {
    rmSync(join(directory, 'dist', entry), { force: true });
  }
}

const compiled = new Set();
function build(name) {
  if (compiled.has(name)) return;
  const { manifest, directory } = packageNames.get(name) ?? {};
  if (!manifest || !directory) throw new Error('Tree 引用了不存在的包 ' + name);
  compiled.add(name);
  for (const [dependency, range] of Object.entries(manifest.dependencies ?? {})) {
    if (!dependency.startsWith('@mokrew/')) continue;
    if (packageNames.get(dependency)?.manifest.version !== range) throw new Error('组件包依赖版本不符 ' + name + ' ' + dependency);
    build(dependency);
  }
  compile(directory);
  if (name === '@mokrew/tree' && process.platform === 'win32') {
    const compiler = join(process.env.SystemRoot || 'C:\\Windows', 'Microsoft.NET', 'Framework64', 'v4.0.30319', 'csc.exe');
    execFileSync(compiler, ['/nologo', '/target:exe', '/platform:x64', '/optimize+',
      '/out:' + join(directory, 'dist', 'ssh-askpass-windows.exe'), join(directory, 'native', 'ssh-askpass-windows.cs')],
    { stdio: 'inherit', windowsHide: true });
  }
  if (name === '@mokrew/growth.web') {
    bundleWebEngine(directory, 'markdown-engine');
    bundleWebEngine(directory, 'tiff-engine');
    bundleWebEngine(directory, 'pptx-picture-batch');
    bundleWebEngine(directory, 'slide-qr-engine');
    bundleWebEngine(directory, 'slide-chinese-engine');
    bundleWebEngine(directory, 'office-print');
    bundleWebEngine(directory, 'sheet-picture-processing');
  }
  if (name === '@mokrew/document' && process.platform === 'darwin') {
    execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'clang', '-O2', '-fobjc-arc', '-mmacosx-version-min=12.0',
      '-framework', 'Foundation', '-framework', 'CoreGraphics', '-framework', 'Vision',
      join(directory, 'native', 'vision-ocr.m'), '-o', join(directory, 'dist', 'vision-ocr')], { stdio: 'inherit' });
  }
  if (name === '@mokrew/sand.file' && process.platform === 'darwin') {
    execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'clang', '-O2', '-fobjc-arc', '-mmacosx-version-min=12.0',
      '-framework', 'Foundation', join(directory, 'native', 'trash-macos.m'), '-o', join(directory, 'dist', 'trash-macos')], { stdio: 'inherit' });
  }
  if (name === '@mokrew/growth.desktop' && process.platform === 'darwin') {
    execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'clang', '-O2', '-fobjc-arc', '-mmacosx-version-min=12.0',
      '-arch', target.arch, '-framework', 'AppKit', join(directory, 'native', 'word-grammar.m'),
      '-o', join(directory, 'dist', 'word-grammar')], { stdio: 'inherit' });
  }
  if (name === '@mokrew/sand.file' && process.platform === 'win32') {
    cpSync(join(directory, 'native', 'trash-windows.ps1'), join(directory, 'dist', 'trash-windows.ps1'));
  }
  if (name === '@mokrew/growth.desktop' && target.platform === 'darwin') {
    const output = join(directory, 'dist', 'print-slides-macos');
    execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'swiftc', '-O', '-target', target.arch + '-apple-macosx12.3',
      join(directory, 'native', 'print-slides-macos.swift'), '-o', output], { stdio: 'inherit' });
    execFileSync('/usr/bin/codesign', ['--force', '--sign', '-', '--identifier', 'app.mokrew.desktop.printslides', output]);
  }
  if (name === '@mokrew/growth.computer') {
    const scripts = { darwin: [], win32: ['computer-windows.ps1'], linux: ['computer-linux.py', 'computer-wayland.py'] };
    for (const file of scripts[target.platform]) {
      cpSync(join(directory, 'native', file), join(directory, 'dist', file));
    }
    if (process.platform === 'darwin') {
      const output = join(directory, 'dist', 'computer-macos');
      execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'swiftc', '-parse-as-library', '-O',
        '-target', target.arch + '-apple-macosx12.3', join(directory, 'native', 'computer-macos.swift'), '-o', output], { stdio: 'inherit' });
      execFileSync('/usr/bin/codesign', ['--force', '--sign', '-', '--identifier', 'app.mokrew.desktop.computer', output]);
    }
  }
  verifyImports(name, directory, manifest);
}
function verifyImports(name, directory, manifest) {
  for (const file of files(join(directory, 'dist')).filter(path => path.endsWith('.js'))) {
    const imports = ts.preProcessFile(readFileSync(file, 'utf8'), true, true).importedFiles;
    for (const { fileName: specifier } of imports) {
      if (specifier.startsWith('node:')) continue;
      if (specifier.startsWith('.')) {
        const target = resolve(dirname(file), specifier);
        if (!target.startsWith(join(directory, 'dist') + sep) || !existsSync(target)) {
          throw new Error('包内导入越界或缺失 ' + name + ' ' + specifier);
        }
        continue;
      }
      const dependency = specifier.split('/').slice(0, specifier.startsWith('@') ? 2 : 1).join('/');
      if (dependency.startsWith('@mokrew/growth.')) throw new Error('Growth 运行能力通过 Trait 绑定 ' + name + ' ' + specifier);
      if (!Object.hasOwn(manifest.dependencies ?? {}, dependency)) throw new Error('组件包未声明运行依赖 ' + name + ' ' + specifier);
      const target = packageNames.get(dependency)?.manifest;
      if (target && !target.exports?.['.' + specifier.slice(dependency.length)]?.default) {
        throw new Error('组件包导入了未公开的入口 ' + name + ' ' + specifier);
      }
    }
  }
}
function entryOf(specifier) {
  const packageName = specifier.split('/').slice(0, 2).join('/');
  const subpath = '.' + specifier.slice(packageName.length);
  const path = packageNames.get(packageName)?.manifest.exports?.[subpath]?.default?.replace(/^\.\//u, '');
  if (!path) throw new Error('平台入口未由包公开 ' + specifier);
  return { package: packageName, path };
}

execFileSync(process.execPath, [join(base, 'node_modules/typescript/lib/tsc.js'), '-p', join(base, 'tsconfig.json')], { stdio: 'inherit' });
for (const name of ['@mokrew/tree', ...assembly.components]) build(name);

mkdirSync(dist, { recursive: true });
const stage = mkdtempSync(join(dist, '.install-'));
try {
  const write = (file, value) => writeFileSync(join(stage, file), value);
  write('package.json', JSON.stringify({ name: root.name, version: root.version, private: true, type: 'module', main: 'desktop.js',
    engines: root.engines, bin: Object.fromEntries(Object.entries(root.bin).map(([name, path]) => [name, './' + basename(path)])) }, null, 2) + '\n');
  for (const name of ['cli', 'desktop']) {
    write(name + '.js', [
      '#!/usr/bin/env node',
      "import { pathToFileURL } from 'node:url';",
      'try {',
      "  const { installation } = await import('@mokrew/tree/installation');",
      '  const path = installation().launcher(' + JSON.stringify(name) + ');',
      '  await import(pathToFileURL(path).href);',
      '} catch (error) {',
      "  process.stderr.write((error instanceof Error ? error.message : String(error)) + '\\n');",
      '  process.exitCode = 1;',
      '}',
      '',
    ].join('\n'));
  }
  const components = [];
  for (const name of assembly.components) {
    const { manifest, directory } = packageNames.get(name);
    const descriptors = kinds.filter(kind => existsSync(join(directory, kind + '.json')));
    if (descriptors.length !== 1) throw new Error('组件包必须恰好有一种声明 ' + name);
    const kind = descriptors[0];
    const declaration = read(join(directory, kind + '.json'));
    if (declaration.version !== manifest.version || declaration.entry !== manifest.exports?.['.']?.default) {
      throw new Error('组件包入口或版本与声明不符 ' + name);
    }
    components.push({ kind, package: name, declaration });
  }
  const lock = { schema: 2, version: root.version, root: assembly.root, platforms: assembly.platforms, target, choices: assembly.choices,
    launchers: Object.fromEntries(Object.entries(assembly.launchers).map(([name, specifier]) => [name, entryOf(specifier)])),
    packages: {}, components, materials: {} };
  for (const name of [...compiled].sort()) {
    const { manifest, directory } = packageNames.get(name);
    const relativeDirectory = 'node_modules/' + name;
    const destination = join(stage, relativeDirectory);
    mkdirSync(destination, { recursive: true });
    for (const part of ['package.json', 'dist', 'assets', 'skills', ...kinds.map(kind => kind + '.json')]) {
      if (existsSync(join(directory, part))) cpSync(join(directory, part), join(destination, part), { recursive: true });
    }
    if (name === '@mokrew/growth.skills') await bundleDocumentSkill(destination, packageNames, compiled);
    if (name === '@mokrew/growth.web') {
      bundleFileIcons(destination);
      bundleMermaid(destination);
    }
    if (platformAdapters[name]) {
      bindPlatform(name, destination);
      verifyImports(name, destination, manifest);
    }
    const fenced = files(destination).map(file => [slash(relative(destination, file)), hash(readFileSync(file))]).sort(([a], [b]) => a.localeCompare(b));
    for (const [file, checksum] of fenced) lock.materials[relativeDirectory + '/' + file] = checksum;
    lock.packages[name] = { version: manifest.version, files: fenced.map(([file]) => file), evidence: hash(JSON.stringify(fenced)) };
  }
  for (const member of files(stage)) {
    const file = slash(relative(stage, member));
    if (!Object.hasOwn(lock.materials, file)) lock.materials[file] = hash(readFileSync(member));
  }
  const payload = JSON.stringify(lock, null, 2) + '\n';
  write('tree-lock.json', payload);
  write('tree-lock.sha256', hash(payload) + '\n');
  // Exercise the installed layout and verify every package before publishing it.
  execFileSync(process.execPath, [join(stage, 'cli.js'), 'version', '--json'], { stdio: ['ignore', 'ignore', 'inherit'] });

  const output = join(dist, 'tree');
  const previous = mkdtempSync(join(dist, '.previous-'));
  try {
    if (existsSync(output)) renameSync(output, join(previous, 'tree'));
    try { renameSync(stage, output) }
    catch (error) {
      if (existsSync(join(previous, 'tree'))) renameSync(join(previous, 'tree'), output);
      throw error;
    }
  } finally { rmSync(previous, { recursive: true, force: true, maxRetries: 5 }) }
  writeFileSync(join(dist, 'cli.js'), "#!/usr/bin/env node\nimport './tree/cli.js';\n", { mode: 0o755 });
  rmSync(join(dist, 'tui.js'), { force: true });
  console.log('Built ' + compiled.size + ' packages and locked ' + components.length + ' components in dist/tree.');
} finally { if (existsSync(stage)) rmSync(stage, { recursive: true, force: true }) }
