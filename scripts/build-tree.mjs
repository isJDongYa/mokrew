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
import { prepareRuntimeAssets } from './runtime-assets.mjs';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildSync, transformSync } from 'esbuild';
import ts from 'typescript';
import { bundleDocumentSkill } from './bundle-document-skill.mjs';
import { includeHelper, prepareTerminalRuntime } from './package-runtime.mjs';
import { macTargetTriple, nativeTarget } from './native-target.mjs';
import { selectTree, selectedDeclaration, pruneOmittedModules, writeSelectedDeclaration } from './tree-selection.mjs';
import { workspacePackages } from './workspace-packages.mjs';
import { browserImportMap, browserMaterials } from './browser-materials.mjs';
import { bundleNotice, verifyMermaid } from './third-party.mjs';
import { stageLicenses, stagePackage } from './stage-licenses.mjs';
import { stripHeader, withHeader } from './license-headers.mjs';
import { metadata } from './license-policy.mjs';
import { synchronize } from './sync-licenses.mjs';
import { runtimeModules } from './runtime-modules.mjs';
import { growthBoundary } from './growth-boundaries.mjs';
import { fileTypeIcon } from './file-type-icons.mjs';
import { iconPng } from './app-icons.mjs';

const target = nativeTarget();
const base = fileURLToPath(new URL('..', import.meta.url));
const read = path => JSON.parse(readFileSync(path, 'utf8'));
const hash = data => createHash('sha256').update(data).digest('hex');
const slash = path => path.split(sep).join('/');
synchronize();
const root = read(join(base, 'package.json'));
const development = process.env.MOKREW_DEVELOPMENT_BUILD;
if (development && (!development.startsWith(root.version + '-dev.') || !/^\d+\.\d+\.\d+-dev\.[1-9]\d*\.[0-9a-f]{12}$/u.test(development))) {
  throw new Error('Invalid Mokrew development build identifier');
}
prepareTerminalRuntime(join(base, 'node_modules/node-pty'), target);
const source = join(base, 'packages');
const dist = join(base, 'dist');
const packageNames = workspacePackages(source);
const assembly = selectTree(read(join(base, 'tree.json')), packageNames, process.argv.slice(2));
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
// Emit the checked workspace program once. Install only the packages selected
// by the assembly, preserving the same per-package dist layout as a local build.
function installCompiledPackage(directory) {
  const compiledSource = join(compilation, relative(source, directory), 'src');
  if (!existsSync(compiledSource)) throw new Error('缺少已检查的 TypeScript 编译产物 ' + directory);
  const output = join(directory, 'dist');
  if (existsSync(output)) rmSync(output, { recursive: true, force: true });
  renameSync(compiledSource, output);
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
  for (const name of new Set(Object.values(icons))) {
    const replacement = fileTypeIcon(name);
    if (replacement) writeFileSync(join(directory,name),replacement);
    else cpSync(join(themeDirectory,'icons',name),join(directory,name));
  }
  cpSync(join(themeDirectory, 'LICENSE'), join(directory, 'LICENSE'));
  writeFileSync(join(directory, 'theme.json'), JSON.stringify({ fallback, fileNames, fileExtensions, icons }));
}

function bundleMermaid(packageDirectory) {
  const source = join(base, 'node_modules', 'mermaid');
  verifyMermaid(source);
  const directory = join(packageDirectory, 'assets', 'preview-mermaid');
  const chunks = join('chunks', 'mermaid.esm.min');
  mkdirSync(join(directory, chunks), { recursive: true });
  cpSync(join(source, 'LICENSE'), join(directory, 'LICENSE'));
  cpSync(join(source, 'dist', 'mermaid.esm.min.mjs'), join(directory, 'mermaid.esm.min.mjs'));
  for (const name of readdirSync(join(source, 'dist', chunks)).filter(name => name.endsWith('.mjs'))) {
    cpSync(join(source, 'dist', chunks, name), join(directory, chunks, name));
  }
}

// CSS belongs to the same verified ESM graph and the same lifetime as its browser component.
function readStyles(directory, name) {
  if (!/^[a-z][a-z0-9-]*\.css$/u.test(name)) throw new Error('无效的样式入口 ' + name);
  const path = join(directory, 'src', 'ui', name);
  const css = readFileSync(path, 'utf8');
  const { warnings } = transformSync(css, { loader: 'css', sourcefile: path });
  if (warnings.length) throw new Error(warnings.map(item => item.text).join('\n'));
  return stripHeader(path, css);
}

function bundleStyles(directory, name) {
  const css = readStyles(directory, name);
  writeFileSync(join(directory, 'dist', 'ui', name + '.js'), withHeader(name + '.js', 'export default ' + JSON.stringify(css) + ';\n'), { flag: 'wx' });
}

function bundleWebEngine(directory, name) {
  if (!/^[a-z][a-z0-9-]+$/u.test(name)) throw new Error('无效的客户端编译入口 ' + name);
  const outfile = join(directory, 'dist', 'ui', name + '.js');
  const { metafile, outputFiles } = buildSync({
    absWorkingDir: base, entryPoints: [outfile], write: false,
    outfile, bundle: true, platform: 'browser', format: 'esm', target: 'es2024',
    minify: true, metafile: true, legalComments: 'eof',
    // Only inline external libraries. Preserve the emitted links to workspace and sibling modules.
    // esbuild treats a drive-prefixed glob as a package name. Anchor it to absWorkingDir.
    external: ['@mokrew/*', './' + slash(relative(base, join(directory, 'dist'))) + '/*'],
  });
  writeFileSync(outfile, withHeader(outfile, outputFiles[0].text));
  rmSync(outfile + '.map', { force: true });
  const modules = new Set();
  const nodeModules = sep + 'node_modules' + sep;
  for (const input of Object.keys(metafile.inputs)) {
    const path = resolve(base, input);
    const index = path.lastIndexOf(nodeModules);
    if (index < 0) {
      if (path !== outfile) throw new Error('浏览器打包不能嵌入其他工作区源码 ' + input);
      continue;
    }
    const prefix = path.slice(0, index + nodeModules.length);
    const parts = path.slice(prefix.length).split(sep);
    const name = parts.slice(0, parts[0].startsWith('@') ? 2 : 1).join(sep);
    modules.add(join(prefix, name));
  }
  writeFileSync(join(dirname(outfile), name + '.LICENSE.txt'), bundleNotice(modules));
}

function bindPlatform(name, directory) {
  const define = { 'process.platform': JSON.stringify(target.platform) };
  for (const entry of platformAdapters[name] ?? []) {
    const path = join(directory, 'dist', entry);
    const source = readFileSync(path, 'utf8').replace(/\n\/\/# sourceMappingURL=.*$/u, '');
    // The Linux Wayland client is part of the desktop driver only on Linux.
    const code = name === '@mokrew/growth.computer'
      ? buildSync({ absWorkingDir: dirname(path), stdin: { contents: source, sourcefile: entry, resolveDir: dirname(path) },
        platform: 'node', packages: 'external', bundle: true, format: 'esm', target: 'node24',
        define, minifySyntax: true, legalComments: 'inline', write: false }).outputFiles[0].text
      : transformSync(source, { format: 'esm', target: 'node24', define, minifySyntax: true, treeShaking: true }).code;
    writeFileSync(path, withHeader(path, code));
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
  installCompiledPackage(directory);
  prepareRuntimeAssets(directory);
  if (name === '@mokrew/tree' && process.platform === 'win32') {
    const compiler = join(process.env.SystemRoot || 'C:\\Windows', 'Microsoft.NET', 'Framework64', 'v4.0.30319', 'csc.exe');
    execFileSync(compiler, ['/nologo', '/target:exe', '/platform:x64', '/optimize+',
      '/out:' + join(directory, 'dist', 'ssh-askpass-windows.exe'), join(directory, 'native', 'ssh-askpass-windows.cs')],
    { stdio: 'inherit', windowsHide: true });
  }
  for (const file of manifest.mokrew?.browserStyles ?? []) bundleStyles(directory, file);
  for (const entry of manifest.mokrew?.browserBundles ?? []) bundleWebEngine(directory, entry);
  if (name === '@mokrew/document' && process.platform === 'darwin') {
    execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'clang', '-O2', '-fobjc-arc', '-target', macTargetTriple(target.arch, '12.0'),
      '-framework', 'Foundation', '-framework', 'CoreGraphics', '-framework', 'Vision',
      join(directory, 'native', 'vision-ocr.m'), '-o', join(directory, 'dist', 'vision-ocr')], { stdio: 'inherit' });
  }
  if (name === '@mokrew/sand.file' && process.platform === 'darwin') {
    execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'clang', '-O2', '-fobjc-arc', '-target', macTargetTriple(target.arch, '12.0'),
      '-framework', 'Foundation', join(directory, 'native', 'trash-macos.m'), '-o', join(directory, 'dist', 'trash-macos')], { stdio: 'inherit' });
  }
  if (name === '@mokrew/growth.desktop' && includeHelper('growth.desktop/dist/word-grammar', target, assembly.selection)) {
    execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'clang', '-O2', '-fobjc-arc', '-target', macTargetTriple(target.arch, '12.0'),
      '-framework', 'AppKit', join(directory, 'native', 'word-grammar.m'),
      '-o', join(directory, 'dist', 'word-grammar')], { stdio: 'inherit' });
  }
  if (name === '@mokrew/sand.file' && process.platform === 'win32') {
    cpSync(join(directory, 'native', 'trash-windows.ps1'), join(directory, 'dist', 'trash-windows.ps1'));
  }
  if (name === '@mokrew/growth.desktop' && includeHelper('growth.desktop/dist/print-slides-macos', target, assembly.selection)) {
    const output = join(directory, 'dist', 'print-slides-macos');
    execFileSync('/usr/bin/xcrun', ['--sdk', 'macosx', 'swiftc', '-O', '-target', macTargetTriple(target.arch, '12.3'),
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
        '-target', macTargetTriple(target.arch, '12.3'), join(directory, 'native', 'computer-macos.swift'), '-o', output], { stdio: 'inherit' });
      execFileSync('/usr/bin/codesign', ['--force', '--sign', '-', '--identifier', 'app.mokrew.desktop.computer', output]);
    }
  }
  verifyImports(name, directory, manifest);
}
function verifyImports(name, directory, manifest) {
  const edges = new Map();
  const descriptor = join(directory, 'growth.json');
  const checkBoundary = existsSync(descriptor) ? growthBoundary(directory, read(descriptor), manifest.dependencies) : undefined;
  for (const file of files(join(directory, 'dist')).filter(path => path.endsWith('.js'))) {
    const code = readFileSync(file, 'utf8');
    checkBoundary?.(file, code);
    const links = new Set();
    edges.set(slash(relative(directory, file)), links);
    const imports = ts.preProcessFile(code, true, true).importedFiles;
    for (const { fileName: specifier } of imports) {
      if (specifier.startsWith('node:')) continue;
      if (specifier.startsWith('.')) {
        const target = resolve(dirname(file), specifier);
        if (!target.startsWith(join(directory, 'dist') + sep) || !existsSync(target)) {
          throw new Error('包内导入越界或缺失 ' + name + ' ' + specifier);
        }
        links.add(slash(relative(directory, target)));
        continue;
      }
      const dependency = specifier.split('/').slice(0, specifier.startsWith('@') ? 2 : 1).join('/');
      if (dependency.startsWith('@mokrew/growth.')) throw new Error('Growth 运行能力通过 Trait 绑定 ' + name + ' ' + specifier);
      if (!Object.hasOwn(manifest.dependencies ?? {}, dependency)) throw new Error('组件包未声明运行依赖 ' + name + ' ' + specifier);
      const target = packageNames.get(dependency)?.manifest;
      const key = '.' + specifier.slice(dependency.length);
      if (target) links.add({ dependency, key });
      if (target && (!target.exports?.[key]?.default || target.mokrew?.developmentExports?.includes(key))) {
        throw new Error('组件包导入了未公开的入口 ' + name + ' ' + specifier);
      }
    }
  }
  return edges;
}
function entryOf(specifier) {
  const packageName = specifier.split('/').slice(0, 2).join('/');
  const subpath = '.' + specifier.slice(packageName.length);
  const path = packageNames.get(packageName)?.manifest.exports?.[subpath]?.default?.replace(/^\.\//u, '');
  if (!path) throw new Error('平台入口未由包公开 ' + specifier);
  return { package: packageName, path };
}

const compilation = mkdtempSync(join(base, '.compile-'));
try {
  execFileSync(process.execPath, [join(base, 'scripts/check-types.mjs'), '--build-tree', compilation], { stdio: 'inherit' });
  for (const name of ['@mokrew/tree', ...assembly.components]) build(name);
} finally {
  rmSync(compilation, { recursive: true, force: true });
}

mkdirSync(dist, { recursive: true });
const stage = mkdtempSync(join(dist, '.install-'));
try {
  const write = (file, value) => writeFileSync(join(stage, file), value);
  write('package.json', JSON.stringify({ name: root.name, version: root.version,
    ...(development ? { development } : {}), ...metadata(root), private: true, type: 'module', main: assembly.launchers.desktop ? 'desktop.js' : 'cli.js',
    engines: root.engines, bin: Object.fromEntries(Object.entries(root.bin).map(([name, path]) => [name, './' + basename(path)])) }, null, 2) + '\n');
  for (const name of ['cli', 'desktop'].filter(name => assembly.launchers[name])) {
    write(name + '.js', withHeader(name + '.js', [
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
    ].join('\n')));
  }
  const { componentDeclaration, componentEntries } = await import('@mokrew/growth/manifest');
  const components = [];
  const narrowed = new Set();
  for (const name of assembly.components) {
    const { manifest, directory } = packageNames.get(name);
    const descriptors = kinds.filter(kind => existsSync(join(directory, kind + '.json')));
    if (descriptors.length !== 1) throw new Error('组件包必须恰好有一种声明 ' + name);
    const kind = descriptors[0];
    const declaration = read(join(directory, kind + '.json'));
    if (declaration.version !== manifest.version || declaration.entry !== manifest.exports?.['.']?.default) {
      throw new Error('组件包入口或版本与声明不符 ' + name);
    }
    componentDeclaration(manifest, declaration);
    const selected = selectedDeclaration(declaration, assembly.selection, manifest);
    if (selected !== declaration) narrowed.add(name);
    components.push({ kind, package: name, declaration: selected, access: assembly.access[name] ?? [] });
  }
  const lock = { schema: 3, selection: assembly.selection, version: root.version, root: assembly.root, platforms: assembly.platforms, target, choices: assembly.choices,
    bootstrap: assembly.bootstrap.filter(id => components.some(item => item.kind === 'growth' && item.declaration.id === id)),
    launchers: Object.fromEntries(Object.entries(assembly.launchers).map(([name, specifier]) => [name, entryOf(specifier)])),
    packages: {}, components, materials: {} };
  const prepared = new Map();
  for (const name of [...compiled].sort()) {
    const { manifest, directory } = packageNames.get(name);
    const relativeDirectory = 'node_modules/' + name;
    const destination = join(stage, relativeDirectory);
    mkdirSync(destination, { recursive: true });
    for (const part of ['package.json', 'dist', 'assets', 'skills', ...kinds.map(kind => kind + '.json')]) {
      if (existsSync(join(directory, part))) cpSync(join(directory, part), join(destination, part), { recursive: true });
    }
    stagePackage(directory, destination, name);
    const part = components.find(item => item.package === name);
    if (manifest.mokrew?.browserDirectory && !assembly.selection.browser) {
      if (part || manifest.mokrew.browserDirectory !== 'dist/ui') throw new Error('浏览器公共材料的目录无效 ' + name);
      rmSync(join(destination, 'dist/ui'), { recursive: true });
    }
    if (narrowed.has(name)) {
      const source = read(join(destination, part.kind + '.json'));
      const paths = files(destination).map(file => slash(relative(destination, file)));
      const original = componentEntries(source, part.kind, paths);
      const selected = componentEntries(part.declaration, part.kind, paths);
      pruneOmittedModules(destination, original, selected);
      writeSelectedDeclaration(destination, part);
    }
    if (name === '@mokrew/growth.skills') await bundleDocumentSkill(destination, packageNames, new Set(assembly.components));
    if (name === '@mokrew/growth.desktop') {
      writeFileSync(join(destination, 'assets/mokrew.png'), iconPng(512, target.platform === 'darwin'));
    }
    if (name === '@mokrew/growth.web') {
      const { documentExtensions } = await import('@mokrew/contracts/file-format');
      const editors = Object.fromEntries(assembly.selection.formats.map(format => {
        const extensions = documentExtensions[format];
        if (!extensions?.length || extensions.some(ext => !/^\.[a-z0-9]+$/u.test(ext))) throw new Error('缺少有效的文件关联 ' + format);
        return [format, extensions];
      }));
      const page = join(destination, 'assets/index.html');
      const html = readFileSync(page, 'utf8');
      const marker = 'data-document-editors=""';
      if (html.split(marker).length !== 2) throw new Error('工作台缺少唯一的文档安装清单入口');
      writeFileSync(page, html.replace(marker, "data-document-editors='" + JSON.stringify(editors) + "'"));
      // Dialogs, tab menus and print frames can exist without an active editor.
      // Their base rules follow installation. Mounted controls own their own CSS.
      const sheets = components.filter(item => item.declaration.children?.some(child => child.declaration.browser?.clientOnly))
        .map(item => packageNames.get(item.package)).filter(source => source.manifest.mokrew?.panelStyles)
        .sort((a, b) => Number(!!b.manifest.mokrew.documentWorkspace) - Number(!!a.manifest.mokrew.documentWorkspace));
      const panels = join(destination, 'assets/panels.css');
      writeFileSync(panels, [readFileSync(panels, 'utf8'), ...sheets.map(({ directory, manifest }) =>
        readStyles(directory, manifest.mokrew.panelStyles))].join('\n'));
      bundleFileIcons(destination);
      bundleMermaid(destination);
    }
    if (platformAdapters[name]) bindPlatform(name, destination);
    const imports = verifyImports(name, destination, manifest);
    prepared.set(name, { manifest, part, relativeDirectory, destination, imports });
  }
  const modules = runtimeModules(prepared, assembly.selection.browser);
  for (const [name, { manifest, part, destination, imports }] of prepared) {
    const runtime = modules.get(name);
    for (const file of imports.keys()) {
      if (!runtime.entries.has(file)) rmSync(join(destination, file));
    }
    writeFileSync(join(destination, 'package.json'), JSON.stringify(runtime.metadata, null, 2) + '\n');
    const members = files(destination).map(file => slash(relative(destination, file))).sort((a,b) => a.localeCompare(b));
    if (part) componentEntries(part.declaration, part.kind, members);
    lock.packages[name] = { version: manifest.version, files: members };
  }
  stageLicenses(stage, new Map([...prepared].map(([name, item]) => [name,item.destination])), { target, selection: lock.selection });
  lock.browser = browserMaterials(stage, lock);
  if (assembly.selection.browser) {
    const page = join(prepared.get('@mokrew/growth.web').destination, 'assets/index.html');
    const html = readFileSync(page, 'utf8');
    const marker = '<script type="importmap"></script>';
    if (html.split(marker).length !== 2) throw new Error('工作台缺少唯一模块映射入口');
    const map = browserImportMap(lock.browser, modules, components);
    writeFileSync(page, html.replace(marker, '<script type="importmap">' + JSON.stringify(map) + '</script>'));
  }
  for (const [name, { relativeDirectory, destination }] of prepared) {
    const entry = lock.packages[name];
    const fenced = entry.files.map(file => [file, hash(readFileSync(join(destination, file)))]);
    for (const [file, checksum] of fenced) lock.materials[relativeDirectory + '/' + file] = checksum;
    entry.evidence = hash(JSON.stringify(fenced));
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

  const output = join(dist, assembly.output);
  const previous = mkdtempSync(join(dist, '.previous-'));
  try {
    if (existsSync(output)) renameSync(output, join(previous, 'tree'));
    try { renameSync(stage, output) }
    catch (error) {
      if (existsSync(join(previous, 'tree'))) renameSync(join(previous, 'tree'), output);
      throw error;
    }
  } finally { rmSync(previous, { recursive: true, force: true, maxRetries: 5 }) }
  if (assembly.output === 'tree') writeFileSync(join(dist, 'cli.js'), withHeader('cli.js', "#!/usr/bin/env node\nimport './tree/cli.js';\n"), { mode: 0o755 });
  if (assembly.output === 'tree') rmSync(join(dist, 'tui.js'), { force: true });
  console.log('Built ' + compiled.size + ' packages and locked ' + components.length + ' components in dist/' + assembly.output + '.');
} finally { if (existsSync(stage)) rmSync(stage, { recursive: true, force: true }) }
