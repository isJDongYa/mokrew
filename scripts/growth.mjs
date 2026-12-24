#!/usr/bin/env node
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
import { buildSync } from 'esbuild';
import { cpSync, lstatSync, readdirSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { inspectPackage, GrowthCatalogue } from '@mokrew/growth/catalogue';
import { composition } from '@mokrew/trait';
import { withHeader } from './license-headers.mjs';
import { metadata } from './license-policy.mjs';
import { stagePackage, stageLicenses, bundleVendors } from './stage-licenses.mjs';
import { synchronize } from './sync-licenses.mjs';
import { workspacePackages } from './workspace-packages.mjs';
import { copyVendorFiles, writeRuntimeManifest } from './runtime-vendors.mjs';
import { bundleDocumentSkill } from './bundle-document-skill.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const [task, input, output] = process.argv.slice(2);
const json = value => JSON.stringify(value, null, 2) + '\n';
const read = path => JSON.parse(readFileSync(path, 'utf8'));
const write = (path, value) => writeFileSync(path, value, { flag: 'wx' });
if (!input || !['create', 'pack', 'verify'].includes(task)) throw new Error('npm run growth -- create|pack|verify <目录> [输出文件]');
const directory = resolve(input);

function create() {
  const id = basename(directory);
  if (!/^[a-z][a-z0-9.-]+$/u.test(id)) throw new Error('请用 Growth ID 作为目录名');
  mkdirSync(directory);
  const entry = './entry.mjs';
  const version = '1.0.0';
  write(join(directory, 'package.json'), json({ name: id, type: 'module', version, exports: entry }));
  write(join(directory, 'growth.json'), json({
    id, version, entry, isolation: 'process', activation: ['dynamic', 'startup'],
    provides: [{ id: id + '.api', version: 1, interaction: 'call', operations: ['greet'] }],
    needs: [], environment: [], dependencies: [], optionalDependencies: [],
    actions: ['greet'], tools: [id.replace(/[.-]/gu, '_') + '_greet'], views: ['hello'],
    toolDefinitions: [{ name: 'greet', operation: 'greet', description: 'Say hello', readOnly: true }],
    viewDefinitions: [{ id: 'hello', operation: 'greet', label: id }],
  }));
  write(join(directory, 'entry.mjs'), 'export function start() {\n  return { greet({ name } = {}) { return "Hello, " + (name || "Mokrew") } }\n}\n');
  inspectPackage(directory);
  console.log(directory);
}

const vendors = new Set();
const included = new Map();
const inline = new Set();
function bundleBrowser(source, destination) {
  const { metafile, outputFiles } = buildSync({ absWorkingDir:root, write:false, metafile:true, entryPoints: [source], outfile: destination, bundle: true, format: 'esm',
    platform: 'browser', target: 'es2024', legalComments: 'eof' });
  mkdirSync(dirname(destination), { recursive: true });
  writeFileSync(destination, withHeader(destination, outputFiles[0].text));
  bundleVendors(metafile,vendors);
  for (const file of Object.keys(metafile.inputs)) {
    const path = file.replaceAll('\\','/');
    const workspace = /^packages\/([^/]+)\/(?:libraries\/([^/]+)\/)?/u.exec(path);
    if (workspace) inline.add('@mokrew/' + (workspace[2] ?? workspace[1]));
  }
}

// Preserve each Node module's URL, lazy import boundary and top-level await.
// esbuild discovers the runtime closure without flattening it into one file.
function copyServerGraph(entry, owner, target, packages) {
  const { metafile } = buildSync({ absWorkingDir: root, entryPoints: [entry], metafile: true, write: false,
    platform: 'node', bundle: true, format: 'esm', target: 'node24' });
  bundleVendors(metafile,vendors);
  const dependencies = new Set();
  const workspaces = [...packages.values()].sort((a, b) => b.directory.length - a.directory.length);
  for (const file of Object.keys(metafile.inputs)) {
    const source = resolve(root, file);
    const vendor = /^(.*?node_modules\/((?:@[\w-]+\/)?[\w.-]+))\//u.exec(file);
    if (vendor) {
      const dest = join(target, 'node_modules', vendor[2]);
      if (!existsSync(dest)) {
        const directory = join(root, vendor[1]);
        const installed = read(join(directory, 'package.json'));
        copyVendorFiles(directory, dest, installed);
        writeRuntimeManifest(dest, installed);
      }
      if (!existsSync(join(dest, file.slice(vendor[0].length)))) throw new Error('扩展缺少运行依赖 ' + file);
      continue;
    }
    const pkg = workspaces.find(item => source.startsWith(item.directory + sep));
    if (!pkg) throw new Error('未知的运行材料 ' + file);
    const dest = pkg.directory === owner ? target : join(target, 'node_modules', pkg.manifest.name);
    if (dest !== target && !dependencies.has(dest)) {
      dependencies.add(dest);
      stagePackage(pkg.directory,dest,pkg.manifest.name);
      included.set(pkg.manifest.name,dest);
      cpSync(join(pkg.directory, 'package.json'), join(dest, 'package.json'));
      if (existsSync(join(pkg.directory, 'assets'))) cpSync(join(pkg.directory, 'assets'), join(dest, 'assets'), { recursive:true });
      const helper = join(pkg.directory, 'dist/vision-ocr');
      if (existsSync(helper)) cpSync(helper, join(dest, 'dist/vision-ocr'));
    }
    cpSync(source, join(dest, relative(pkg.directory, source)));
  }
}

// Workspace components ship compiled, standalone entry points, including all
// private child entries. The receiving Tree needs neither npm nor the sources.
async function standalone(target, source) {
  const packages = workspacePackages(join(root, 'packages'));
  const { manifest, directory } = source;
  synchronize();
  included.set(manifest.name,target);
  stagePackage(directory,target,manifest.name);
  const declaration = read(join(directory, 'growth.json'));
  const access = read(join(root, 'tree.json')).access[manifest.name];
  if (access) declaration.access = access;
  declaration.isolation ??= 'local';
  const { name, version, type, mokrew } = manifest;
  write(join(target, 'package.json'), json({ name, version, type, ...metadata(manifest), exports: declaration.entry,
    mokrew: mokrew?.document && { document: mokrew.document } }));
  if (existsSync(join(directory, 'assets'))) cpSync(join(directory, 'assets'), join(target, 'assets'), { recursive: true });
  for (const { declaration: d } of composition(declaration)) {
    if (d.browser?.clientOnly) bundleBrowser(join(directory, d.entry), join(target, d.entry));
    else copyServerGraph(join(directory, d.entry), directory, target, packages);
    for (const file of d.resources ?? []) cpSync(join(directory, file), join(target, file));
  }
  const executables = readdirSync(target, { recursive: true }).filter(file => {
    const stat = lstatSync(join(target, file));
    return stat.isFile() && (stat.mode & 0o111);
  }).map(file => file.split(sep).join('/')).sort();
  if (executables.length) declaration.executables = executables;
  write(join(target, 'growth.json'), json(declaration));
  if (existsSync(join(directory, 'skills'))) cpSync(join(directory, 'skills'), join(target, 'skills'), { recursive: true });
  if (mokrew?.panelStyles) cpSync(join(directory, 'src/ui', mokrew.panelStyles), join(target, 'panels.css'));
  if (mokrew?.document) {
    const documents = packages.get('@mokrew/growth.documents');
    await bundleDocumentSkill(target, packages, new Set([documents.manifest.name, name]));
    bundleBrowser(join(documents.directory, 'dist/ui/index.js'), join(target, 'dist/ui/workspace.js'));
    cpSync(join(documents.directory, 'src/ui/panels.css'), join(target, 'workspace.css'));
  }
}

async function pack() {
  const temp = mkdtempSync(join(tmpdir(), 'mokrew-package-'));
  try {
    const source = [...workspacePackages(join(root, 'packages')).values()].find(item => item.directory === directory);
    if (source) {
      await standalone(temp, source);
      const workspaces = workspacePackages(join(root,'packages'));
      const bundles = [...inline].sort().map(name => {
        const item = workspaces.get(name);
        if (!item) throw new Error('无法确认内嵌组件的许可 ' + name);
        const destination = join(temp,'LICENSES/components',name);
        stagePackage(item.directory,destination,name);
        return {name,version:item.manifest.version,license:item.manifest.license};
      });
      stageLicenses(temp,included,{ owner:source, vendors, bundles });
    }
    const info = inspectPackage(source ? temp : directory);
    const path = resolve(output ?? (info.id + '-' + info.version + '.growth'));
    if (path.startsWith(info.directory + sep)) throw new Error('请将归档保存到包目录之外');
    mkdirSync(dirname(path), { recursive: true });
    const files = [...info.files.keys()].sort().map(file => [file, readFileSync(join(info.directory, file)).toString('base64')]);
    write(path, JSON.stringify({ schema: 'mokrew.growth/1', digest: info.evidence, files }));
    console.log(path, info.evidence);
  } finally { rmSync(temp, { recursive: true, force: true }) }
}
if (task === 'create') create();
else if (task === 'pack') await pack();
else {
  const temp = mkdtempSync(join(tmpdir(), 'mokrew-verify-'));
  try {
    const catalogue = new GrowthCatalogue(temp, [], [], write);
    const pack = await catalogue.inspect(directory, false, new AbortController().signal, fetch);
    console.log(pack.id, pack.version, pack.evidence);
  } finally { rmSync(temp, { recursive: true, force: true }) }
}
