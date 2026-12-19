import { buildSync } from 'esbuild';

function* views(declaration) {
  if (declaration.browser) yield declaration.browser;
  for (const child of declaration.children ?? []) yield* views(child.declaration);
}

/** Resolve emitted ESM, including literal import() edges, against the staged installation. */
export function browserMaterials(stage, lock) {
  const files = new Set();
  const entries = [];
  for (const part of lock.components) for (const browser of views(part.declaration)) {
    const root = 'node_modules/' + part.package + '/';
    for (const entry of browser.entries) {
      if (!/^dist\/ui\/[\w./-]+\.js$/u.test(entry) || !lock.packages[part.package].files.includes(entry)) {
        throw new Error('浏览器入口未锁定 ' + entry);
      }
      entries.push(root + entry);
    }
    for (const file of lock.packages[part.package].files) {
      if (browser.assets.some(prefix => file === prefix || prefix.endsWith('/') && file.startsWith(prefix))) {
        if (!file.startsWith('assets/')) throw new Error('组件公开材料路径越界 ' + file);
        files.add(root + file);
      }
    }
  }
  if (entries.length) {
    const { metafile } = buildSync({ absWorkingDir: stage, entryPoints: entries,
      bundle: true, platform: 'browser', format: 'esm', outdir: 'browser-graph', write: false, metafile: true });
    for (const file of Object.keys(metafile.inputs)) {
      const path = file.replaceAll('\\', '/');
      if (!Object.hasOwn(lock.materials, path) || !path.endsWith('.js')) throw new Error('浏览器依赖未锁定 ' + path);
      files.add(path);
    }
  }
  return [...files].sort();
}
