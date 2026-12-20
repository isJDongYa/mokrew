import { mkdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

export const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
export const treeLock = join(tree, 'tree-lock.json');
export const packageFile = file => join(tree, 'node_modules/@mokrew', file);
export const installed = file => import(pathToFileURL(packageFile(file)));
export const buildId = () => readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();

export function documentCheck(format, name) {
  const testRoot = process.env.MOKREW_TEST1_DIR;
  if (!testRoot) throw new Error('Set MOKREW_TEST1_DIR to the root containing __echoink_document_fixtures__.');
  const root = resolve(testRoot);
  const fixtures = join(root, '__echoink_document_fixtures__', format);
  const output = resolve(process.env.MOKREW_CHECKLIST_SAVED ?? 'dist/test-results', format + '-' + name);
  mkdirSync(output, { recursive: true });
  return { root, fixtures, output };
}

// A browser download can create the destination before its contents arrive.
// Return the exact completed buffer the caller should inspect.
export function downloadedZip(path) {
  let bytes;
  try { bytes = readFileSync(path); }
  catch (error) {
    if (error.code === 'ENOENT') return;
    throw error;
  }
  const minimum = Math.max(0, bytes.length - 22 - 0xffff);
  for (let end = bytes.length - 22; end >= minimum; end--) {
    if (bytes.readUInt32LE(end) === 0x06054b50 && end + 22 + bytes.readUInt16LE(end + 20) === bytes.length)
      return bytes;
  }
}
