// Diagnostic only. Count actual MTX decoder invocations without replacing its output.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1', '__echoink_document_fixtures__/pptx'));
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime/';
const load = file => import(pathToFileURL(join(tree,'node_modules/@mokrew',file)));
const file = join(fixtures, 'pptx-50-mtx-compressed-embedded-font.pptx');
const input = readFileSync(file);
const sha = b => createHash('sha256').update(b).digest('hex');
const calls = [];
globalThis.__pptxMtxProbe = (input, config) => calls.push({ bytes: input.length, cap: config.maxOutputBytes });
const hooks = registerHooks({
  resolve(specifier, context, next) {
    if (specifier !== 'mtx-decompressor' || !context.parentURL.endsWith('/presentation/embeddedFonts.js'))
      return next(specifier, context);
    const real = next(specifier, context).url;
    const source = 'import {decompressMtx as decode} from ' + JSON.stringify(real)
      + ';export function decompressMtx(bytes,config){globalThis.__pptxMtxProbe(bytes,config);return decode(bytes,config)}';
    return { shortCircuit: true, url: 'data:text/javascript,' + encodeURIComponent(source) };
  },
});
const { createPptxDocumentSession: open } = await load(runtime + 'session.js');
const { pptxPreviewResource } = await load(runtime + 'render/presentationProjection.js');
const { readOoxmlArchive, writeOoxmlArchive } = await load('document/dist/opc/opc/package.js');
hooks.deregister();

const original = readOoxmlArchive(input);
const mtx = 'ppt/fonts/awesome.fntdata';
const info = session => session.ast().presentation.embeddedFonts[0].variants.regular;
const reference = '30c0dcd407769157fa0dcaae11ad7a85d08f0a5e22baa2dd67a44486fe6c11de';

test('P097 each session registers its own MTX once and returns isolated preview bytes', () => {
  assert.equal(calls.length, 0);
  const first = open(file, input);
  try {
    assert.equal(calls.length, 1);
    assert.equal(info(first).encoding, 'eot-mtx');
    const second = open('fresh.pptx', Buffer.from(input));
    try {
      assert.equal(calls.length, 2);
      assert.deepEqual(info(second), info(first));
      assert.equal(info(second).status, 'available');
      const copy = first.readPreviewResource(mtx);
      assert.equal(sha(copy.bytes), reference);
      copy.bytes.fill(0);
      assert.equal(sha(first.readPreviewResource(mtx).bytes), reference);
      assert.equal(calls.length, 2);
      assert.equal(sha(second.readPreviewResource(mtx).bytes), reference);
      assert.equal(calls.length, 2);
      assert.equal(sha(second.readPreviewResource(mtx).bytes), reference);
      assert.equal(calls.length, 2);
      assert.equal(sha(second.readPart(mtx)), sha(original.get(mtx)));
      assert.ok(calls.every(call => call.cap === 64 * 1024 * 1024));
    } finally { second.close(); }
  } finally { first.close(); }
});

test('P097 same name and length, modified header or malformed stream must revalidate', () => {
  const alt = Buffer.from(original.get(mtx));
  const count = calls.length;
  alt[28] ^= 1;
  const modified = new Map(original);
  modified.set(mtx, alt);
  const valid = open(file, writeOoxmlArchive(modified));
  try {
    assert.equal(info(valid).status, 'available');
    assert.equal(sha(valid.readPreviewResource(mtx).bytes), reference);
    assert.equal(calls.length, count + 1);
  } finally { valid.close(); }
  const start = alt.length - alt.readUInt32LE(4);
  alt.fill(0, start);
  const damaged = open(file, writeOoxmlArchive(modified));
  try {
    assert.equal(info(damaged).status, 'unsupported');
    assert.equal(info(damaged).resourceId, undefined);
    assert.throws(() => damaged.readPreviewResource(mtx), /not found/);
    assert.equal(sha(damaged.readPart(mtx)), sha(alt));
    assert.equal(calls.length, count + 2);
  } finally { damaged.close(); }
  alt.set(original.get(mtx));
  const restored = open(file, writeOoxmlArchive(modified));
  try {
    assert.equal(info(restored).status, 'available');
    assert.equal(info(restored).encoding, 'eot-mtx');
    assert.equal(sha(restored.readPreviewResource(mtx).bytes), reference);
    assert.equal(calls.length, count + 3);
  } finally { restored.close(); }
});

test('Resource lookup follows the current immutable AST and reads MIME from the active revision', () => {
  const session = open(file, input);
  try {
    const ast = session.ast();
    assert.ok(Object.isFrozen(ast.resourcePaths));
    assert.equal(pptxPreviewResource(ast, mtx).mimeType, 'font/ttf');
    assert.equal(pptxPreviewResource({ ...ast, resourceMimeTypes: { [mtx]: 'application/octet-stream' } }, mtx).mimeType, 'application/octet-stream');
    assert.equal(pptxPreviewResource({ ...ast, resourcePaths: Object.freeze([]) }, mtx), undefined);
    assert.equal(pptxPreviewResource(ast, mtx).mimeType, 'font/ttf');
    const invalid = 'ppt/fonts/../fonts/awesome.fntdata';
    const changed = { ...ast, resourcePaths: [mtx, invalid] };
    assert.equal(pptxPreviewResource(changed, invalid), undefined);
    assert.ok(pptxPreviewResource(changed, mtx));
    changed.resourcePaths.shift();
    assert.equal(pptxPreviewResource(changed, mtx), undefined);
    assert.throws(() => pptxPreviewResource({}, mtx), /AST/);
  } finally { session.close(); }
});

for (const name of ['pptx-55-audio-video-captions.pptx','pptx-81-reusable-survey-prism-model.pptx']) {
  test('Repeated resource reads remain independent · ' + name, () => {
    const bytes = readFileSync(join(fixtures, name));
    const archive = readOoxmlArchive(bytes);
    const session = open(name, bytes);
    try {
      const paths = session.ast().source.resources.map(r => r.partPath);
      assert.equal(paths.length, name.startsWith('pptx-55') ? 4 : 2);
      for (const path of paths) {
        const first = session.readPreviewResource(path);
        assert.equal(sha(first.bytes), sha(archive.get(path)));
        first.bytes.fill(0);
        const repeat = session.readPreviewResource(path);
        assert.equal(sha(repeat.bytes), sha(archive.get(path)));
        assert.equal(first.mimeType, repeat.mimeType);
      }
    } finally { session.close(); }
  });
}
