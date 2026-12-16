import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession: open } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const file = 'powerpoint-interop/V011-master-font-and-placeholder.pptx';
const original = readFileSync(join(process.argv[2], file)), out = resolve(process.argv[3]);
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const parts = unzipSync(original), slide = 'ppt/slides/slide1.xml', layout = 'ppt/slideLayouts/slideLayout6.xml';
const namespace = 'http://schemas.microsoft.com/office/powerpoint/2023/02/main';
const editions = process.env.MOKREW_OOXML_2026_SCHEMA_DIR ? ['ecma-2016', 'iso-2026'] : ['ecma-2016'];
mkdirSync(out, { recursive: true });
const report = { file, input: sha(original), build: readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim(), cases: [] };
const detail = (doc, shapeId) => {
  const { name, placeholder, placeholderSources, modificationId } = doc.preview({
    view: 'pptx-agent-ast', selector: { scope: 'shape', page: 1, shapeId, detail: true },
  }).pptx.shape;
  return { name, placeholder, placeholderSources, modificationId };
};
const inspect = doc => ['2', '3', '4'].map(id => detail(doc, id));
// A witness URI identifies this test fixture. The extension payload is
// identified by the qualified element per MS-PPTX 2.22.1.1, 5.20.
function slot(index, choices, ns = namespace) {
  const type = '<q:type>' + choices.map(name => '<q:' + name + '/>').join('') + '</q:type>';
  return '<p:ph idx="' + index + '"><p:extLst><p:ext uri="urn:mokrew:test:placeholder-type">' +
    '<q:phTypeExt xmlns:q="' + ns + '">' + type + '</q:phTypeExt></p:ext></p:extLst></p:ph>';
}
const template = Buffer.from(parts[layout]).toString()
  .replace('<p:ph type="dt" sz="half" idx="10"/>', slot(10, ['cameo']))
  .replace('<p:ph type="ftr" sz="quarter" idx="11"/>', slot(11, ['unknown']));
for (const [label, left, right, choices, ns = namespace] of [
  ['local', 10, 11, ['cameo']], ['swapped', 11, 10, ['unknown']],
  ['vendor', 10, 11, ['cameo'], 'urn:mokrew:test:foreign'],
  ['two-choices', 10, 11, ['cameo', 'unknown']], ['empty', 10, 11, []],
]) {
  const xml = Buffer.from(parts[slide]).toString().replace(/<p:cNvPr id="([34])"[^>]*>[\s\S]*?<p:nvPr\/>/gu,
    (match, id) => match.replace('<p:nvPr/>', '<p:nvPr>' + (id === '3' ? slot(left, choices, ns) :
      slot(right, [right === 10 ? 'cameo' : 'unknown'])) + '</p:nvPr>'));
  const inputs = { ...parts, [slide]: Buffer.from(xml), [layout]: Buffer.from(template) };
  const path = join(out, label + '.pptx');
  writeFileSync(path, zipSync(inputs));
  const bytes = readFileSync(path), session = open(path, bytes);
  const row = { label, sha256: sha(bytes), outputs: [] };
  try {
    const baseline = row.baseline = inspect(session);
    assert.equal(baseline[0].placeholder.type, 'title');
    assert.equal(baseline[0].placeholder.extendedType, undefined);
    for (const [i, idx] of [[1, left], [2, right]]) {
      const { placeholder, placeholderSources: sources } = baseline[i];
      const expected = idx === 10 ? 'cameo' : 'unknown';
      assert.equal(placeholder.index, idx);
      assert.equal(placeholder.type, 'obj');
      assert.equal(sources.layout.partPath, layout);
      assert.equal(sources.layout.shapeId, idx === 10 ? '3' : '4');
      assert.equal(sources.layout.index, idx);
      assert.equal(sources.layout.extendedType, expected);
      assert.equal(placeholder.extendedType, i === 1 && (ns !== namespace || choices.length !== 1) ? undefined : expected);
      assert.equal(placeholder.extensionIssue, i === 1 && choices.length !== 1 ? 'invalid-placeholder-type' : undefined);
    }
    assert.equal(sha(session.serialize()), sha(bytes));
    const command = { kind: 'presentation.setShapeName', slideId: session.ast().presentation.slides[0].id, shapeId: '3', name: 'renamed ' + label };
    const initial = session.ast();
    session.preflight(command); assert.strictEqual(session.ast(), initial);
    assert.ok(session.apply(command).changed);
    const next = session.ast(), wanted = inspect(session);
    assert.deepEqual(wanted, baseline.map((shape, i) => i === 1 ? { ...shape, name: command.name } : shape));
    assert.ok(session.undo()); assert.strictEqual(session.ast(), initial);
    assert.ok(session.redo()); assert.strictEqual(session.ast(), next);
    assert.equal(session.state().legacyFallbackCount, 0);
    for (const archiveMode of ['incremental', 'full']) {
      const target = join(out, label + '-' + archiveMode + '.pptx');
      writeFileSync(target, session.serialize({ archiveMode }));
      const output = readFileSync(target), saved = unzipSync(output), cold = open(target, output);
      try {
        assert.deepEqual(inspect(cold), wanted);
        assert.deepEqual(Object.keys(saved).filter(key => !Buffer.from(saved[key]).equals(inputs[key])), [slide]);
        const raw = Buffer.from(saved[slide]).toString();
        assert.equal(raw.match(/<q:phTypeExt\b[^>]*>[\s\S]*?<\/q:phTypeExt>/gu).length, 2);
        for (const part of [slide, layout]) for (const edition of editions) {
          const validation = await cold.validateSchema({ part, edition });
          assert.equal(validation.invalidParts, 0, JSON.stringify(validation.issues.slice(0, 1)));
        }
        row.outputs.push({ archiveMode, sha256: sha(output), editions });
      } finally { cold.close(); }
    }
    report.cases.push(row);
  } finally { session.close(); }
}
writeFileSync(join(out, 'placeholder-extension.json'), JSON.stringify(report, null, 2) + '\n');
console.log('PPTX placeholder types: 5 source variants, 10 saved copies, slide and layout validation');
