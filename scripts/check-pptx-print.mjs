import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-print');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const fixture = join(fixtures, 'pptx-42-notes-and-handout-masters.pptx');
const source = readFileSync(fixture);
const settingsPart = 'ppt/presProps.xml';

test('PPTX-E344 and PPTX-E345 save the print selection and preserve the original hidden-slide states', () => {
  const native = createPptxDocumentSession(fixture, source);
  let saved;
  try {
    const flags = native.ast().presentation.slides.map(slide => slide.hidden);
    assert.deepEqual(flags, [false, false, false, true, false, false]);
    assert.throws(() => native.apply({ kind: 'presentation.setPrintProperties', printWhat: 'handouts5' }), /Invalid PPTX print output/u);
    assert.throws(() => native.apply({ kind: 'presentation.setPrintProperties', printHiddenSlides: '1' }), /Invalid PPTX print hidden slides/u);
    assert.equal(native.apply({ kind: 'presentation.setPrintProperties', printWhat: 'notes',
      colorMode: 'gray', printHiddenSlides: true }).changed, true);
    assert.equal(native.state().legacyFallbackCount, 0);
    assert.equal(native.ast().presentation.printProperties.printWhat, 'notes');
    assert.equal(native.ast().presentation.printProperties.printHiddenSlides, true);
    assert.deepEqual(native.ast().presentation.slides.map(slide => slide.hidden), flags);
    saved = native.serialize();
  } finally { native.close(); }
  const original = unzipSync(source);
  const changed = unzipSync(saved);
  for (const name of Object.keys(original)) if (name !== settingsPart) assert.deepEqual(changed[name], original[name], name);
  assert.match(Buffer.from(changed[settingsPart]).toString(), /<p:prnPr prnWhat="notes" clrMode="gray" hiddenSlides="1" scaleToFitPaper="1"/u);
  const reopened = createPptxDocumentSession(fixture, saved);
  try {
    const presentation = reopened.ast().presentation;
    assert.deepEqual(presentation.printProperties, {
      printWhat: 'notes', colorMode: 'gray', printHiddenSlides: true, scaleToFitPaper: true,
    });
    assert.equal(presentation.slides[3].hidden, true);
    assert.equal(presentation.slides[0].notes.text.includes('Slide 1 briefing notes'), true);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-42-notes-print-settings-reopened.pptx'), saved);
});
