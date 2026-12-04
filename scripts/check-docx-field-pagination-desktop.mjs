import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { archiveHeading, fieldPaginationFixtures, firstHeading } from './docx-field-pagination-cases.mjs';

export { fieldPaginationFixtures };

export async function checkDocxFieldPagination(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, activeDocument, waitForForm,
    resize, project, savedChecklistSamples, toggleMax, ui, host, valueOf } = context;
  const [name] = fieldPaginationFixtures;
  const body = '.document-body .office-page[data-document-page]';
  const button = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const headingPage = heading => evaluate(`(() => {
    const node = [...document.querySelectorAll(${JSON.stringify(body + ' p[data-paragraph]')})]
      .find(p => p.innerText.trim() === ${JSON.stringify(heading)});
    return node?.closest('[data-document-page]')?.dataset.pageLabel;
  })()`);
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
  const expectedTableRow = (word, title) => word.blocks.find(item => item.type === 'paragraph' && item.text.startsWith(title + '\t'));
  const field = (word, instruction) => word.fields.find(item => item.instruction === instruction);

  await resize(1720, 1020);
  await openOffice(name, '.office-page');
  const initial = await headingPage(firstHeading);
  assert.equal(initial, '8');
  await shot('docx-79-before-field-pagination');
  await hit('Edit the native Word document', 'button.document-mode[aria-label="编辑"]');
  await hit('Open References', '[role=tab][aria-label="引用"]');

  await evaluate(`(() => {
    const saved = window.fetch;
    window.wordFieldLayoutPasses = [];
    window.fetch = function (url, options) {
      if (url === '/api/action' && typeof options?.body === 'string') {
        const request = JSON.parse(options.body);
        if (request.action === 'document.preview' && request.args.view === 'word-field-layout') {
          const command = request.args.command;
          window.wordFieldLayoutPasses.push({ kind: command.kind, count: command.pagination.count });
        }
      }
      return saved.call(this, url, options);
    };
    window.restoreWordFieldLayoutFetch = () => { window.fetch = saved };
  })()`);
  try {
    await hit('Update the original native table of contents', button('更新目录'));
    const scope = '.form-popover [aria-label="更新范围"]';
    await until(() => evaluate('Boolean(' + ui(scope) + ')'), 'The native TOC update scope is available');
    await valueOf(scope, 'all');
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();

    await until(async () => {
      const label = await headingPage(firstHeading);
      return label && label !== initial && Boolean(await evaluate(`document.querySelector(${JSON.stringify(body)})?.innerText.includes('Intake readings')`));
    }, 'Adding the actual contents rows shifts the earliest body heading onto a later page');
    const after = await headingPage(firstHeading);
    const delayed = await headingPage(archiveHeading);
    assert.ok(delayed);
    let word = await read();
    assert.equal(expectedTableRow(word, firstHeading)?.text, firstHeading + '\t' + after);
    assert.equal(expectedTableRow(word, archiveHeading)?.text, archiveHeading + '\t' + delayed);
    assert.equal(await evaluate('document.querySelector(".tab[data-active=true] .tab-dirty").hidden'), false);
    const iterations = await evaluate('window.wordFieldLayoutPasses.filter(i => i.kind === "word.updateHeadingContents")');
    assert.ok(iterations.length >= 2 && iterations.length <= 4);
    await shot('docx-79-stabilized-contents');

    await hit('Refresh page-sensitive native body fields', button('更新所有正文域'));
    await until(async () => field(await read(), 'PAGEREF ArchiveTarget \\h')?.result === delayed,
      'The body page-reference cache agrees with the actual settled page');
    word = await read();
    const count = await evaluate(`document.querySelectorAll(${JSON.stringify(body)}).length`);
    assert.equal(field(word, 'NUMPAGES').result, String(count));
    assert.ok((await evaluate('window.wordFieldLayoutPasses')).some(pass => pass.kind === 'word.refreshFields'));
    await saveDocument();

    const bytes = readFileSync(join(project, name));
    const archive = unzipSync(bytes);
    const xml = Buffer.from(archive['word/document.xml']).toString();
    assert.ok(xml.includes('PAGEREF ArchiveTarget'));
    assert.ok(xml.includes('NUMPAGES'));
    assert.match(xml, /<w:fldSimple w:instr="PAGEREF _Toc/u);
    assert.doesNotMatch(xml, /Previous commissioning contents/u);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      writeFileSync(join(savedChecklistSamples, 'docx-79-saved-field-pagination.docx'), bytes);
    }

    await reopenSavedOffice(name, '.office-page');
    word = await read();
    assert.equal(await headingPage(firstHeading), after);
    assert.equal(await headingPage(archiveHeading), delayed);
    assert.equal(expectedTableRow(word, firstHeading)?.text, firstHeading + '\t' + after);
    assert.equal(expectedTableRow(word, archiveHeading)?.text, archiveHeading + '\t' + delayed);
    assert.equal(field(word, 'PAGEREF ArchiveTarget \\h').result, delayed);
    assert.equal(field(word, 'NUMPAGES').result, String(count));
    await shot('docx-79-reopened-stabilized-field-pages');
    await toggleMax(false);
  } finally {
    await evaluate('window.restoreWordFieldLayoutFetch?.()');
  }
  passed('DOCX-R059', 'DOCX-V110');
}
