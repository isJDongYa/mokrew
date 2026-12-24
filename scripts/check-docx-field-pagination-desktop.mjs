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
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { archiveHeading, fieldPaginationFixtures, firstHeading } from './docx-field-pagination-cases.mjs';
import { probe } from './check-docx-page-geometry-desktop.mjs';

export { fieldPaginationFixtures };

export async function checkDocxFieldDigits(context) {
  return checkDocxFieldPagination(context,96);
}
export async function checkDocxFieldPagination(context, prefix = 0) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, activeDocument, waitForForm,
    resize, project, savedChecklistSamples, toggleMax, ui, host, valueOf } = context;
  const [name] = fieldPaginationFixtures;
  const paper=probe(context,name),versions=[];
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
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

  if (prefix) {
    const cover=Array.from({length:prefix},(_,i)=>'<w:p><w:r><w:t>Index '+(i+1)+'</w:t><w:br w:type="page"/></w:r></w:p>').join('');
    paper.prepare(xml=>xml.replace('<w:body>','<w:body>'+cover).replace('<w:pgNumType w:start="8"','<w:pgNumType w:start="1"'));
  }
  await resize(1720, 1020);
  await openOffice(name, '.office-page');
  const initial = await headingPage(firstHeading);
  assert.equal(initial, prefix?'97':'8');
  const titles=(await read()).blocks.filter(b=>b.outlineLevel===0).map(b=>b.text);
  assert.equal(titles.length,20);
  const tocPages=()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(body)}),p=>({
    label:p.dataset.pageLabel,
    entries:Array.from(p.querySelectorAll('p[data-paragraph]'),b=>[b.dataset.paragraph,b.textContent])
  }))`);
  const before=await tocPages();
  if(prefix)assert.equal(before.length,99);
  assert.equal(before.filter(p=>p.entries.some(([,t])=>t.includes('Previous commissioning contents'))).length,1);
  const baseline=await status();
  const undoRedo=async(label,beforeEdit,afterEdit)=>{
    const cursor=(await status()).cursor;
    for(const [direction,goal,match] of [['撤销',cursor-1,beforeEdit],['重做',cursor,afterEdit]]){
      await hit(label+' '+direction,button(direction));
      const state=await until(async()=>{
        const s=await status();
        return s.cursor===goal&&await match(await read())&&s;
      },label+' '+direction+' native history');
      versions.push({label,direction,cursor:state.cursor,revision:state.revision});
    }
  };
  async function verifyPublished(label){
    const pin=await status();
    const inspected=await host.runtime.dispatch('document.preview',{id:pin.id});
    assert.equal(inspected.document.revision,pin.revision);
    const doc=inspected.content.word;
    const pages=await paper.pages(label+'-published'),drawn=await tocPages();
    const rows=titles.map(title=>{
      const heading=doc.blocks.find(b=>b.text===title);
      const row=expectedTableRow(doc,title);
      assert.ok(row, title);
      const target=pages.find(p=>p.items.some(i=>i.paragraphId===heading.id));
      const entry=pages.find(p=>p.items.some(i=>i.paragraphId===row.id));
      assert.ok(target&&entry,title+' has an AST and page location');
      assert.equal(row.text,title+'\t'+target.label);
      assert.ok(drawn[entry.physical-1].entries.some(([id,t])=>id===row.id&&t.startsWith(title)&&t.endsWith(target.label)),title);
      assert.ok(drawn[target.physical-1].entries.some(([id,t])=>id===heading.id&&t.trim()===title),title);
      return {title,entry:entry.physical,target:target.physical,printed:target.label};
    });
    assert.deepEqual([...new Set(rows.map(r=>r.entry))],[prefix+1,prefix+2]);
    assert.equal(pages.length,before.length+1);
    assert.equal(field(doc,'NUMPAGES').result,String(pages.length));
    assert.equal(field(doc,'PAGEREF ArchiveTarget \\h').result,rows.find(r=>r.title===archiveHeading).printed);
    assert.equal((await status()).revision,pin.revision);
    versions.push({label,cursor:pin.cursor,revision:pin.revision,count:pages.length,rows});
    return rows;
  }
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
      return label && label !== initial && Boolean(await evaluate(`document.querySelectorAll(${JSON.stringify(body)})[${prefix}]?.innerText.includes('Intake readings')`));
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
    if(prefix){
      assert.equal(iterations[0].count,99);
      assert.equal(iterations.at(-1).count,100);
      assert.equal(delayed.length,3);
    }
    assert.equal((await status()).cursor,baseline.cursor+1);
    await undoRedo('contents',w=>!expectedTableRow(w,firstHeading)&&w.blocks.some(b=>b.text.includes('Previous commissioning contents')),
      w=>expectedTableRow(w,firstHeading)?.text===firstHeading+'\t'+after);
    await shot('docx-79-stabilized-contents');

    await hit('Refresh page-sensitive native body fields', button('更新所有正文域'));
    await until(async () => field(await read(), 'PAGEREF ArchiveTarget \\h')?.result === delayed,
      'The body page-reference cache agrees with the actual settled page');
    word = await read();
    const count = await evaluate(`document.querySelectorAll(${JSON.stringify(body)}).length`);
    assert.equal(field(word, 'NUMPAGES').result, String(count));
    assert.ok((await evaluate('window.wordFieldLayoutPasses')).some(pass => pass.kind === 'word.refreshFields'));
    assert.equal((await status()).cursor,baseline.cursor+2);
    await undoRedo('body',w=>field(w,'NUMPAGES').result==='0'&&field(w,'PAGEREF ArchiveTarget \\h').result==='0',
      w=>field(w,'NUMPAGES').result===String(count)&&field(w,'PAGEREF ArchiveTarget \\h').result===delayed);
    const published=await verifyPublished('current');
    await saveDocument();
    assert.equal((await status()).dirty,false);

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
    assert.deepEqual(await verifyPublished('reopened'),published);
    paper.report('fl19-settled',{before:before.map(p=>p.label),iterations,versions});
    await toggleMax(false);
  } finally {
    await evaluate('window.restoreWordFieldLayoutFetch?.()');
  }
  passed('DOCX-R059', 'DOCX-V110','FL-19');
}
