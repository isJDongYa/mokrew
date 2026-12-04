import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const strict='docx-95-strict-web-handover.docx';
const transitional='docx-95-transitional-print-handover.docx';
const invalid='docx-95-strict-invalid-lexicals.docx';
const room='.document-body .office-page:not(.word-measure):not([hidden])';
const flow=room+'[data-word-layout="web"]';
const page=room+'[data-document-page="1"]';
const schema='.word-schema-dialog[open]';
const editing='.document-mode[aria-label="编辑"]';
const amendment='Review stamp applied without changing the source display options.';
export const wordSourceLexicalFixtures=[strict,transitional,invalid];

export async function checkDocxSourceLexicals(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,click,valueOf,toggleMax,project,savedChecklistSamples,
    ui,waitForForm,passed }=context;
  const shown=(selector,value)=>until(()=>evaluate(ui(selector)+'?.innerText.includes('+JSON.stringify(value)+')'),'paint '+value);
  const webMode='.document-reading-controls button[aria-label="网页布局"]';
  async function paintedLayout(root, web, good) {
    await shown(root,'Calibrated specimen');
    const selector=JSON.stringify(root);
    const state=await evaluate(`(() => {
      const root=document.querySelector(${selector});
      const leaf=fragment=>Array.from(root.querySelectorAll('span')).find(span=>!span.children.length && span.innerText.trim()===fragment);
      const p=Array.from(root.querySelectorAll('p')).find(paragraph=>paragraph.textContent.startsWith('Public log entry'));
      const specimen=leaf('Calibrated specimen');
      return {
        weights: specimen && [getComputedStyle(specimen).fontWeight,specimen.style.getPropertyValue('--run-size'),specimen.style.color],
        shownText: p?.innerText, sourceText:p?.textContent,
        tables:Array.from(root.querySelectorAll('.grid-table'),table=>table.style.width),
      };
    })()`);
    assert.deepEqual(state.weights,good?['700','16pt','rgb(65, 102, 147)']:['400','','']);
    assert.deepEqual(state.tables,good?['62.5%','216pt']:['360pt','216pt']);
    for (const marker of ['Suppress this in paginated and web layouts.','Suppress this through the character style.']) {
      assert.ok(state.sourceText.includes(marker),marker);
      assert.equal(state.shownText.includes(marker),false,marker);
    }
    assert.equal(state.shownText.includes('Suppress this in web layout only.'),!web);
    assert.ok(state.shownText.includes('Keep this with an explicit false.'));
    assert.ok(state.shownText.includes('Keep this despite the character style.'));
  }
  async function nativeEdit(name, root) {
    const path=join(project,name);
    const source=unzipSync(readFileSync(path));
    await hit('enter native Word editing',editing);
    await hit('open the native insert ribbon','[role=tab][aria-label="插入"]');
    await hit('add a native paragraph after the source settings','.document-ribbon button[aria-label="插入段落"]');
    await until(()=>evaluate('Boolean('+ui('.form-popover textarea')+')'),'show the source paragraph editor');
    await valueOf('.form-popover textarea',amendment);
    await click('.form-popover button[type=submit]');
    await waitForForm();
    await saveDocument();
    const written=unzipSync(readFileSync(path));
    assert.deepEqual(Object.keys(source).filter(part=>!Buffer.from(source[part]).equals(Buffer.from(written[part]))),['word/document.xml']);
    const before=Buffer.from(source['word/document.xml']).toString();
    const after=Buffer.from(written['word/document.xml']).toString();
    for (const pattern of [/<w:rPr>[\s\S]*?<\/w:rPr>/gu,/<w:tblW\b[^>]*\/>/gu,/<w:pg(Sz|Mar)\b[^>]*\/>/gu]) {
      assert.deepEqual(after.match(pattern),before.match(pattern));
    }
    await reopenSavedOffice(name,root);
    await shown(root,amendment);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(path,join(savedChecklistSamples,name.replace('.docx','-desktop-reopened.docx')));
    }
  }

  await openOffice(strict,flow);
  await until(()=>evaluate(ui(webMode)+'?.getAttribute("aria-pressed") === "true"'),'honor web layout from the Strict settings part');
  await paintedLayout(flow,true,true);
  await shot('checklist-docx-95-source-web-mode');
  await hit('change the local reader to paginated mode',webMode);
  await paintedLayout(page,false,true);
  await shot('checklist-docx-95-paginated-web-hidden-source');
  await hit('return to the authored web layout',webMode);
  await nativeEdit(strict,flow);
  await paintedLayout(flow,true,true);
  await shot('checklist-docx-95-reopened-strict-web-mode');
  await toggleMax(false);

  await openOffice(transitional,page);
  await paintedLayout(page,false,true);
  await nativeEdit(transitional,page);
  await paintedLayout(page,false,true);
  await shot('checklist-docx-95-transitional-reopened');
  await toggleMax(false);

  await openOffice(invalid,page);
  await paintedLayout(page,false,false);
  await hit('enter editing to inspect the invalid Strict source',editing);
  await hit('open File in the active Word ribbon','.document-ribbon:not([hidden]) .office-file-menu');
  await hit('validate values against the Strict schemas','[role=menuitem][aria-label="验证 XML 模式"]');
  await shown(schema+' [role=status]','2 个部件有错误');
  for (const token of ['1e2','601%','2500','word/fontTable.xml']) await shown(schema+' .word-schema-issues',token);
  await shot('checklist-docx-95-invalid-source-diagnostics');
  await click(schema+' button[aria-label="关闭"]');
  await toggleMax(false);
  passed('DOCX-P181','DOCX-P239');
}
