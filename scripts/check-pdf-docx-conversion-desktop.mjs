import assert from 'node:assert/strict';
import {copyFileSync,existsSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const fixture='pdf-88-tagged-and-inferred-word-conversion.pdf';
const converted=fixture.replace(/\.pdf$/u,'.docx');
export const pdfDocxConversionFixtures=[fixture];

export async function checkPdfDocxConversionDesktop({openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,waitForForm,
  shot,toggleMax,resize,passed,savedChecklistSamples,workspace}) {
  const nativePdf='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const modal='.pdf-docx-conversion[open]';
  const preview=modal+' .pdf-docx-conversion-pages .office-page';
  const paper='.document-pages[data-word-pages] .office-page';
  const expected=['Harbor operations','Gate 2 stays closed until the second watch arrives.','Departure','Proceed at slack tide.',
    'Maritime clearance granted.','The untagged second page has two physical lines in one paragraph.','This line starts a new paragraph.'];
  await resize(1530,950);
  await openOffice(fixture,nativePdf);
  await hit('switch the PDF to native editing','button.document-mode[aria-label="编辑"]');
  await hit('select the conversion ribbon',ribbon+'[role=tab][aria-label="转换"]');
  await hit('choose the PDF Word text conversion',ribbon+'button[aria-label="预览文字转 Word"]');
  await valueOf('.form-popover input[aria-label="转换页码范围"]','1-2');
  await hit('preview text flow from both PDF pages','.form-popover button[type=submit]');
  await waitForForm();
  await until(()=>evaluate('Boolean('+ui(preview)+')'),'render the actual Word page in the PDF conversion dialog');
  const rendered=selector=>evaluate(String.raw`(() => {
    const page=${ui(selector)};
    const text=page.innerText.replace(/\s+/g,' ');
    const index=words=>words.map(word=>text.indexOf(word));
    const paragraphs=[...page.querySelectorAll('.office-paragraph,.word-paragraph,p')];
    const heading=paragraphs.find(p=>p.textContent.includes('Harbor operations'));
    const body=paragraphs.find(p=>p.textContent.includes('Gate 2 stays closed'));
    return {positions:index(${JSON.stringify(expected)}),text,
      heading:heading?.firstElementChild && getComputedStyle(heading.firstElementChild).fontWeight,
      body:body?.firstElementChild && getComputedStyle(body.firstElementChild).fontWeight};
  })()`);
  const convertedPage=await rendered(preview);
  assert.ok(convertedPage.positions.every((value,index)=>value>=0 && (!index || value>convertedPage.positions[index-1])));
  assert.doesNotMatch(convertedPage.text,/ARTIFACT|all clear token/u);
  assert.equal(convertedPage.heading,'700');
  assert.equal(convertedPage.body,'400');
  await shot('pdf-88-native-docx-reflow-preview');
  const saved=join(project,converted);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download the actual DOCX that was rendered',modal+' button[aria-label="下载 DOCX"]');
  await until(()=>existsSync(saved),'save the converted native Word file');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  await hit('close conversion preview',modal+' button[aria-label="关闭"]');
  await toggleMax(false);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  await openOffice(converted,paper);
  const native=(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.word;
  assert.deepEqual(native.blocks.map(p=>p.text),expected);
  assert.deepEqual(native.outline.map(p=>[p.level,p.text]),[[0,expected[0]],[1,expected[2]]]);
  const reopened=await rendered(paper);
  assert.deepEqual(reopened.positions,convertedPage.positions);
  await shot('pdf-88-downloaded-word-native-reopened');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(saved,join(savedChecklistSamples,converted));
  }
  await toggleMax(false);
  passed('PDF-E213');
}

const tableFile='pdf-84-tagged-and-ruled-table-conversion.pdf';
export const pdfCoreWordFixtures=[tableFile,'pdf-20-scanned-registration-and-ocr.pdf'];
export async function checkPdfCoreWordDesktop(ctx){
  const {owner,page}=await import('./check-pdf-core-metrics-desktop.mjs');
  const {openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,waitForForm,
    shot,toggleMax,resize,savedChecklistSamples,workspace,saveDocument}=ctx;
  const {execFileSync}=await import('node:child_process');
  const {readFileSync}=await import('node:fs');
  const paper='.document-pages[data-word-pages] .office-page';
  const modal='.pdf-docx-conversion[open]';
  await resize(1640,1000);
  await owner(ctx);
  const convert=async (file,range,mode)=>{
    await openOffice(file,page(1));
    const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
    if((await status()).mode!=='edit')await hit('edit the PDF','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','wait for live editing');
    await hit('convert the PDF','[role=tab][aria-label="转换"]');
    await hit('open Word options','button[aria-label="预览文字转 Word"]');
    await valueOf('.form-popover input[aria-label="转换页码范围"]',range);
    await valueOf('.form-popover select[aria-label="版面模式"]',mode);
    await resize(1190, 795);
    const form = '.form-popover';
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    assert.deepEqual(await evaluate('Array.from(' + ui(form) + '.querySelectorAll("input,select"), field => field.value)'), [range, mode]);
    await shot('conversion-' + mode + '-resized');
    await resize(1640, 1000);
    await until(() => evaluate('Boolean(' + ui(form + ' button[type=submit]:enabled') + ')'),
      'retain the conversion request while the ribbon reflows');
    await hit('build native Word model and reopen it','.form-popover button[type=submit]');
    await waitForForm();
    await until(()=>evaluate('Boolean('+ui(modal+' .office-page')+')'),'render the reopened model');
    await hit('inspect the conversion totals and omissions',modal+' summary');
  };
  await convert(pdfCoreWordFixtures[1],'1-2','fixed');
  await until(()=>evaluate(`[...document.querySelectorAll('${modal} img')].filter(i=>i.naturalWidth>0).length===2`),
    'display both physical images from Word media');
  const activeStyles = () => evaluate("Array.from(document.head.querySelectorAll('style[data-document-ui]'), s=>s.dataset.documentUi).sort().join(',')");
  assert.equal(await activeStyles(), 'docx,pdf');
  await shot('word-page-images');
  await hit('close fixed layout',modal+' button[aria-label="关闭"]');
  await until(async () => await activeStyles() === 'pdf', 'unmount the converted preview and retain the PDF editor');
  await toggleMax(false);
  const original=readFileSync(join(project,tableFile));
  await convert(tableFile,'1','flow');
  assert.match(await evaluate(ui(modal+' .pdf-conversion-details')+'.textContent'),/表格 2，单元格 18/);
  await shot('word-conversion-data');
  const name=tableFile.replace('.pdf','.docx'),path=join(project,name);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download native tables',modal+' button[aria-label="下载 DOCX"]');
  await until(()=>existsSync(path),'save the converted Word document');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,'before-'+name));
  await hit('close the Word preview',modal+' button[aria-label="关闭"]');
  await toggleMax(false);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  await owner(ctx);
  await openOffice(name,paper);
  const projectWord=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.word;
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  if((await state()).mode!=='edit')await hit('edit the converted document','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await state()).mode==='edit','edit the Word AST');
  const w=await projectWord();
  const p=w.blocks.find(b=>b.text==='Inspection ledger');
  const cell=w.blocks.filter(b=>b.type==='table')[1].rows[1].cells[1].blocks[0];
  assert.equal(cell.text,'5.25');
  const id=await activeDocument();
  await host.runtime.dispatch('document.command',{id,revision:(await state()).revision,command:{kind:'document.batch',
    commands:[{kind:'word.setParagraph',paragraphId:p.id,runs:[{text:'Updated ledger'}]},
      {kind:'word.setParagraph',paragraphId:cell.id,runs:[{text:'7.75'}]}]}});
  const check=async(after)=>until(async()=>{
    const m=await projectWord();
    return m.blocks.some(b=>b.text===(after?'Updated ledger':'Inspection ledger'))&&
      m.blocks.filter(b=>b.type==='table')[1]?.rows[1].cells[1].blocks[0].text===(after?'7.75':'5.25')&&
      await evaluate(`[...document.querySelectorAll('${paper} table')].some(t=>t.textContent.includes('${after?'7.75':'5.25'}'))`);
  },'inspect version of edited paragraph and native table cell '+after);
  await check(true);
  await hit('undo both edits','.office-quick-actions button[aria-label="撤销"]:enabled');
  await check(false);
  await hit('redo both edits','.office-quick-actions button[aria-label="重做"]:enabled');
  await check(true);
  await saveDocument();
  await reopenConvertedOffice(ctx,name,paper);
  await check(true);
  await shot('word-cell-after-edit-reopen');
  if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,'after-'+name));
  execFileSync(process.env.MOKREW_PDF_PYTHON??'python3',['-c',
    'from docx import Document;import sys;w=Document(sys.argv[1]);assert w.tables[1].cell(1,1).text=="7.75" and any(p.text=="Updated ledger" for p in w.paragraphs)',path]);
  assert.deepEqual(readFileSync(join(project,tableFile)),original);
}

export async function reopenConvertedOffice(ctx,name,surface){
  const {activeDocument,host,toggleMax,hit,until,evaluate,ui,openOffice}=ctx;
  const id=await activeDocument();
  const state=await host.runtime.dispatch('document.status',{id});
  assert.equal(state.dirty,false);
  const tab='.tab button.title[aria-label='+JSON.stringify(name)+']';
  await toggleMax(false);
  await hit('close the saved Office document',tab+' ~ .tab-close');
  await until(()=>evaluate('!'+ui(tab)),'remove the saved Office tab');
  await host.runtime.dispatch('document.discard',{id});
  await openOffice(name,surface);
  const reopened=await activeDocument();
  assert.notEqual(reopened,id);
  const current=await host.runtime.dispatch('document.status',{id:reopened});
  assert.equal(current.dirty,false);
  if(current.mode==='edit')await hit('switch the reopened output to reading mode','button.document-mode[aria-label="只读"]');
  await until(async()=>(await host.runtime.dispatch('document.status',{id:reopened})).mode==='read',
    'read the saved native output');
}
