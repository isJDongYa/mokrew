import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const base='pdf-49-canal-map-background-and-image-watermark.pdf';
const insert='comparison-50-native-page-import-link.pdf';
const source='pdf-47-viewport-physical-scale.pdf';
const review='pdf-18-annotation-review-and-measurement.pdf';
const blend='pdf-56-native-transparency-compositing.pdf';
const tagged='pdf-67-native-accessible-reading.pdf';
export const pdfPageImportFixtures=[base,insert,source,review,blend,tagged];
const paper=n=>`.pdf-stage[data-page="${n}"] canvas.pdf-page`;
const button=label=>`button[aria-label=${JSON.stringify(label)}]`;
const picker='.path-picker[open]';
const tablist='.document-ribbon:not([hidden])';
const preview='dialog.pdf-page-import-preview[open]';

export async function checkPdfPageImportDesktop(context) {
  const { activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm }=context;
  const backups = new Map(pdfPageImportFixtures.map(name=>[name,readFileSync(join(project,name))]));
  const pick = name=>`${picker} .path-picker-row[data-path=${JSON.stringify(join(project,name))}]`;
  const native = async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const label=title=>`.form-popover input[aria-label=${JSON.stringify(title)}]`;
  const choose=async names=>{
    for (const name of names) {
      await until(()=>evaluate('Boolean('+ui(pick(name))+')'),'choose fixture '+name);
      await evaluate(`${ui(pick(name))}.dispatchEvent(new MouseEvent('click',{bubbles:true,ctrlKey:true}))`);
    }
    await hit('confirm the selected PDF source files',picker+' '+button('确认')+':not(:disabled)');
    await until(()=>evaluate('!'+ui(picker)),'close the source file picker');
  };
  const pageTools=async ()=>{
    await hit('enter native PDF editing','button.document-mode[aria-label="编辑"]');
    await hit('open the page organization ribbon',tablist+' [role=tab][aria-label="页面"]');
  };
  const confirm=button('确认页面变更')+':enabled';
  const confirmPreview=async count=>{
    await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(preview+' .pdf-page-import-thumb img')+').length==='+count
      +' && Boolean('+ui(preview+' '+confirm)+')'),'render actual native thumbnails before confirmation').catch(async error=>{
      await shot('pdf-page-preview-diagnostic');
      const contents=await evaluate(ui(preview)+'?.textContent');
      throw new Error(error.message+' '+JSON.stringify({count,contents}),{cause:error});
    });
    await hit('confirm the reviewed native page sequence',preview+' '+confirm);
    await until(()=>evaluate('!'+ui(preview)),'close the completed page preview');
  };
  const cancelPreview=()=>hit('cancel the separate proposed PDF changes',preview+' '+button('取消'));
  async function insertRange(file,range,position='2') {
    await hit('insert specified pages from a PDF',tablist+' '+button('从 PDF 插入页面'));
    await choose([file]);
    await valueOf(label('来源页码范围，留空导入全部'),range);
    await valueOf(label('插入后起始页码'),position);
    await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
    await waitForForm();
  }
  const onPage=async (number,needle)=>{
    const data=await native(number);
    assert.ok(data.pages[0].textItems.some(item=>item.text.includes(needle)),`page ${number} includes ${needle}`);
    return data;
  };
  await resize(1590,990);
  await openOffice(base,paper(1));
  await pageTools();
  await hit('preview the actual blank page location',tablist+' '+button('插入空白页'));
  const blank=preview+' [data-destination="2"]';
  await until(()=>evaluate('Boolean('+ui(blank+' img')+')'),'preview one blank page at the proposed physical position');
  assert.match(await evaluate(ui(blank)+'?.textContent'),/第 2 页.*空白页/u);
  await shot('pdf-insertion-line-and-blank-page-projection');
  await cancelPreview();
  assert.equal((await native(1)).pageCount,3);
  await hit('preview the blank page insertion again',tablist+' '+button('插入空白页'));
  await confirmPreview(1);
  await until(async()=>(await native(2)).pageCount===4,'insert the reviewed blank page into the native tree');
  const empty=await native(2);
  assert.deepEqual(empty.pages[0].textItems,[]);
  await hit('duplicate the actual selected blank page',tablist+' '+button('复制页'));
  await until(async()=>(await native(3)).pageCount===5,'create a separate duplicate of the chosen blank page');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("3 /")'),'navigate to the newly copied page');
  for (const count of [4,3]) {
    await hit('undo the individual native page operation','.office-quick-actions '+button('撤销')+':enabled');
    await until(async()=>(await native(1)).pageCount===count,'undo just one native page operation');
  }
  await insertRange(insert,'1');
  await until(()=>evaluate(ui(preview+' [role=status]')+'?.textContent.includes("未选中的来源页")'),
    'explain the retained link whose real destination was omitted');
  assert.equal(await evaluate('Boolean('+ui(preview+' '+confirm)+')'),false);
  await cancelPreview();
  assert.equal((await native(1)).pageCount,3);
  await insertRange(tagged,'1');
  await until(()=>evaluate(ui(preview+' [role=status]')+'?.textContent.includes("结构标签")'),'report the actual tagged source limitation before writing');
  await cancelPreview();
  assert.equal((await native(1)).pageCount,3);

  await insertRange(insert,'1–2');
  await until(()=>evaluate('Boolean('+ui(preview+' [data-destination="3"] .pdf-page-import-thumb img')+')'),
    'render the second expected source page in sequence before writing');
  assert.equal(await evaluate(ui(preview+' [data-destination="3"]')+'?.dataset.rotation'),'90');
  assert.match(await evaluate(ui(preview+' .pdf-page-import-summaries')+'?.textContent'),/内部链接已映射到新页 1/u);
  await shot('pdf-insert-preview-real-pages-and-link-remap');
  await confirmPreview(2);
  await until(async()=>(await native(1)).pageCount===5,'insert just the two requested PDF pages');
  const imported=await onPage(2,'UPPER RED TIDE LOWER');
  assert.equal(imported.pages[0].annotations.find(item=>item.subtype==='Link').destination.pageNumber,3);
  const rotated=await onPage(3,'Source Rotate 90');
  assert.equal(rotated.pages[0].rotation,90);
  assert.equal(rotated.pageLabels.find(item=>item.pageNumber===3).label,'SHEET-8');
  await hit('select the original first page for replacement','.office-nav [data-office-pdf-page="1"]');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("1 /")'), 'activate the actual original first page before replacing it');
  await until(()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))'),
    'settle the replacement command for the first native page');
  await hit('replace the first page using the selected external page',tablist+' '+button('用文件页面替换'));
  await choose([source]);
  await valueOf(label('来源页码'),'3');
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  await waitForForm();
  await confirmPreview(1);
  await until(async()=>(await native(1)).pages[0].textItems.some(item=>item.text.includes('Engineering sheet')),
    'replace the existing first page with the actual third engineering page');
  assert.equal((await native(1)).pageCount,5);
  assert.equal((await native(1)).pages[0].userUnit,2);
  await hit('merge two specified PDFs through the page ribbon',tablist+' '+button('合并 PDF 文件'));
  await choose([review,blend]);
  await confirmPreview(5);
  await until(async()=>(await native(1)).pageCount===10,'append both complete native input documents in the selected order');
  const reviewPage=await onPage(6,'Shipment review drawing');
  assert.ok(reviewPage.pages[0].annotations.some(item=>item.subtype==='Text'));
  await onPage(7,'Handoff review');
  await onPage(8,'Page blend-mode array');
  await saveDocument();
  const saved=join(project,base);
  assert.deepEqual(readFileSync(saved).subarray(0,backups.get(base).length),backups.get(base));
  for (const [name,bytes] of backups) if (name!==base) assert.deepEqual(readFileSync(join(project,name)),bytes);
  assert.match(execFileSync('pdfinfo',[saved],{encoding:'utf8'}),/^Pages:\s+10$/m);
  await reopenSavedOffice(base,paper(1));
  await onPage(1,'Engineering sheet');
  await valueOf('.document-reading-controls input[aria-label="页码"]','2');
  await hit('follow the imported native internal link from the reopened PDF','.pdf-stage[data-page="2"] .pdf-internal-link');
  await until(()=>evaluate(`Boolean(${ui(paper(3))}) && ${ui('.pdf-page-status')}?.textContent.includes('3 /')`),
    'the external source link follows its remapped target in this PDF');
  await shot('checklist-pdf-imported-link-rotated-page-reopened');
  const savedProof = savedChecklistSamples ?? project;
  mkdirSync(savedProof,{recursive:true});
  const witness = join(savedProof,'pdf-49-external-pages-native-reopened.pdf');
  copyFileSync(saved,witness);
  for (const [output,input,sourcePage] of [[1,source,3],[2,insert,1],[3,insert,2],[6,review,1],[8,blend,1]]) {
    const before=join(savedProof,`raster-page-${output}-source`),after=join(savedProof,`raster-page-${output}-merged`);
    const raster=(path,page,target)=>execFileSync('pdftoppm',['-cropbox','-r','36','-f',String(page),'-l',String(page),'-singlefile','-png',path,target]);
    raster(join(project,input),sourcePage,before);
    raster(witness,output,after);
    assert.deepEqual(readFileSync(before+'.png'),readFileSync(after+'.png'),`source PDF paint preserved on merged page ${output}`);
  }
  passed('PDF-E105','PDF-E107','PDF-E114');
}
