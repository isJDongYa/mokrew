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
import { execFileSync } from 'node:child_process';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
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
  await until(()=>evaluate(ui(preview+' .pdf-page-import-summaries')+'?.textContent.includes("结构标签")'),'preview a migrated tag hierarchy before writing');
  assert.ok(await evaluate('Boolean('+ui(preview+' '+confirm)+')'));
  await cancelPreview();
  assert.equal((await native(1)).pageCount,3);

  await insertRange(insert,'1–2');
  await until(()=>evaluate('Boolean('+ui(preview+' [data-destination="3"] .pdf-page-import-thumb img')+')'),
    'render the second expected source page in sequence before writing');
  assert.equal(await evaluate(ui(preview+' [data-destination="3"]')+'?.dataset.rotation'),'90');
  assert.match(await evaluate(ui(preview+' .pdf-page-import-summaries')+'?.textContent'),/内部链接已映射到新页 1/u);
  assert.match(await evaluate(ui(preview+' .pdf-import-placement')+'.textContent'),/原页 1.*之后.*原页 2.*之前/u);
  await shot('pdf-insert-preview-real-pages-and-link-remap');
  await cancelPreview();
  assert.equal((await native(1)).pageCount,3);
  await insertRange(insert,'1–2');
  await confirmPreview(2);
  await until(async()=>(await native(1)).pageCount===5,'insert just the two requested PDF pages');
  const imported=await onPage(2,'UPPER RED TIDE LOWER');
  assert.equal(imported.pages[0].annotations.find(item=>item.subtype==='Link').destination.pageNumber,3);
  const rotated=await onPage(3,'Source Rotate 90');
  assert.equal(rotated.pages[0].rotation,90);
  assert.equal(rotated.pageLabels.find(item=>item.pageNumber===3).label,'SHEET-8');
  for(const [name,count] of [['撤销',3],['重做',5]]){
    await hit('import '+name,'.office-quick-actions '+button(name)+':enabled');
    await until(async()=>(await native(1)).pageCount===count,'page count after '+name);
  }
  assert.equal((await native(2)).pages[0].annotations.find(item=>item.subtype==='Link').destination.pageNumber,3);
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
  for(const [name,count] of [['撤销',5],['重做',10]]){
    await hit('merge '+name,'.office-quick-actions '+button(name)+':enabled');
    await until(async()=>(await native(1)).pageCount===count,'merge count after '+name);
  }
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

const oldForm='pdf-17-field-data-and-flatten.pdf';
const art='pdf-06-vector-color-and-fonts.pdf';
const inventory='pdf-53-harbor-tagged-page-duplication.pdf';
export const pdfCoreReplacementFixtures=[oldForm,art];
export const pdfCoreTaggedCopyFixtures=[inventory,tagged];

async function withPageTree(ctx,file){
  const {activeDocument,evaluate,hit,host,openOffice,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,
    shot,ui,until,valueOf,waitForForm}=ctx;
  const {owner,tool}=await import('./check-pdf-core-metrics-desktop.mjs');
  await resize(1590,990);
  await owner(ctx);
  await openOffice(file,paper(1));
  const id=await activeDocument();
  const native=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const status=()=>host.runtime.dispatch('document.status',{id});
  const apply=async edit=>tool(ctx,'document_edit',{id,revision:(await status()).revision,edit});
  const shown=async()=>{
    const tree=await native(1);
    return evaluate('Boolean(document.querySelector(\'[data-pdf-revision="'+tree.astRevision.revision+'"]\'))');
  };
  await hit('打开 PDF 编辑器','button.document-mode[aria-label="编辑"]');
  const tab=async()=>hit('显示页面组织工具',tablist+' [role=tab][aria-label="页面"]');
  await tab();
  const show=async n=>{
    await until(shown,'等待最新页面树');
    await hit('选择第 '+n+' 页','.office-nav [data-office-pdf-page="'+n+'"]');
    await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("'+n+' /")'),'切到页面 '+n);
    await until(()=>evaluate('Boolean('+ui(paper(n))+')'),'绘制页面 '+n);
  };
  const stageFile=async(title,name,fields)=>{
    await hit(title,tablist+' '+button(title));
    const path=join(project,name);
    const choice=picker+' .path-picker-row[data-path='+JSON.stringify(path)+']';
    await hit('选择来源文件 '+name,choice);
    await hit('确认来源 PDF',picker+' '+button('确认')+':enabled');
    await until(()=>evaluate('!'+ui(picker)),'关闭来源选择器');
    for(const [label,value,control='input'] of fields)
      await valueOf('.form-popover '+control+'[aria-label="'+label+'"]',value);
    await evaluate(ui('.form-popover form')+'.requestSubmit()');
    await waitForForm();
    return until(()=>evaluate('Boolean('+ui(preview+' '+button('确认页面变更')+':enabled')+') && '+
      ui(preview+' .pdf-page-import-summaries')+'?.textContent'),'显示实际插页预演和影响范围').catch(async error=>{
        throw new Error(error.message+' '+await evaluate(ui(preview)+'?.textContent'));
      });
  };
  const confirm=async()=>{
    await hit('确认页面变更',preview+' '+button('确认页面变更')+':enabled');
    await until(()=>evaluate('!'+ui(preview)),'完成插页事务');
    await until(shown,'显示改动后的页面');
  };
  const history=async(label,check)=>{
    await until(shown,'等待撤销或重做前的页面');
    await hit(label,'.office-quick-actions '+button(label)+':enabled');
    await until(check,label+'后核验关联');
    await until(shown,label+'后重新同步页面');
  };
  const out=savedChecklistSamples??project;
  const persist=async name=>{
    await until(shown,'核对保存前修订');
    await saveDocument();
    await reopenSavedOffice(file,paper(1));
    await shot('pdf-core-'+name);
    copyFileSync(join(project,file),join(out,name+'.pdf'));
  };
  const save=(name,data)=>writeFileSync(join(out,name+'.json'),JSON.stringify(data));
  return {native,apply,tab,show,stageFile,confirm,history,persist,save};
}

export async function checkPdfCoreReplacementDesktop(ctx){
  const {native,apply,tab,show,stageFile,confirm,history,persist,save}=await withPageTree(ctx,oldForm);
  const edits=[{operation:'addLinkAnnotation',pageNumber:1,x:12,y:12,width:70,height:18,target:{kind:'page',pageNumber:2}},{operation:'addOutlineItem',title:'Settlement',pageNumber:2,parentOutlineId:null},{operation:'addNamedDestination',name:'detail',pageNumber:2,fit:'XYZ',parameters:[45,510,1]},{operation:'setPageLabelRange',pageNumber:2,style:'D',start:15,prefix:'Inv-'}];
  await apply({operation:'batch',edits});
  await show(2);
  await tab();
  const count=async()=>(await native(2)).pages[0].annotations.length;
  assert.equal(await count(),5);
  const summary=await stageFile('用文件页面替换',art,[['来源页码','1'],['旧页交互对象','fields','select']]);
  for(const text of ['Inv-15','Settlement','detail','链接','intake.manifestRef','intake.route','labels','47 0','移除旧批注 49 0'])
    assert.ok(summary.includes(text),summary);
  await ctx.shot('pdf-core-replacement-dependencies');
  await confirm();
  assert.equal(await count(),4);
  await history('撤销',async()=>await count()===5);
  await history('重做',async()=>await count()===4);
  await persist('replacement');
  assert.equal(await count(),4);
  const one=await native(1),two=await native(2);
  assert.ok(one.pages[0].annotations.some(a=>a.destination?.pageNumber===2));
  assert.ok(two.pageLabels.some(item=>item.pageNumber===2&&item.label==='Inv-15'));
  assert.ok(one.outline.some(row=>row.title==='Settlement'));
  save('replacement',{summary,ids:two.pages[0].annotations.map(a=>a.id),label:two.pageLabels,outline:one.outline});
}

export async function checkPdfCoreTaggedCopyDesktop(ctx){
  const {native,apply,tab,show,stageFile,confirm,history,persist,save}=await withPageTree(ctx,inventory);
  const edit=label=>ctx.hit(label,tablist+' '+button(label)+':enabled');
  const keys=async()=>(await native(1)).logicalStructure.parentTree.entries.map(e=>e.key);
  await edit('复制页');
  await ctx.until(async()=>(await native(1)).pageCount===3,'创建独立的标签页副本');
  assert.deepEqual(await keys(),[2,6,7]);
  await show(1);
  await apply({operation:'deletePage',pageNumber:1});
  await history('撤销',async()=>(await keys()).length===3);
  await history('重做',async()=>(await keys()).length===2);
  assert.deepEqual(await keys(),[6,7]);
  const result=await native(1);
  const copied=result.logicalStructure.parentTree.entries.find(e=>e.key===7).elementRefs;
  assert.deepEqual(result.pages[0].markedContent.map(m=>m.elementIds[0]),copied.map(r=>'struct:'+r));
  const previews=[];
  for(const n of [3,4]){
    await tab();
    const summary=await stageFile('从 PDF 插入页面',tagged,[['来源页码范围，留空导入全部','1'],['插入后起始页码',String(n)]]);
    assert.ok(summary.includes('结构标签'));
    if(n===4)assert.match(summary,/manifestRef \(2\)/u);
    previews.push(summary);
    await ctx.shot('pdf-core-import-tagged-'+n);
    await confirm();
    await ctx.until(async()=>(await native(1)).pageCount===n,'让表单和结构随页面迁入');
    await history('撤销',async()=>(await native(1)).pageCount===n-1);
    await history('重做',async()=>(await native(1)).pageCount===n);
  }
  await persist('tagged-merge');
  const reopened=await native(1);
  const fields=reopened.formFields.map(f=>f.name);
  assert.deepEqual(fields,['manifestRef','manifestRef (2)']);
  assert.deepEqual(await keys(),[6,7,8,9,10,11]);
  assert.deepEqual(reopened.pages[0].markedContent.map(m=>m.elementIds[0]),copied.map(r=>'struct:'+r));
  save('tagged-merge',{copied,previews,fields,keys:await keys()});
}

const divider='pdf-09-page-organization.pdf';
export const dividerSamples=[divider,base];
export async function replaceDivider(ctx){
  const {native,apply,tab,show,stageFile,confirm,history,persist,save}=await withPageTree(ctx,divider);
  const source=readFileSync(join(ctx.project,base));
  // The original divider is empty of interactions. Exercise both an incoming
  // reference and a removable link on the test copy before changing its size.
  const link=(pageNumber,destination)=>({operation:'addLinkAnnotation',pageNumber,x:12,y:12,width:64,height:15,target:{kind:'page',pageNumber:destination}});
  await apply({operation:'batch',edits:[link(1,3),link(3,2)]});
  await show(3);
  await tab();
  const before=(await native(3)).pages[0];
  const text=p=>p.textItems.map(i=>i.text).join('');
  assert.ok(text(before).includes('Divider'));
  const summary=await stageFile('用文件页面替换',base,[['来源页码','1'],['旧页交互对象','fields','select']]);
  console.log('PDF divider replacement',summary);
  assert.match(summary,/DIVIDER/);
  assert.match(summary,/保留入站引用.*链接/);
  assert.match(summary,/移除旧批注 \d+ 0/);
  await ctx.shot('pdf-divider-dependencies');
  await confirm();
  const check=async replaced=>{
    const one=await native(1),two=await native(2),three=await native(3);
    return three.pageCount===6 && one.pages[0].annotations.some(a=>a.destination?.pageNumber===3)
      &&two.pages[0].annotations.some(a=>a.destination?.pageNumber===4)
      &&one.outline.some(r=>r.title==='Calibration bookmark')
      &&three.pageLabels.some(item=>item.pageNumber===3&&item.label==='DIVIDER')
      &&(replaced?text(three.pages[0]).includes('Canal map')&&!three.pages[0].annotations.length:
        text(three.pages[0])===text(before)&&three.pages[0].annotations.some(a=>a.destination?.pageNumber===2));
  };
  assert.ok(await check(true));
  await history('撤销',()=>check(false));
  await history('重做',()=>check(true));
  await persist('replaced-divider');
  assert.ok(await check(true));
  assert.deepEqual(readFileSync(join(ctx.project,base)),source);
  save('replaced-divider',{summary,pages:(await native(1)).pageLabels,bookmark:(await native(1)).outline});
}
