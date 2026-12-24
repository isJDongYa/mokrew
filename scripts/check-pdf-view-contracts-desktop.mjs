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
import { hash as sha } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {resolvePdfFixture} from './pdf-edit-cycle.mjs';

const root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pdf');
const corpus=readdirSync(root);
const fixture=n=>n===84?'pdf-84-tagged-and-ruled-table-conversion.pdf':resolvePdfFixture(corpus,n);
const cases={2:geometry,5:languages,8:versions,17:fields,19:annotations,48:stationery,82:origin,84:tables,88:word,91:contents};
const selected=process.env.MOKREW_PDF_VIEW_CASE?.split(',').map(Number)??Object.keys(cases).map(Number);
for(const n of selected)assert.ok(Object.hasOwn(cases,n),'Unknown PDF view case '+n);
const extra={17:'pdf-17-field-import.xfdf',19:'pdf-19-review-exchange.xfdf'};
export const viewFixtures=selected.flatMap(n=>[fixture(n),...(extra[n]?[extra[n]]:[])]);
const canvas='canvas.pdf-page';

export async function checkViewContracts(ctx) {
  const {host,workspace,openOffice,activeDocument,shot,project,savedChecklistSamples:out,
    hit,ui,evaluate,until,resize,saveDocument,reopenSavedOffice,toggleMax}=ctx;
  await resize(1460,980);
  for(const [index,n] of selected.entries()){
    if(index)await toggleMax(false);
    const name=fixture(n),path=join(project,name),before=readFileSync(path);
    await openOffice(name,canvas);
    let id=await activeDocument();
    const send=(method,args={})=>host.runtime.dispatch('document.'+method,{workspace:workspace.id,id,...args});
    if((await send('status')).mode!=='edit')await hit('enter the file-tree copy','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('!!'+ui('button.document-mode[aria-label="只读"]:not([aria-busy])')),'editor ready');
    const status=()=>send('status');
    const initial=await status();
    const snapshot=async(view,opts={})=>send('preview',{view,...opts});
    const preview=async(...args)=>(await snapshot(...args)).content;
    const workbench=page=>preview('workbench',{page});
    const apply=async(edit,revision)=>send('pdfEdit',{edit,revision:revision??(await status()).revision});
    const report={name,sha256:sha(before),initial};
    const observe=async step=>{
      await until(()=>evaluate('!!'+ui(canvas)+'?.width'),'render active PDF');
      await shot('pdf-view-'+n+'-'+step);
    };
    let published=false;
    const roundTrip=async(check,undo)=>{
      const after=await status();
      assert.equal(after.cursor,initial.cursor+1);
      assert.ok(after.dirty);
      await check();
      await observe('edited');
      await send('command',{direction:'undo'});
      assert.equal((await status()).cursor,initial.cursor);
      await undo();
      await observe('undo');
      await send('command',{direction:'redo'});
      assert.equal((await status()).cursor,after.cursor);
      await check();
      await observe('redo');
      assert.deepEqual(readFileSync(path),before);
      await saveDocument();
      const saved=readFileSync(path);
      assert.notDeepEqual(saved,before);
      writeFileSync(join(out,name),saved);
      report.saved=sha(saved);
      await reopenSavedOffice(name,canvas);
      id=await activeDocument();
      await check();
      await observe('reopened');
      published=true;
    };
    const asset=(file,bytes)=>{
      writeFileSync(join(out,file),bytes);
      return {file,digest:sha(bytes),size:bytes.length};
    };
    console.log('Opening view',name);
    await observe('input');
    const input=extra[n]&&readFileSync(join(project,extra[n]),'utf8');
    await cases[n]({id,host,send,status,snapshot,preview,workbench,apply,roundTrip,report,input,asset,out});
    report.final=await status();
    assert.equal(report.final.dirty,false);
    if(!published) {
      assert.deepEqual(report.final,initial);
      assert.deepEqual(readFileSync(path),before);
      await observe('dismissed');
    }
    if(input)assert.equal(readFileSync(join(project,extra[n]),'utf8'),input);
    writeFileSync(join(out,'view-'+n+'.json'),JSON.stringify(report,null,2));
    console.log('Verified view',name);
  }
}

async function geometry({snapshot,preview,id,report,workbench}) {
  const {content,pdfOutput}=await snapshot('compare-pdf',{referenceId:id,leftPage:1,rightPage:2});
  const sizes=(await workbench(1)).pageSizes;
  assert.deepEqual(sizes.slice(0,2).map(s=>s.rotation),[0,90]);
  assert.ok(content.changedPixels>0&&content.dimensionsChanged);
  assert.deepEqual([pdfOutput.pages,pdfOutput.reference.pages],[[1],[2]]);
  assert.ok(content.changes.length);
  for(const [number,key] of [[1,'before'],[2,'after']]){
    const page=await preview('compare-pdf-page',{page:number});
    const dims=sizes[number-1];
    assert.deepEqual([page.page,page.width,page.height],[number,dims.width,dims.height]);
    const tokens=content.changes.flatMap(row=>row[key]);
    assert.ok(tokens.length);
    for (const {box,text} of tokens){
      assert.ok(box[0]<box[2]&&box[1]<box[3]&&box.every(n=>n>=0&&n<=1));
      assert.ok(page.tokens.some(t=>t.text===text&&t.box.every((v,i)=>v===box[i])));
    }
    report[key]={page:number,rotation:dims.rotation,width:page.width,height:page.height,tokens};
  }
  report.output=pdfOutput;
}

async function languages({preview,report}){
  const result=await preview('ocr-languages');
  assert.ok(result.available);
  assert.ok(result.languages.includes('zh-Hans')&&result.languages.includes('en-US'));
  assert.equal(new Set(result.languages).size,result.languages.length);
  report.languages=result;
}

async function versions({snapshot,workbench,status,id,report,apply,roundTrip}){
  const text='UNSAVED REVISION';
  const words=async()=> (await workbench(1)).pages[0].textItems.map(t=>t.text);
  const before=await words();
  await apply({operation:'appendText',pageNumber:1,text,fontSize:15,x:48,y:88});
  const edited=await status();
  const {content,pdfOutput}=await snapshot('compare-pdf',{pdfSource:'active',referenceId:id,referencePdfSource:'saved',leftPage:1,rightPage:1});
  assert.equal(pdfOutput.origin.kind,'active');
  assert.equal(pdfOutput.reference.origin.kind,'saved');
  assert.equal(pdfOutput.origin.documentRevision,edited.revision);
  assert.equal(pdfOutput.reference.origin.ast.revision,0);
  assert.notDeepEqual(pdfOutput.origin.ast,pdfOutput.reference.origin.ast);
  assert.ok(edited.dirty&&content.changedPixels>0);
  assert.match(JSON.stringify(content.changes),/UNSAVED/);
  assert.deepEqual(await status(),edited);
  report.comparison={pdfOutput,changes:content.changes,pixels:content.changedPixels};
  await roundTrip(async()=>assert.ok((await words()).includes(text)),async()=>assert.deepEqual(await words(),before));
}

const data=text=>({dataBase64:Buffer.from(text).toString('base64')});
async function fields({preview,input,workbench,report}){
  const drafts=xml=>preview('form-data-import-preview',data(xml));
  const initial=(await workbench(1)).formFields;
  const good=await drafts(input);
  assert.equal(good.ready,true);
  const invalid=await drafts(input.replace('South route','Bad route'));
  assert.equal(invalid.ready,false);
  assert.equal(invalid.rows.find(i=>i.name==='destination').result,'invalid');
  assert.ok(invalid.rows.find(i=>i.name==='destination').reason);
  assert.equal(invalid.rows.find(i=>i.name==='manifest').result,'matched');
  await assert.rejects(drafts(input.replace('</fields>','<field name="destination"><value>North route</value></field></fields>')),e=>{
    report.duplicate=e.message;return /Duplicate XFDF field: destination/.test(e.message);
  });
  assert.deepEqual((await workbench(1)).formFields,initial);
  Object.assign(report,{good,invalid});
}

async function annotations({preview,input,workbench,report}){
  const initial=(await workbench(1)).annotationIndex;
  assert.ok(initial?.length);
  const drafts=xml=>preview('annotation-import-preview',data(xml));
  const good=await drafts(input);
  assert.ok(good.ready);
  assert.equal(good.rows.find(r=>r.name==='nd-anchor').result,'update');
  assert.equal(good.rows.find(r=>r.name==='nd-reply').result,'add');
  const mismatch=await drafts(input.replace('name="nd-anchor"','name="new-anchor"').replace('name="nd-highlight"','name="nd-anchor"'));
  const absent=await drafts(input.replace('<underline page="0"','<underline page="999"'));
  assert.equal(mismatch.ready,false);
  assert.equal(absent.ready,false);
  assert.ok(mismatch.rows.some(row=>row.name==='nd-anchor'&&row.result==='conflict'));
  assert.ok(absent.rows.some(row=>row.page===1000&&row.result==='conflict'));
  assert.deepEqual((await workbench(1)).annotationIndex,initial);
  Object.assign(report,{good,mismatch,absent});
}

async function stationery({preview,workbench,report,asset}){
  const pages=async()=>Promise.all([1,2,3].map(async page=>{
    const p=(await workbench(page)).pages[0];
    return {number:p.pageNumber,marks:p.decorations,words:p.textItems.map(t=>t.text)};
  }));
  const before=await pages();
  const draft=text=>preview('page-decoration-draft',{page:2,
    edit:{operation:'appendText',pageNumber:2,x:60,y:150,text,fontSize:24,rotationDegrees:28,
      opacity:.42,color:[.64,.14,.23],decoration:{role:'watermark',id:'even'}}});
  const first=await draft('EVEN ONLY'),second=await draft('EVEN REVIEW');
  assert.equal(first.page,2);
  assert.notEqual(first.image,second.image);
  assert.deepEqual(await pages(),before);
  report.pages=before;
  report.drafts=[first,second].map((p,index)=>asset('even-'+index+'.png',Buffer.from(p.image,'base64')));
}

async function contents({preview,status,apply,workbench,report,roundTrip}){
  const pageOrder=async()=> (await workbench(1)).pageSizes.map(p=>p.astSelection.nodeId);
  const before=await pageOrder();
  const initial=await status();
  const plan=await preview('contents-plan',{title:'Contents',position:1,language:'en'});
  assert.deepEqual([plan.count,plan.rows],[2,35]);
  assert.deepEqual(await status(),initial);
  await apply({operation:'movePage',pageNumber:1,position:4});
  const moved=await status();
  await assert.rejects(apply(plan.edit,initial.revision),e=>{
    report.stale=e.message;
    return /版本|更新|修改|revision/.test(e.message);
  });
  assert.deepEqual(await status(),moved);
  report.plan=plan;
  report.before=before;
  const expected=[...before.slice(1),before[0]];
  await roundTrip(async()=>assert.deepEqual(await pageOrder(),expected),async()=>assert.deepEqual(await pageOrder(),before));
}

async function origin({preview,snapshot,report,asset,host}){
  const identity=await preview('pdf-output-origin');
  assert.equal(identity.pageCount,2);
  report.pages=[];
  for(const page of [1,2]){
    const p=(await preview('pdf-output-input',{page})).pages[0];
    const refs=p.textItems.map(r=>({text:r.text,selection:r.astSelection,source:r.contentSource}));
    assert.ok(refs.length);
    for (const {text,selection,source} of refs) {
      assert.equal(selection.documentId,identity.documentId);
      assert.equal(selection.revision,identity.revision);
      assert.equal(selection.end-selection.start,text.length);
      assert.equal(selection.nodeId,'pdf:content:'+source.streamReference.join(':')+':0:op:'+source.operatorIndex);
    }
    report.pages.push({page,id:p.astSelection.nodeId,refs});
  }
  assert.notEqual(report.pages[0].id,report.pages[1].id);
  const {content,pdfOutput}=await snapshot('pdf-pptx-conversion',{pages:[2,1]});
  assert.deepEqual(pdfOutput.origin.ast,identity);
  assert.deepEqual(pdfOutput.pages,[2,1]);
  report.pptx=asset('reverse.pptx',host.runtime.resources.bytes(content.resource));
  report.output=pdfOutput;
}

async function tables({preview,snapshot,report,asset,host}){
  const identity=await preview('pdf-output-origin');
  const cells=[];
  for(const page of [1,2]){
    const converted=await preview('pdf-output-tables',{page});
    const original=(await preview('pdf-output-input',{page})).pages[0];
    assert.equal(converted.documentId,identity.documentId);
    assert.equal(converted.revision,identity.revision);
    for (const cell of converted.cells){
      assert.equal(cell.page,page);
      assert.equal(cell.pageId,original.astSelection.nodeId);
      assert.ok(cell.parts.length||cell.text==='');
      for(const part of cell.parts) {
        const {selection,start,end,text}=part;
        assert.equal(selection.documentId,identity.documentId);
        assert.equal(selection.revision,identity.revision);
        const from=original.textItems.find(i=>i.astSelection?.nodeId===selection.nodeId);
        assert.ok(from);
        assert.equal(from.text.slice(start,end),text);
      }
      cells.push(cell);
    }
  }
  assert.equal(cells.length,18);
  const {content,pdfOutput}=await snapshot('pdf-xlsx-conversion',{pages:[1,2]});
  assert.deepEqual(pdfOutput.origin.ast,identity);
  report.xlsx=asset('table.xlsx',host.runtime.resources.bytes(content.resource));
  Object.assign(report,{identity,cells});
}

async function word({preview,snapshot,report,apply,roundTrip,asset,out,host}){
  const input=async()=> (await preview('pdf-output-input',{page:1})).pages[0].textItems;
  const title=(await input()).find(t=>t.text==='Harbor operations');
  assert.ok(title.editTarget);
  const changed='Harbor schedules';
  await apply({operation:'replaceText',pageNumber:1,target:title.editTarget,text:changed});
  assert.ok((await input()).some(i=>i.text===changed));
  for(const kind of ['active','saved']){
    const {content,pdfOutput}=await snapshot('pdf-docx-conversion',{pages:[1],pdfSource:kind});
    assert.equal(pdfOutput.origin.kind,kind);
    const file=asset(kind+'.docx',host.runtime.resources.bytes(content.resource));
    const xml=execFileSync('/usr/bin/unzip',['-p',join(out,file.file),'word/document.xml'],{encoding:'utf8'});
    assert.equal(xml.includes(changed),kind==='active');
    assert.equal(xml.includes(title.text),kind==='saved');
    report[kind]={file,pdfOutput};
  }
  await roundTrip(async()=>assert.ok((await input()).some(i=>i.text===changed)),
    async()=>assert.ok((await input()).some(i=>i.text===title.text)));
}
