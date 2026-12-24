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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

const city='pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf';
const ledger='pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf';
export const pdfCoreFieldsFixtures=[city];
export const pdfCoreTablesFixtures=[ledger];
const first='.pdf-stage[data-page="1"]:not([hidden])';
const canvas=first+' canvas.pdf-page';
const input='中e\u0301';
const nextAmount='123456789012';

async function selectOwner({firstChat,selectChat,rail,evaluate,ui,until}) {
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')')) await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(chat)+')'),'显示测试会话');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')')) await rail('files');
}

function tools({host,workspace,firstChat}) {
  return async (name,input)=>{
    let response=await host.runtime.dispatch('tool.invoke',{name,input,workspace:workspace.id,session:firstChat.id});
    if(response.detailResource) response=JSON.parse(host.runtime.resources.bytes(response.detailResource).toString());
    assert.equal(response.ok,true,response.text);
    return JSON.parse(response.text);
  };
}

async function history({hit,until},condition,previous,next) {
  for(const [name,value] of [['撤销',previous],['重做',next]]) {
    await hit(name+'当前 PDF 事务','.office-quick-actions button[aria-label="'+name+'"]:enabled');
    await until(()=>condition(value),name+'后比对活动 AST');
  }
}

export async function checkPdfCoreFieldsDesktop(context) {
  const {activeDocument,openOffice,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,
    shot,evaluate,mouseClick,hit,ui,until,call}=context;
  const tool=tools(context);
  const source=join(project,city);
  const original=readFileSync(source);
  await resize(1430,900);
  await selectOwner(context);
  await openOffice(city,canvas);
  const current=async()=>{
    const {content}=await tool('document_read',{id:await activeDocument(),pdf:{scope:'fields'}});
    return content.items.find(field=>field.name==='contact.city');
  };
  const before=await current();
  assert.equal(before.value,'京');
  assert.deepEqual(before.widgets.map(w=>w.pageNumber),[1,2]);
  await hit('进入控件编辑','button.document-mode[aria-label="编辑"]');
  await hit('切换到表单','.document-ribbon [role=tab][aria-label="填写并签名"]');
  await hit('填写文档中已有的字段','.document-ribbon button[aria-label="填写字段"]:enabled');
  const field=first+' .pdf-page-widget input';
  await mouseClick(field);
  await until(()=>evaluate('document.activeElement==='+ui(field)),'第一页共享控件取得焦点');
  await evaluate(ui(field)+'.select()');
  await call('Input.insertText',{text:input+'京'});
  assert.equal(await evaluate(ui(field)+'.value'),input);
  assert.equal((await current()).value,'京');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9});
  const matches=async value=>(await current()).value===value;
  await until(()=>matches(input),'Tab 将三个码点一起写到字段 AST');
  assert.deepEqual(readFileSync(source),original);
  await history(context,matches,'京',input);
  await saveDocument();
  await reopenSavedOffice(city,canvas);
  const edited=await current();
  assert.deepEqual([edited.value,edited.defaultValue],[input,'汉']);
  for (const [i,widget] of edited.widgets.entries()) assert.notEqual(widget.appearance.normal[0].ref,before.widgets[i].appearance.normal[0].ref);
  if(savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'cid-desktop.pdf'));
  await shot('pdf-cid-two-widgets-after-reopen');
  console.log('Verified shared inherited PDF text field, code point limit, uncommitted draft, history and two new normal appearances on reopen');
}

export async function checkPdfCoreTablesDesktop(context) {
  const {activeDocument,openOffice,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,
    shot,evaluate,hit,until}=context;
  const tool=tools(context),source=join(project,ledger);
  const original=readFileSync(source);
  await resize(1430,900);
  await selectOwner(context);
  await openOffice(ledger,canvas);
  await hit('切换到已打开账单的编辑模式','button.document-mode[aria-label="编辑"]');
  const id=await activeDocument();
  const {content,document}=await tool('document_read',{id,pdf:{scope:'tables',page:1,lastPage:3,tableColumn:3,combineContinuations:true}});
  assert.deepEqual(content.items.map(c=>c.text),['Amount','(42.50)','-13.25','19.00','147.75','Weight','3.75','9.70']);
  const selected=content.items[1];
  const edit={operation:'replaceTableCellText',pageNumber:1,documentId:content.documentId,revision:content.revision,
    tableId:selected.table,tableRow:selected.rowIndex,tableColumn:selected.columnIndex,text:nextAmount,confirmInferred:true};
  const apply=(edit,previewOnly=false)=>tool('document_edit',{id,revision:document.revision,edit,...(previewOnly?{previewOnly,previewPage:1}:{})});
  await assert.rejects(apply({...edit,confirmInferred:false}),/确认/);
  await assert.rejects(apply({...edit,text:nextAmount+'9'},true),/边界/);
  const plan=await apply(edit,true);
  assert.equal(plan.content.canCompile,true);
  const visible=value=>evaluate('[...document.querySelectorAll('+JSON.stringify(first+' .pdf-text span')+')].some(s=>s.textContent==='+JSON.stringify(value)+')');
  assert.ok(await visible(selected.text));
  await apply(edit);
  await until(()=>visible(nextAmount),'查看已在纸面更新的金额');
  assert.deepEqual(readFileSync(source),original);
  await history(context,visible,selected.text,nextAmount);
  await saveDocument();
  await reopenSavedOffice(ledger,canvas);
  await until(()=>visible(nextAmount),'在重开的文件中显示金额');
  const after=await tool('document_read',{id:await activeDocument(),pdf:{scope:'tables',page:1,tableRow:2}});
  assert.deepEqual(after.content.items.map(cell=>cell.text),['00123','2',nextAmount,'01/02/03']);
  if(savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'table-desktop.pdf'));
  await shot('pdf-inferred-amount-after-reopen');
  console.log('Verified live Agent table query, explicit confirmation, overflow rejection, one native amount change and UI history in the reopened ledger');
}

const startupFiles=[
  ['pdf-01-operations-report.pdf','Operations report'],
  ['pdf-21-scan-adjustments-and-export.pdf','Native manifest SCAN21 / intake sheet'],
  ['pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf','Parcel 0001'],
];
export const pdfCoreStartupFixtures=startupFiles.map(([name])=>name);
export async function checkPdfCoreStartupDesktop(context) {
  const {activeDocument,project,resize,hit,evaluate,until,ui,shot,savedChecklistSamples,host}=context;
  const tool=tools(context);
  await resize(1410,930);
  await selectOwner(context);
  const samples=[];
  const file=join(savedChecklistSamples??project,'first-page.json');
  const summarize=rows=>{
    const summary={};
    for(const key of ['contentMs','clearMs','queryMs','editMs','readyMs']) {
      const data=rows.map(s=>s[key]).sort((a,b)=>a-b);
      const percentile=fraction=>data[Math.ceil(fraction*data.length)-1];
      summary[key]={median:percentile(.5),p95:percentile(.95),peak:data.at(-1)};
    }
    return summary;
  };
  const report=()=>writeFileSync(file,JSON.stringify({samples,groups:startupFiles.map(([name])=>{
    const rows=samples.filter(s=>s.name===name&&!s.error);
    return {name,failures:samples.filter(s=>s.name===name&&s.error).length,first:rows[0],reopened:summarize(rows.slice(1))};
  })},null,2));
  for (const [name,label] of startupFiles) {
    const source=join(project,name);
    const baseline=readFileSync(source);
    const entry='.file-row[aria-label='+JSON.stringify(name)+']';
    const tab='.tab[data-active=true] button[aria-label='+JSON.stringify(name)+']';
    for(let cycle=0;cycle<6;cycle++) {
      try {
        await until(()=>evaluate('Boolean('+ui(entry)+')'),'从文件树定位实际 PDF');
        const metrics=await evaluate(`(async()=>{
          const name=${JSON.stringify(name)},label=${JSON.stringify(label)};
          const started=performance.now();
          ${ui(entry)}.click();
          let contentMs;
          while(performance.now()-started<20000) {
            await new Promise(resolve=>requestAnimationFrame(resolve));
            if (!${ui(tab)}) continue;
            const page=${ui(first)};
            const found=[...(page?.querySelectorAll('.pdf-text span')??[])].some(s=>s.textContent===label);
            if(!found) continue;
            const canvas=page.querySelector('canvas.pdf-page');
            contentMs??=performance.now()-started;
            if(!canvas || !canvas.width || !canvas.clientWidth || canvas.width<canvas.clientWidth*.95) continue;
            const pixels=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
            let marks=0;
            for(let i=0;i<pixels.length;i+=16) if(pixels[i+3]>70 && pixels[i]+pixels[i+1]+pixels[i+2]<620) marks++;
            if (marks>12) return {started,contentMs,clearMs:performance.now()-started,marks,width:canvas.width,height:canvas.height,
              cssWidth:canvas.clientWidth,devicePixelRatio};
          }
          throw new Error('未在 20 秒内读到首屏实际文字与清晰画布 '+name);
        })()`);
        const id=await activeDocument();
        const t=performance.now();
        const {content}=await tool('document_read',{id,pdf:{scope:'text',page:1}});
        const queryMs=performance.now()-t;
        const row=content.items.find(r=>r.text===label);
        assert.ok(content.complete&&row?.editTarget?.nodeId);
        const beforeEdit=performance.now();
        if (await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')'))
          await hit('进入正文编辑','button.document-mode[aria-label="编辑"]');
        await hit('打开正文编辑工具','.document-ribbon:not([hidden]) [role=tab][aria-label="编辑"]');
        const stamp=await until(()=>evaluate('[...document.querySelectorAll('+JSON.stringify(first+' [data-pdf-inline-text-target]')+
          ')].some(el=>el.textContent==='+JSON.stringify(label)+') && performance.now()'),'核对当前原生段落具有页内编辑目标');
        const readyMs=stamp-metrics.started;
        assert.ok(readyMs<30000 && readyMs>=metrics.clearMs);
        samples.push({name,cycle,bytes:baseline.length,label,...metrics,queryMs,editMs:performance.now()-beforeEdit,
          readyMs,target:row.editTarget.nodeId});
        report();
        if (!cycle) await shot('pdf-ready-'+name.slice(0,16));
        await hit('关闭未改动的 PDF',tab+' ~ .tab-close');
        await until(()=>evaluate('!'+ui(tab)),'确认活动页签已关闭');
        await host.runtime.dispatch('document.discard',{id});
        assert.deepEqual(readFileSync(source),baseline);
      } catch (error) {
        samples.push({name,cycle,error:String(error)});
        report();
        throw error;
      }
    }
  }
  console.log('Measured PDF-K-211 first readable page, actual ink, Agent query and native editable targets',samples.length);
}
