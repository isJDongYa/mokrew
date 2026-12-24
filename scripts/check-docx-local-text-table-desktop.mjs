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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { localReviewProvider } from './check-docx-review-assistance-desktop.mjs';
import { assertTestCopy } from './check-docx-t021-desktop.mjs';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { clickWordRibbon } from './docx-ribbon-controls.mjs';

export const localTextTableFixtures=['docx-01-operations-handbook.docx'];
const ribbon='.document-ribbon:not([hidden])',search='.office-command-search',form='.form-popover form';
const label='文本转换成表格';
const actions=/AI\s*(?:助手|工具)|帮我改|帮我写|AI\s*(助手|写作|排版|校对)|全文润色|转成表格|请求建议/iu;
const matrix=t=>t.rows.map(r=>r.cells.map(c=>c.blocks.map(p=>p.text).join('\n')));
const matches=(x,y)=>JSON.stringify(x)===JSON.stringify(y);
const tableAt=w=>w.blocks[4]?.type==='table'?w.blocks[4]:undefined;

// This only guards the test renderer and the isolated local review provider.
// Do not intercept or read the host clipboard.
function installProbe() {
  const fetch=window.fetch, open=XMLHttpRequest.prototype.open;
  const monitor=window.docxTextTableProbe={requests:{},commands:[],tools:[],blocked:[],restore(){
    window.fetch=fetch;
    XMLHttpRequest.prototype.open=open;
  }};
  const check=input=>{
    const url=new URL(input instanceof Request?input.url:input,location.href);
    if(url.origin!==location.origin&&/^https?:$/u.test(url.protocol)){
      monitor.blocked.push('external');
      throw new Error('Unexpected external conversion request');
    }
    return url;
  };
  XMLHttpRequest.prototype.open=function(method,input,...rest){
    check(input);
    return open.call(this,method,input,...rest);
  };
  window.fetch=async function(input,options){
    const url=check(input);
    if(url.pathname==='/api/action'&&typeof options?.body==='string'){
      const {action,args}=JSON.parse(options.body);
      monitor.requests[action]=(monitor.requests[action]??0)+1;
      if(action==='tool.invoke') monitor.tools.push(args.name);
      if(/^(model|provider|chat|agent|conversation)\./u.test(action)||(action==='tool.invoke'&&!/^file_(list|inspect)$/u.test(args.name))){
        monitor.blocked.push(action);
        throw new Error('Unexpected conversion action');
      }
      if(action==='document.command'){
        const cmd=args.command??{kind:args.direction};
        if(cmd.kind==='word.convertTextToTable'){
          const {kind,startParagraphId,endParagraphId,startOffset,endOffset,separator}=cmd;
          monitor.commands.push({kind,startParagraphId,endParagraphId,startOffset,endOffset,separator});
        } else monitor.commands.push({kind:cmd.kind});
      }
    }
    return fetch.call(this,input,options);
  };
}

export async function checkLocalTextTable(context) {
  const {call,evaluate,host,passed,project,reopenSavedOffice,saveDocument,shot,toggleMax,until,waitForForm}=context;
  const [name]=localTextTableFixtures;
  const copy=assertTestCopy(project,name),path=join(project,name);
  const original=unzipSync(readFileSync(path));
  const mock=await localReviewProvider(host);
  const entry=process.env.MOKREW_DOCX_TEXT_TABLE_ENTRY??'search';
  assert.ok(['search','home','insert'].includes(entry));
  const recordData={name,entry,input:copy.hash,surfaces:{},searches:{}};
  try {
    const {click,clickGlyph,exit,idle,line,observe,record,history,select,status,typing,word}=await setupWordRibbon(context,name);
    await evaluate('('+installProbe.toString()+')()');
    const stamp=async()=>{
      const {revision,cursor,dirty}=await status();
      return {revision,cursor,dirty};
    };
    const inspect=async key=>{
      await idle();
      const controls=await evaluate(`Array.from(new Set(Array.from(document.querySelectorAll(
          '.document-pane button,.document-pane [data-office-command],.overlay-layer button,.overlay-layer [role^="menuitem"],.word-selection-toolbar [aria-label],dialog[open] button'
        ),b=>b.ariaLabel||b.dataset.officeCommand||b.title||b.innerText).filter(Boolean)))`);
      assert.ok(controls.length>12);
      assert.deepEqual(controls.filter(c=>actions.test(c)),[]);
      recordData.surfaces[key]=controls;
    };
    const query=async(key,execute)=>{
      await click(ribbon+' .office-command-launcher');
      await observe(search+' input:focus');
      const results=recordData.searches[key]={};
      for(const term of ['EXTERNAL AI','帮我改','转成表格','文本转换']){
        const items=await evaluate(`(()=>{
          const input=document.querySelector('.office-command-search input');
          input.value=${JSON.stringify(term)};
          input.dispatchEvent(new Event('input',{bubbles:true}));
          return Array.from(document.querySelectorAll('.office-command-search .office-command-result'),
            b=>({label:b.ariaLabel,group:b.querySelector('small')?.textContent,disabled:b.disabled,reason:b.getAttribute('aria-description')}));
        })()`);
        results[term]=items;
        if(term!=='文本转换') assert.deepEqual(items,[],term);
        else {
          assert.deepEqual(items.map(i=>i.label),[label]);
          assert.equal(items[0].disabled,!execute);
          assert.match(items[0].group,/文本整理/u);
        }
      }
      await shot('local-text-table-search-'+key);
      if(execute&&entry==='search') await click(search+' button[aria-label="'+label+'"]:enabled');
      else await exit(search);
    };
    const base=await word(), anchors=[line('E0000004'),line('E0000005')];
    const priorTables=base.blocks.filter(b=>b.type==='table').map(matrix);
    const untouched=w=>w.blocks.filter(b=>b.type==='table'&&b!==tableAt(w)).map(matrix);
    const oldState=recordData.initial=await stamp();
    recordData.viewport=await evaluate('({width:innerWidth,height:innerHeight,scale:devicePixelRatio,theme:document.documentElement.dataset.theme})');
    recordData.bridge=await evaluate('Object.keys(window.mokrew||{}).sort()');
    assert.deepEqual(recordData.bridge.filter(k=>/smartRewrite|modelReview|generateText|writeWithAI/iu.test(k)),[]);
    const insertConversion='.word-table-picker button[aria-label="'+label+'"]';
    const openPicker=async()=>{
      await click(ribbon+' [data-office-tab=insert]');
      await clickWordRibbon(context,'button[aria-label="表格"]');
      await observe('.word-table-picker');
    };
    await inspect('caret');
    await query('caret',false);
    if(entry==='insert'){
      await openPicker();
      await observe(insertConversion+':disabled');
      await evaluate('Promise.all(document.querySelector(".word-table-picker").getAnimations().map(a=>a.finished))');
      await idle();
      await shot('local-text-table-insert-caret');
      await exit('.word-table-picker');
      await click(ribbon+' [data-office-tab=home]');
    }
    assert.deepEqual(await stamp(),oldState);
    assert.equal(copy.check(),copy.hash);

    const expected=[['北湾 A','01','复核'],['东站 B',entry==='insert'?'02':'','通过']];
    const values=expected.map(row=>row.join('\t'));
    for(const [index,selector] of anchors.entries()){
      await clickGlyph(selector,2);
      await select(selector,selector,0,base.blocks[index+4].text.length);
      await typing(values[index]);
      await until(async()=>(await word()).blocks[index+4].text===values[index],'typed body row '+index);
    }
    const selectRows=async()=>{
      await clickGlyph(anchors[0],1);
      await select(anchors[0],anchors[1],0,values[1].length);
      await idle();
    };
    await selectRows();
    await inspect('body-range');
    await shot('local-text-table-selection');
    const point=await evaluate(`(()=>{const r=getSelection().getRangeAt(0).getClientRects()[0];return {x:r.left+r.width/2,y:r.top+r.height/2}})()`);
    for(const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',
      {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    const menu='.menu [role=menuitem][aria-label="复制"]';
    await observe(menu);
    await inspect('context');
    await shot('local-text-table-context');
    await exit(menu);
    await selectRows();
    await openPicker();
    recordData.insertPicker=await evaluate(`Array.from(document.querySelectorAll('.word-table-picker button:not([role=gridcell])'),b=>b.ariaLabel||b.innerText)`);
    await inspect('insert-picker');
    await shot('local-text-table-insert');
    await exit('.word-table-picker');
    await click(ribbon+' [data-office-tab=home]');
    await selectRows();
    const text=w=>w.blocks[4]?.text===values[0]&&w.blocks[5]?.text===values[1];
    const converted=w=>!!tableAt(w)&&matches(matrix(tableAt(w)),expected);
    assert.ok(text(await word()));
    recordData.before=await stamp();
    await query('range',true);
    if(entry==='home'){
      await selectRows();
      await clickWordRibbon(context,'button[aria-label="'+label+'"]');
    }
    if(entry==='insert'){
      await selectRows();
      await openPicker();
      await click(insertConversion+':enabled');
    }
    await observe(form+' .word-table-conversion-preview strong');
    const preview=async(separator)=>evaluate(`(()=>{
      const form=document.querySelector('.form-popover form');
      const field=form.querySelector('select[aria-label="分隔方式"]');
      field.value=${JSON.stringify(separator)};
      field.dispatchEvent(new Event('input',{bubbles:true}));
      const preview=form.querySelector('.word-table-conversion-preview');
      return {separator:field.selectedOptions[0].textContent,size:preview.querySelector('strong').textContent,
        cells:Array.from(preview.querySelector('table').rows,r=>Array.from(r.cells,c=>c.hasAttribute('aria-label')?'':c.textContent)),
        empty:preview.querySelector('div')?.textContent};
    })()`);
    recordData.paragraphPreview=await preview('paragraph');
    assert.equal(recordData.paragraphPreview.size,'2 行 × 1 列');
    recordData.tabPreview=await preview('tab');
    assert.deepEqual(recordData.tabPreview,{separator:'制表符',size:'2 行 × 3 列',cells:expected,...(entry==='insert'?{}:{empty:'保留 1 个空单元格'})});
    await inspect('tab-preview');
    await shot('local-text-table-preview');
    await click(form+' button[type=submit]');
    await waitForForm();
    await until(async()=>converted(await word()),'two rows and three columns at the original body selection');
    recordData.converted=await stamp();
    assert.equal(recordData.converted.cursor,recordData.before.cursor+1);
    const paper=async w=>{
      const id=tableAt(w).id;
      return evaluate(`(()=>{
        const table=document.querySelector('.document-body table[data-word-table="'+${JSON.stringify(id)}+'"]');
        return table&&Array.from(table.rows,r=>Array.from(r.cells,c=>c.textContent.replaceAll('\\u200b','')));
      })()`);
    };
    const current=await word();
    assert.deepEqual(untouched(current),priorTables);
    await until(async()=>matches(await paper(current),expected),'all six paper cells');
    recordData.after=await paper(current);
    await shot('local-text-table-converted');
    await idle();
    await history('撤销');
    await until(async()=>(await status()).cursor===recordData.before.cursor,'undo cursor on body selection');
    recordData.undone=await stamp();
    assert.deepEqual((await word()).blocks.slice(4,6).map(p=>p.text),values);
    await observe(anchors[1]);
    await idle();
    await shot('local-text-table-undone');
    await history('重做');
    await until(async()=>(await status()).cursor===recordData.converted.cursor&&converted(await word()),'redo conversion');
    recordData.redone=await stamp();
    await idle();
    await until(async()=>matches(await paper(await word()),expected),'restored paper grid');
    await saveDocument();
    try {
      await reopenSavedOffice(name,'.office-page');
    } catch(error) {
      record('failed-local-text-reopen',undefined,await evaluate('(({requests,commands,tools,blocked})=>({requests,commands,tools,blocked}))(window.docxTextTableProbe)'));
      throw error;
    }
    const reopened=await word();
    assert.ok(converted(reopened));
    await until(async()=>matches(await paper(reopened),expected),'reopened paper grid');
    recordData.reopened=await paper(reopened);
    assert.deepEqual(untouched(reopened),priorTables);
    assert.equal(reopened.blocks[3].text,base.blocks[3].text);
    assert.equal(reopened.blocks[5].text,base.blocks[6].text);
    recordData.otherTables=priorTables.length;
    recordData.compiled=copy.check();
    assert.notEqual(recordData.compiled,copy.hash);
    const saved=unzipSync(readFileSync(path));
    assert.deepEqual(Object.keys(saved).sort(),Object.keys(original).sort());
    recordData.changed=Object.keys(saved).filter(k=>!Buffer.from(saved[k]).equals(original[k]));
    assert.deepEqual(recordData.changed,['word/document.xml']);
    recordData.monitor=await evaluate('(({requests,commands,tools,blocked})=>({requests,commands,tools,blocked}))(window.docxTextTableProbe)');
    const {requests,commands,blocked}=recordData.monitor;
    assert.ok(requests['document.save']&&requests['document.command']);
    const conversions=commands.filter(c=>c.kind==='word.convertTextToTable');
    assert.deepEqual(conversions,[{kind:'word.convertTextToTable',startParagraphId:base.blocks[4].id,endParagraphId:base.blocks[5].id,
      startOffset:0,endOffset:values[1].length,separator:'tab'}]);
    assert.deepEqual(blocked,[]);
    assert.deepEqual(mock.requests,[]);
    recordData.providerRequests=mock.requests;
    const reopenedTable='.document-body table[data-word-table="'+tableAt(reopened).id+'"]';
    await evaluate('document.querySelector('+JSON.stringify(reopenedTable)+').scrollIntoView({block:"center",behavior:"instant"})');
    await idle();
    recordData.visible=await until(()=>evaluate(`(()=>{
      const table=document.querySelector(${JSON.stringify(reopenedTable)});
      const box=table.getBoundingClientRect(), body=table.closest('.document-body').getBoundingClientRect();
      return box.top>body.top&&box.bottom<body.bottom&&box.width>0&&box.height>0
        &&{page:table.closest('.office-page').dataset.documentPage,top:box.top,bottom:box.bottom};
    })()`),'reopened table visible on paper');
    assert.deepEqual(await paper(reopened),expected);
    await shot('local-text-table-reopened');
    record('local-text-table',name,recordData);
    passed('DOCX-X028 D008 selected text converted locally to six cells without model requests');
    if(entry==='insert') passed('UI-I021 D008 selection converted via Insert > Table');
    await toggleMax(false);
  } finally {
    mock.close();
    await evaluate('window.docxTextTableProbe?.restore();delete window.docxTextTableProbe');
  }
}
