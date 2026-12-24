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
import { unzipSync } from 'fflate';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync,readFileSync,writeFileSync,existsSync } from 'node:fs';
import { join } from 'node:path';
import { sheet,ledger,cases,fixtures,outputName,first,second,formula,set,picture } from './xlsx-review-fixtures.mjs';

const tags=process.env.MOKREW_XLSX_REVIEW_CASES?.split(',')??Object.keys(cases);
export const reviewFixtures=fixtures(tags);
const sha=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const cells=['A1','A3','B3','A4','B4'];
const source='document-compatibility';
const selector='.worksheet-grid:not([hidden])';
const targets=[first,second];
const inspect=(result,cell)=>JSON.parse(result.decisions.find(d=>d.rule==='trial:'+sheet+'!'+cell).behavior);
export async function checkWorkbookReviews(ctx) {
  const {tree,host,until,hit,openOffice,reopenSavedOffice,activeDocument,saveDocument,gridValue,
    toggleMax,resize,evaluate,ui,pressEnter,shot,savedChecklistSamples,project}=ctx;
  const invoke=(name,input)=>host.runtime.dispatch(name,input);
  await resize(1600,960);
  for(const tag of tags){
    const name=outputName(tag),path=join(project,name),original=sha(path);
    const key=cases[tag],evidence={tag,name,key,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),original,events:[]};
    const report=join(savedChecklistSamples,tag+'.json');
    const record=(step,details={})=>{
      evidence.events.push({step,disk:sha(path),...details});writeFileSync(report,JSON.stringify(evidence,null,2));
      console.log(tag,step);
    };
    if(key==='mandatory'){
      await hit('open incompatible sheet','.file-row[aria-label="'+name+'"]');
      await until(()=>evaluate('('+ui('#notice')+'?.textContent??"").includes("MustUnderstand")'),'mandatory namespace was rejected');
      const message=await evaluate(ui('#notice')+'?.textContent');
      assert.equal(sha(path),original);await shot('xlsx-'+tag+'-required');
      record('verified',{message});continue;
    }
    await openOffice(name,selector,90000);
    let id=await activeDocument(),seq=0;
    const status=()=>invoke('document.status',{id});
    const start=await status(),workspace=ctx.workspace?.id??start.workspaceId;
    record('file-tree',{start});
    const tool=async(name,input,ok=true)=>{
      let out;
      try{out=await invoke('tool.invoke',{name,workspace,input})}catch(error){
        if(ok||!['XLSX_PROTECTED','XLSX_GRID_CONFLICT','XLSX_NESTED_GRID_BRANCH','XLSX_STALE_REVISION',
            'XLSX_SIGNED','XLSX_MERGE_CONFIRMATION','XLSX_OPAQUE_REFERENCE','XLSX_COMMAND_FAILED','XLSX_OPAQUE_SHEET','XLSX_UNREADABLE_SHEET','XLSX_UNSUPPORTED_SHEET'].includes(error.code))throw error;
        return {code:error.code,text:error.message};
      }
      if(out.detailResource)out=JSON.parse(host.runtime.resources.bytes(out.detailResource).toString('utf8'));
      assert.equal(out.ok,ok,out.text?.slice(0,500));
      return ok?out.value??JSON.parse(out.text):out.text;
    };
    const read=async(scope,cell,sheetId=sheet,saved=false)=> (await tool('document_read',{...(saved?{path}:{id}),
      xlsx:{scope,sheetId,...(cell&&{cell})}})).content.xlsx;
    const value=async(cell,sheetId=sheet,saved=false)=>(await read('cell',cell,sheetId,saved)).cell;
    const preview=async args=>(await invoke('document.preview',{id,...args})).content;
    const review=async(query={stage:'save'})=>{
      const before=await status(),digest=sha(path);
      const panel=await preview({view:source,revision:before.revision,review:query});
      const agent=await tool('document_read',{id,review:query});
      assert.deepEqual(JSON.parse(JSON.stringify(panel)),JSON.parse(JSON.stringify(agent.content)));
      const disk=await tool('document_read',{path,review:query});
      assert.notEqual(disk.content.origin.binding,panel.origin.binding);
      assert.equal(disk.content.origin.source,'saved');
      if(query.stage==='save'&&!query.targets){
        assert.deepEqual(panel.targets,targets);
        assert.deepEqual(disk.content.targets,targets);
        assert.equal(Object.hasOwn(panel,'copy'),false);
      }
      record('saved-report',{query,report:disk.content});
      record('review',{query,panel});
      assert.equal((await status()).revision,before.revision);
      assert.equal((await status()).historyNode,before.historyNode);
      assert.equal(sha(path),digest);
      return panel;
    };
    const rejectExport=async()=>{
      const before=await status(),digest=sha(path),revision=before.revision;
      const target=join(project,'rejected-'+tag+'.xlsx');
      await assert.rejects(()=>preview({view:source,revision,review:{stage:'copy'}}));
      await assert.rejects(()=>preview({view:source,revision,review:{stage:'save',targets:[{...first,purpose:'compatible-copy'}]}}));
      for(const args of [{copy:'compatible-copy'},{planId:'expired'},{approved:[]}]){
        await assert.rejects(()=>invoke('document.save',{id,path:target,revision,...args}));
        assert.equal(existsSync(target),false);
      }
      assert.equal(sha(path),digest);
      assert.equal((await status()).historyNode,before.historyNode);
      assert.equal((await status()).revision,before.revision);
      record('rejected-export',{revision});
    };
    const enter=async()=>{
      if((await status()).mode!=='edit')await hit('edit workbook','button.document-mode[aria-label="编辑"]');
      await until(async()=>(await status()).mode==='edit','edit mode');
    };
    const select=async ref=>{
      await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'workbook input');
      await pressEnter('.worksheet-formula > input:first-child',ref);
      await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==='+JSON.stringify(ref)),'select '+ref);
    };
    const manual=async(ref,text)=>{
      const before=await status();await select(ref);
      await pressEnter('.worksheet-formula-input',String(text));
      await until(async()=>(await status()).revision>before.revision,'UI commit '+ref,120000);
      const after=await status();assert.equal(after.cursor,before.cursor+1);
      record('ui',{ref,text,before:before.revision,after:after.revision});
    };
    const move=async delta=>{
      const before=await status(),label=delta<0?'撤销':'重做';
      if(tag.startsWith('XO-')||['XC-06','XC-03','XB-05b','XF-07','XQ-04','XF-08'].includes(tag))await tool('document_edit',{id,direction:delta<0?'undo':'redo',revision:before.revision,requestId:tag+'-'+(++seq)});
      else {
        // A previous undo entry can already enable the button before the agent's new grid is visible.
        await until(()=>evaluate(ui(selector)+'?.dataset.documentRevision==='+JSON.stringify(String(before.revision))),
          'active grid revision '+before.revision,120000);
        await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
      }
      await until(async()=>(await status()).cursor===before.cursor+delta,label,120000);
      record(label,{state:await status()});
    };
    const edit=async(command,ok=true,revision)=>{
      const before=await status(),request={id,revision:revision??before.revision,requestId:tag+'-'+(++seq),command};
      const receipt=await tool('document_edit',request,ok);
      const after=await status();
      record(ok?'agent':'refused',{request,receipt,before:before.revision,after:after.revision});
      if(!ok)assert.equal(after.historyNode,before.historyNode);
      else assert.equal(after.cursor,before.cursor+1);
      return receipt;
    };
    const reopen=async()=>{
      const before=id;
      if(key.startsWith('graph'))await invoke('document.save',{id,revision:(await status()).revision});
      else await saveDocument(90000);
      copyFileSync(path,join(savedChecklistSamples,name));
      await reopenSavedOffice(name,selector,90000);id=await activeDocument();assert.notEqual(before,id);
      record('cold-open',{before,id,status:await status()});
    };
    const expect=async(ref,n,owner=sheet)=>{
      const result=await value(ref,owner);record('cell',{ref,owner,result});assert.equal(result.value,n);return result;
    };
    const round=async(title,ref,initial,next,owner=sheet,expression)=>{
      if(Number(ref.match(/[0-9]+/u)[0])>20){await enter();await select(ref)}
      await gridValue(title,ref,String(initial??'').trim());await enter();
      const old=await value(ref,owner);record('before',{old});
      await manual(ref,expression?'='+expression:next);
      await expect(ref,next,owner);assert.equal(sha(path),original);
      await move(-1);await expect(ref,initial,owner);await move(1);await expect(ref,next,owner);await move(-1);
      await edit(expression?formula(ref,expression,owner):set(ref,next,owner));
      await expect(ref,next,owner);await move(-1);await expect(ref,initial,owner);await move(1);
      assert.equal((await value(ref,owner,true)).value,initial);assert.equal(sha(path),original);
      await shot('xlsx-'+tag+'-live');await reopen();await expect(ref,next,owner);
      if(Number(ref.match(/[0-9]+/u)[0])>20){await enter();await select(ref)}
      await gridValue(title,ref,String(next).trim());await enter();
    };
    const again=async(ref,n,owner=sheet)=>{
      const before=await value(ref,owner);
      await edit(set(ref,n,owner));await expect(ref,n,owner);await move(-1);await expect(ref,before.value,owner);
    };
    const insertRow=(beforeRow,sheetId=sheet)=>edit({kind:'sheet.insertRows',sheetId,beforeRow,count:1});
    const transfer=(range,destinationCell,move=false)=>edit({kind:move?'sheet.moveRange':'sheet.copyRange',
      sourceSheetId:sheet,destinationSheetId:sheet,range,destinationCell,...(!move&&{paste:'all'})});
    const audit=async ref=>{
      const details=await read('precedents',ref),formula=await read('syntax',ref);
      record('audit',{ref,details,formula});return details;
    };
    if(key==='two'||key==='catalog'){
      const check=async (ref,owner=sheet)=>{
        const v=await value(ref,owner);
        const image=v.cellImage;
        record('formula-image',{owner,ref,v});
        if(image){
          assert.equal(image.storage,'displayImage');assert.ok(v.formula.text.includes(image.imageId));
          const grid=await preview({view:'grid',sheet:owner,rowStart:21,columnStart:5,rowCount:2,columnCount:2});
          record('thumbnail',{ref,grid});assert.ok(JSON.stringify(grid).includes(image.partPath));
        }
        return image;
      };
      const initial=await check('E21'),secondImage=await check('F21');
      if(key==='catalog'){assert.equal(initial,undefined);assert.equal(secondImage,undefined)}
      else{assert.ok(initial);assert.notEqual(initial.imageId,secondImage.imageId)}
      await round('Cases','D21',null,'Review');
      const asImage=cell=>({...picture(cell),storage:'displayImage'});
      await edit(asImage('E21'));
      const first=await check('E21');
      await edit(asImage('F21'));const fixed=await check('F21');
      assert.notEqual(first.imageId,fixed.imageId);if(initial)assert.equal(first.imageId,initial.imageId);
      await edit({kind:'workbook.addSheet',name:'Recheck'});
      const dst='workbook:sheet:4';
      await edit({kind:'sheet.moveRange',sourceSheetId:sheet,destinationSheetId:dst,range:'E21:E21',destinationCell:'E21'});
      assert.equal(await check('E21'),undefined);assert.equal((await check('E21',dst)).imageId,first.imageId);
      await move(-1);assert.equal((await check('E21')).imageId,first.imageId);await move(1);
      await edit({...asImage('E21'),sheetId:dst,mimeType:'image/gif',dataBase64:'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==',alt:'Replacement'});
      await edit({kind:'sheet.setRowProperties',sheetId:dst,row:21,height:120});
      const moved=await check('E21',dst);assert.equal(moved.alt,'Replacement');assert.equal(moved.imageId,first.imageId);
      assert.deepEqual(await check('F21'),fixed);
      await reopen();assert.deepEqual(await check('F21'),fixed);assert.deepEqual(await check('E21',dst),moved);
      await enter();await again('D21','Later');
    }else if(key==='signed'){
      await gridValue('Intake Ledger','B5','14');
      const r=await review();
      // Reviewing untouched bytes is safe. The covered worksheet remains immutable.
      for(const row of r.results)assert.equal(row.local,'allowed');
      const model=await read('cell','B5');
      assert.equal(model.readOnly,true);assert.equal(model.reason,'digital-signatures');
      await enter();const denied=await edit(set('B5',19),false);
      assert.equal(denied.code,'XLSX_SIGNED');
      await expect('B5',14);assert.equal(sha(path),original);
    }else if(key==='validation'){
      await round('Sheet1','C3',null,'red');
      await edit(set('C4','green'));
      const validation=async()=>{
        const list=await read('objects');
        const row=list.items.find(i=>i.kind==='dataValidation');
        return (await tool('document_read',{id,xlsx:{scope:'object',sheetId:sheet,query:row.id}})).content.xlsx;
      };
      const choices=async expected=>{
        const body=await validation();const options=await preview({view:'validationOptions',sheet,cell:'A1'});
        record('validation',{body,options});assert.deepEqual(options.options,expected);return body;
      };
      const rule=async data=>edit({kind:'sheet.setDataValidation',sheetId:sheet,source:'base',type:'list',operator:'equal',
        ranges:['A1'],showInputMessage:true,promptTitle:'Two entries',prompt:'Pick an item',validationId:(await validation()).id,...data});
      const quoted={listText:'"red,green","say ""hi"""'},options=['red,green','say "hi"'];
      await rule(quoted);await choices(options);await rule({formula1:'$C$3:$C$4'});await choices(['red','green']);
      await move(-1);await choices(options);await move(1);await rule(quoted);await choices(options);
      await reopen();await choices(options);await enter();await again('C3','brown');
    }else if(key==='thread'){
      await round('Inventory','B4',120,135);
      const comments=async()=>{
        const objects=await read('objects');record('comments',{objects});
        return objects.items.filter(c=>c.kind==='threadedComment');
      };
      const before=await comments(),root=before.find(c=>!c.parentId);
      await edit({kind:'sheet.setComment',sheetId:sheet,cell:'D9',text:{kind:'plain',text:'Legacy note'},author:'Mira Lee'});
      const reply={kind:'sheet.addThreadedComment',sheetId:sheet,cell:'B8',parentId:root.id,text:'Continue review',
        createdAt:'2026-12-19T00:00:00Z',author:{displayName:root.author,userId:'review.example',providerId:'None'}};
      await edit(reply);const check=async()=>{
        const rows=await comments(),last=rows.at(-1);
        assert.equal(rows.length,before.length+1);assert.equal(last.parentId,root.id);assert.equal(last.author,root.author);
        assert.notEqual(last.personId,root.personId);assert.ok(!JSON.stringify(rows).includes('review.example'));
      };
      await check();await move(-1);assert.equal((await comments()).length,before.length);await move(1);
      const commentsReport=await review();
      for(const [i,effect] of ['loss','preserve'].entries())assert.ok(commentsReport.results[i].issues.some(issue=>
        issue.code==='threaded-comment'&&issue.object===sheet+'!B8'&&issue.effect===effect));
      assert.ok(!JSON.stringify(commentsReport).includes('review.example'));
      await reopen();await check();await enter();await again('B4',125);
    }else if(key==='merge'){
      await round('Treatment','F5',null,7);
      const range='B5:C6',merge={kind:'sheet.mergeCells',sheetId:sheet,range};
      const inspect=async()=>{
        const states=[];for(const ref of ['B5','C5','C6'])states.push(await value(ref));
        record('metacells',{states});return states;
      };
      const before=await inspect();await edit(merge,false);assert.deepEqual(await inspect(),before);
      await edit({...merge,discardCoveredContent:true});await move(-1);assert.deepEqual(await inspect(),before);
      await move(1);await inspect();await edit({kind:'sheet.unmergeCells',sheetId:sheet,range});
      const after=await inspect();await insertRow(4);await move(-1);assert.deepEqual(await inspect(),after);
      await reopen();await inspect();await enter();await again('F5',8);
    }else if(key==='nativeImage'||key==='excelImage'){
      await round(key==='excelImage'?'Data':'Image inventory','C2','Original in-cell image','Z');
      const img=async ref=>{const item=await value(ref);record('image',{ref,item});return item.cellImage};
      const initial=await img('B2');assert.ok(initial);
      const shapes=await read('objects');record('floating',{shapes});
      await edit(set('C3',key==='excelImage'?'B':'A'));
      await edit({kind:'sheet.sortRange',sheetId:sheet,range:'A2:C3',hasHeader:false,keys:[{column:3,order:'ascending'}]});
      assert.equal((await img('B3')).partPath,initial.partPath);await move(-1);assert.ok(await img('B2'));await move(1);
      await edit(picture('B3'));assert.equal((await img('B3')).alt,'review');await reopen();await enter();
      assert.equal((await img('B3')).alt,'review');record('after-sort',{shapes:await read('objects')});
      await edit({...picture('B3'),alt:'reopened'});assert.equal((await img('B3')).alt,'reopened');await move(-1);
    }else if(tag==='XC-06'){
      await round('Data','A1',417,2);
      await edit({kind:'sheet.setRange',sheet,startCell:'A4',values:[['Item','Score','Total'],['a',7,0],['b',11,0]]});
      await edit({kind:'sheet.manageStructuredTable',action:'create',sheetId:sheet,header:true,range:'A4:C6',name:'Orders'});
      const table=async()=>(await read('tables')).items[0];
      const change=async(action,args)=>edit({kind:'sheet.manageStructuredTable',action,sheetId:sheet,tableId:(await table()).id,...args});
      await edit({kind:'workbook.upsertDefinedName',name:'BaseValue',formula:'Data!$A$1'});
      await edit(formula('E1','BaseValue+1'));await change('column-formula',{column:2,formula:'=[@Score]*2'});
      await change('totals',{show:true});await expect('C7',36);
      await change('resize',{range:'A4:C8'});await edit(set('B7',13));await expect('C7',26);await expect('C8',62);
      await change('column-formula',{column:2,formula:'=[@Score]*3'});await expect('C7',39);await expect('C8',93);
      await move(-1);await expect('C8',62);await move(1);
      await edit(formula('F1','SUM(Orders[Total])'));await expect('F1',93);await expect('E1',3);
      await edit({...formula('H1','Orders[Total]'),formula:{kind:'dynamicArray',text:'Orders[Total]',range:'H1:H3'}});
      await edit(formula('J1','SUM(_xlfn.ANCHORARRAY(H1))'));await expect('J1',93);
      await expect('H2',33);await expect('H3',39);
      record('table',{model:await table(),binding:await audit('F1')});await reopen();await expect('C8',93);await expect('F1',93);await expect('J1',93);
    }else if(tag==='XQ-01'){
      await expect('A1',417);
      const out=join(project,'copy-'+tag+'.xlsx');
      const prior=id;await reopenSavedOffice(name,selector,90000);id=await activeDocument();
      assert.notEqual(id,prior);assert.equal(sha(path),original);record('readonly-close',{prior,id});
      await enter();await hit('File','.document-ribbon:not([hidden]) .office-file-menu');
      await hit('Save As','[role=menuitem][aria-label="另存为"]');
      const field='dialog.path-picker[open] .path-picker-details input';
      await until(()=>evaluate('Boolean('+ui(field)+')'),'destination');
      await evaluate('(()=>{const field='+ui(field)+';field.value='+JSON.stringify('copy-'+tag+'.xlsx')+';field.dispatchEvent(new Event("input",{bubbles:true}))})()');
      await hit('confirm','dialog.path-picker[open] .path-picker-accept:not(:disabled)');
      await until(()=>existsSync(out),'copy exists');assert.equal(sha(out),original);copyFileSync(out,join(savedChecklistSamples,tag+'-copy.xlsx'));
      await toggleMax(false);await openOffice(name,selector,90000);id=await activeDocument();record('explicit-copy',{output:sha(out)});
      await round('Data','A1',417,4172);await expect('C1',8346);await again('A1',22);
    }else if(tag==='XQ-02'){
      await round('Data','A1',417,4172);
      const before=await read('details','B1');record('color-before',{before});
      await edit({kind:'sheet.setRangeStyle',sheetId:sheet,range:'B1',style:{fill:{pattern:'solid',foreground:{kind:'rgb',rgb:'FF203040'}}}});
      record('color-after',{after:await read('details','B1')});await expect('B1',4173);await expect('C1',8346);
      await move(-1);await expect('C1',8346);await move(1);await reopen();
      record('color-cold',{after:await read('details','B1')});await expect('C1',8346);await enter();await again('A1',77);
    }else if(key==='foreign'){
      await enter();const owner=await read('sheet',undefined,ledger);
      record('unknown-object',{owner});assert.deepEqual(owner.sheet.branches.unsafeObjects,['z:retained']);
      const denied=await edit({kind:'sheet.insertRows',sheetId:ledger,beforeRow:1,count:1},false);
      assert.match(denied.text,/retained/);assert.equal(sha(path),original);
    }else if(key==='dependent'){
      await round('Graph','A9','aa:bb','xy:bb');
      for(const c of ['B9','C9','D9'])await expect(c,'xy');
      const unknown=await expect('E9','#NAME?'),other=await expect('F9','#NAME?');
      assert.match(unknown.formula.text,/^_xludf/);assert.match(other.formula.text,/^FOREIGNFN/);
      await review({stage:'save',targets,object:sheet+'!B9:F9'});await again('A9','zz:dd');
    }else if(key==='group'){
      await round('Results','D24',44,66,sheet,'A24*3');
      const check=async shift=>{
        for(const line of [3,23,24,25,132]){
          const row=line+shift,factor=line===24?3:2;
          const point=await expect('D'+row,(line-2)*factor);
          assert.equal(point.formulaForms.effective,'A'+row+'*'+factor);
          if(line===24)assert.equal(point.formula.kind,'normal');
        }
      };
      await check(0);await insertRow(3);await check(1);await move(-1);await check(0);
      await move(1);await check(1);await move(-1);
      await edit(formula('D24','A24*2'));await expect('D24',44);await reopen();await expect('D24',44);
    }else if(key==='mixed'){
      await round('Results','A66',64,640);
      const probe=async(a,b)=>{
        for(const [ref,n]of [['D66',a],['D67',b]]){
          const current=await expect(ref,n*2);assert.equal(current.formulaForms.effective,'A'+ref.slice(1)+'*2');
          await audit(ref);
        }
        return await value('H1');
      };
      const start=await probe(640,65);await edit(set('A67',650));await probe(640,650);
      await move(-1);assert.equal((await probe(640,65)).value,start.value);await move(1);
      await edit(set('A66',660));await probe(660,650);
      await transfer('G3','I3');await transfer('I3','I4');await transfer('I4','J4');
      for(const ref of ['I3','I4','J4']){
        const c=await expect(ref,Number(ref[1])-2);
        assert.equal(c.formulaForms.effective,'$A'+ref[1]+'+'+ref[0]+'$1');await audit(ref);
      }
      await move(-1);await move(1);await reopen();await probe(660,650);await expect('J4',2);
    }else if(key==='spill'){
      const check=async(a,b,c)=>{
        await expect('E10',a);await expect('E11',b);await expect('E12',c);
        await expect('G10',a);await expect('I10',7);
      };
      await round('Spill Lab','D10',3,1);await check(50,'Occupied cell',null);
      await edit(set('E11',null));await edit(set('D10',3));await check(50,60,70);
      await edit(set('D10',1));await edit(set('E11','User value'));await edit(set('D10',3));
      await check('#SPILL!','User value',null);await edit(set('D10',1));await check(50,'User value',null);
      await edit(set('E11',null));await edit(set('D10',3));await check(50,60,70);
      await move(-1);await check(50,null,null);await move(1);await reopen();await check(50,60,70);
    }else if(key==='dynamic'){
      await round('Data','D1',5,9);await expect('C1',10);
      await edit({kind:'workbook.addSheet',name:'Other'});await edit(set('D1',21,ledger));
      const inspect=async (n,d)=>{
        await expect('B1',n);await expect('C1',d);const before=await audit('B1');
        await review({stage:'calculate',targets:[first],object:sheet+'!B1:C1'});
        assert.deepEqual(await read('precedents','B1'),before);
      };
      await inspect(9,10);await edit(set('A1','Missing!D1'));await inspect('#REF!',77);
      await edit(set('A1','Other!D1'));await inspect(21,22);await edit(set('D1',99));await inspect(21,22);
      await edit(set('D1',42,ledger));await inspect(42,43);await move(-1);await move(1);await reopen();await inspect(42,43);
    }else if(tag==='XF-06'){
      await round('Data','A1',417,5);
      const local=(scopeSheetId,name)=>edit({kind:'workbook.upsertDefinedName',name:'LocalRate',scopeSheetId,formula:name+'!$A$1'});
      await edit({kind:'workbook.addSheet',name:'Rates'});await edit(set('A1',7,ledger));
      await local(sheet,'Data');await local(ledger,'Rates');
      await edit(formula('B4','Rates!LocalRate+LocalRate'));await expect('B4',12);
      await edit({kind:'workbook.renameSheet',sheetId:ledger,name:'Fees'});
      await edit({kind:'workbook.addSheet',name:'Rates'});const later='workbook:sheet:3';
      await edit(set('A1',99,later));await local(later,'Rates');await transfer('B4','D5',true);
      await expect('D5',12);await audit('D5');await edit(set('A1',17,ledger));await expect('D5',22);
      await reopen();await expect('D5',22);await enter();await edit({kind:'workbook.deleteSheet',sheetId:ledger});
      await expect('D5','#REF!');await move(-1);await expect('D5',22);
    }else if(key==='implicit'){
      await round('Data','A3',20,23);await expect('B1','#VALUE!');
      await expect('B2',10);const intersected=await expect('B3',23);await audit('B3');
      assert.equal(intersected.formulaForms.stored,'_xlfn.SINGLE(A2:A4)');assert.equal(intersected.formulaForms.bar,'=@A2:A4');
      await transfer('B3','B4',true);await expect('B4',30);
      await edit({kind:'sheet.setRange',sheet,startCell:'D1',values:[['Item','Score','Total'],['a',7,0],['b',11,0]]});
      await edit({kind:'sheet.manageStructuredTable',action:'create',sheetId:sheet,header:true,range:'D1:F3',name:'Orders'});
      const table=(await read('tables')).items[0];
      await edit({kind:'sheet.manageStructuredTable',action:'column-formula',sheetId:sheet,column:2,formula:'=[@Score]*2',tableId:table.id});
      await expect('F2',14);await expect('F3',22);await audit('F3');await reopen();await expect('B4',30);await expect('F3',22);
    }else if(key==='saved'||key==='direct'){
      await gridValue('Calibration','B4','14');await enter();await edit(set('B4',8),false);
      const check=async()=>{
        const model=await read('sheet',undefined,sheet);
        assert.equal(!!model.sheet.branches,key==='saved');assert.equal(model.sheet.materializedCells,5);
        const locked=await expect('B4',14);assert.equal(locked.protectedCell,true);
        await expect('B6',27,ledger);record('protection',{model});
      };
      await check();await gridValue('Survey Ledger','B4','9');
      await edit({kind:'sheet.setRangeStyle',sheetId:ledger,range:'B4',style:{numberFormat:'0.00'}});
      await move(-1);await move(1);await check();assert.equal(sha(path),original);
      await reopen();await check();assert.equal((await value('B4',ledger)).formattedValue,'9.00');
      await enter();await again('B4',13,ledger);
    }else if(key==='adjacent'||key==='multi'){
      const preflight=async locked=>{
        const r=await review();
        const issues=r.results[0].issues;
        assert.ok(issues.some(i=>i.code==='source-branch:0'&&i.object===ledger&&i.effect==='preserve'));
        assert.equal(issues.some(i=>i.code==='sheet-protected'&&i.object===sheet),locked);
        assert.ok(issues.some(i=>i.code==='branch-different'&&i.object===ledger+'!B4'));
        assert.ok(issues.some(i=>i.code==='branch-alternative-only'&&i.object===ledger+'!H9'));
        assert.equal((await value('H9',ledger)).present,false);
        await expect('B4',5,ledger);
      };
      await enter();await preflight(key==='multi');
      await edit(set('B4',77,ledger),false);
      if(key==='multi'){
        await edit(set('B4',21),false);await edit({kind:'sheet.setProtection',sheetId:sheet,protection:null});
        await preflight(false);await move(-1);await preflight(true);await move(1);
      }
      await round('Calibration','B4',14,21);await preflight(false);await again('B4',27);
    }else if(key==='structure'){
      await round('Survey Ledger','B4',5,9,ledger);
      await edit({kind:'sheet.setRangeStyle',sheetId:ledger,range:'B4',style:{numberFormat:'0.00'}});
      await edit({kind:'sheet.insertRows',sheetId:ledger,beforeRow:1,count:1});
      await expect('B5',9,ledger);await move(-1);await move(1);
      await edit({kind:'sheet.moveRange',sourceSheetId:ledger,destinationSheetId:ledger,range:'A2:B7',destinationCell:'D9'});
      await expect('E12',9,ledger);await move(-1);await expect('B5',9,ledger);await move(1);
      await reopen();const item=await expect('E12',9,ledger);
      assert.equal(item.formattedValue,'9.00');await expect('E14',27,ledger);
      const model=await read('sheet',undefined,ledger);record('moved',{model,details:await read('details','E12',ledger)});
      assert.ok(model.sheet.branches.candidates[1].mirrored);
    }else if(key.startsWith('graph')){
      const count=8192;
      const graph=async(a,b,root,label)=>{
        const c=(root==='B1'?b:a)+1;
        const f=5*count*c+5*count*(count-1)/2,g=14*count*b,h=a*count+count*(count+1)/2;
        const expected=[a,b,c,f,g,h,f+g+h];
        const positions=['A1','B1','C1','F1','G1','H1','I1'];
        const facts=[];
        for(const pos of positions)facts.push(await value(pos));
        const source=await read('precedents','C1'),old=await read('precedents','L3');
        record('graph',{label,expected,facts,source,old});
        assert.deepEqual(facts.map(v=>v.value),expected);
        assert.ok(facts.every(v=>v.valueKind==='number'));
        assert.equal(source.items[0].left,root==='B1'?2:1);
        assert.equal(old.items[0].left,1);
        return expected.at(-1);
      };
      const checkpoint=async label=>{
        const result=await invoke('document.save',{id,revision:(await status()).revision});assert.equal((await status()).dirty,false);
        copyFileSync(path,join(savedChecklistSamples,tag+'-'+label+'.xlsx'));
        record('checkpoint',{label,after:await status()});
      };
      await enter();
      if(tag==='XC-03'){
        await graph(7,71,'A1','initial');
        await manual('A1',8);assert.equal(await graph(8,71,'A1','input'),209887232);
        await edit(set('B1',121));assert.equal(await graph(8,121,'A1','second'),215621632);
        const prior=(await status()).revision;
        await edit(formula('C1','B1+1'));assert.equal(await graph(8,121,'B1','changed'),220250112);
        assert.equal(sha(path),original);await checkpoint('changed');copyFileSync(path,join(savedChecklistSamples,name));
        await move(-1);assert.equal(await graph(8,121,'A1','undo'),215621632);
        await edit(formula('C1','A1+999'),false,prior);
        await move(1);assert.equal(await graph(8,121,'B1','redo'),220250112);
        await manual('C1','=A1+1');await move(-1);await move(1);await move(-1);
        if((await status()).dirty)await reopen();else{
          await reopenSavedOffice(name,selector,120000);id=await activeDocument();record('cold-open',{id});
        }
        await graph(8,121,'B1','reopened');await enter();await edit(formula('C1','A1+1'));await graph(8,121,'A1','re-edit');await move(-1);
      }else if(tag==='XC-02'){
        await graph(7,71,'A1','initial');
        await manual('C1','=B1+1');await graph(7,71,'B1','changed');
        await move(-1);await graph(7,71,'A1','undo');await move(1);
        await edit(set('A1',17));await graph(17,71,'B1','old');
        await edit(set('B1',121));await graph(17,121,'B1','new');
        assert.equal(sha(path),original);await reopen();await graph(17,121,'B1','cold');await enter();
        await edit(set('A1',25));await graph(25,121,'B1','re-edit');await move(-1);
      }else{
        assert.equal(await graph(9,71,'A1','initial'),209936384);
        await manual('A1',10);assert.equal(await graph(10,71,'A1','first'),209985536);
        assert.equal(sha(path),original);await move(-1);await graph(9,71,'A1','undo');await move(1);
        await checkpoint('first');
        await edit(set('A1',11));await graph(11,71,'A1','second');await checkpoint('second');
        await edit(set('A1',10));await graph(10,71,'A1','third');await reopen();
        assert.equal(await graph(10,71,'A1','cold'),209985536);await enter();await again('A1',9);
      }
    }else if(tag==='CM-06'){
      await enter();await select('A1');const rev=(await status()).revision;
      await hit('insert menu','.document-ribbon [data-office-command="插入与删除"]:not(:disabled)');
      await hit('insert row','[role=menuitem][aria-label="插入行"]:not(:disabled)');
      await until(async()=>(await status()).revision>rev,'rebase');
      assert.equal((await expect('B2',418)).formula.text,'A2+1');
      const stale=await edit(formula('B1','A1+20'),false,rev);
      assert.ok(stale.code==='XLSX_STALE_REVISION'||String(stale).includes('版本'));
      await move(-1);await expect('A1',417);await move(1);
      await edit({kind:'workbook.renameSheet',sheetId:sheet,name:'Renamed'});
      await gridValue('Renamed','B2','418');await manual('B2','=Renamed!A2+20');
      const cell=await expect('B2',437);assert.match(cell.formula.text,/Renamed.*!A2\+20/);
      await expect('C2',874);record('bindings',{dependencies:await read('precedents','B2')});
      await move(-1);await expect('C2',836);await move(1);assert.equal(sha(path),original);
      await reopen();await expect('C2',874);await enter();await again('A2',88);
    }else if(key==='protected'){
      await enter();await edit(set('B1',0),false);
      const check=async(n,savedN)=>{
        const live=await value('B1'),stored=await value('B1',sheet,true);
        const current=await review({stage:'save',targets});
        const views=[await read('syntax','B1'),await read('diagnostics'),await preview({view:'formulaAudit',sheet,cell:'B1',direction:'precedents'}),
          await preview({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:2,columnCount:3})];
        record('visibility',{live,stored,views});
        assert.equal(live.value,n);assert.equal(stored.value,savedN);
        assert.equal(live.formula,undefined);assert.equal(stored.formula,undefined);
        assert.ok(!JSON.stringify([views,current]).includes('A1+1'));
      };
      await manual('A1',4172);await check(4173,418);await move(-1);await move(1);await move(-1);
      await edit(set('A1',4172));await check(4173,418);await move(-1);await move(1);
      assert.equal(sha(path),original);await reopen();await check(4173,4173);await enter();await again('A1',88);
    }else if(['gated','broken','fallback','ignorable','mandatory'].includes(key)){
      const model=await read('sheet',undefined,ledger);record('sheet',{model});
      const report=await review({stage:'save',targets});
      if(key==='ignorable'){
        await round('Survey Ledger','B4',5,9,ledger);
        await expect('B6',27,ledger);await again('B4',12,ledger);
      }else if(key==='fallback'){
        await expect('B4',5,ledger);assert.equal(model.sheet.branches.selected,'fallback');
        assert.equal((await value('H9',ledger)).present,false);
      }else{
        const reason=key==='broken'||key==='mandatory'?'unreadable-sheet':'capability-gated';
        assert.ok(report.results[0].issues.some(i=>i.code===reason));
        await assert.rejects(()=>tool('document_read',{id,xlsx:{scope:'range',sheetId:ledger,range:'A1:H9'}}),e=>{
          record('unreadable',{code:e.code,reason:e.cause?.state,message:e.message});return e.code==='XLSX_OPAQUE_SHEET';
        });
        await enter();await edit(set('B4',33,ledger),false);
      }
    }else if(key==='pages'){
      const range=await tool('document_read',{id,xlsx:{scope:'range',sheetId:sheet,range:'A8192:B8192'}});
      record('pages',{range});
    }else if(['strict','transitional','double','conflict','replica'].includes(key)){
      const locked='xl/worksheets/locked.xml',protectedPart=unzipSync(readFileSync(path))[locked];
      const grid=async()=>{
        const model=await read('sheet',undefined,sheet);
        const rows=await Promise.all(cells.map(ref=>value(ref)));
        record('calibration',{model,rows});
        assert.deepEqual(rows.map(c=>c.value),[(key==='strict'?'STRICT':'TRANSITIONAL')+' CALIBRATION','Instrument','Readings','Tide gauge',14]);
        assert.ok(rows.every(c=>c.sourceBranch===0&&c.protectedCell));assert.equal(model.sheet.branches.candidates.length,2);
      };
      await gridValue('Calibration','B4','14');await grid();
      const report=await review();
      for(const [i,code] of ['recipient-may-read-empty','recipient-reads-choice'].entries())
        assert.deepEqual(report.results[i].issues.filter(v=>v.code===code).map(v=>v.object),cells.map(c=>sheet+'!'+c));
      const scope=await review({stage:'save',targets,object:sheet+'!A3:B4'});
      assert.deepEqual(scope.results[0].unchecked,[sheet+'!outside(A3:B4)',ledger]);
      assert.equal(scope.results[0].issues.filter(i=>i.code==='recipient-may-read-empty').length,4);
      const model=(await read('sheet',undefined,ledger)).sheet;
      record('other',{model});await enter();await edit(set('B4',42),false);
      if(key==='conflict'||key==='double'){
        if(key==='double')assert.equal(model.branches.selected,1);
        assert.equal(model.branches.competing,true);
        assert.ok(model.branches.differences.some(d=>d.cell==='H9'));
        await edit(set('B4',9,ledger),false);
        const conflict=await review();
        for(const row of conflict.results)assert.ok(row.issues.some(i=>i.code==='branch-alternative-only'&&i.object===ledger+'!H9'));
        assert.equal(sha(path),original);
      }else{
        await round('Survey Ledger','B4',5,9,ledger);
        await expect('B6',27,ledger);await grid();
        await again('B5',22,ledger);
        if(tag==='XB-06'){
          assert.deepEqual(unzipSync(readFileSync(path))[locked],protectedPart);
          const final=await review();
          assert.deepEqual(final.results.map(r=>r.issues),report.results.map(r=>r.issues));
          await rejectExport();
          await grid();
        }
      }
    }else if(key==='prefix'){
      await gridValue('Graph','B1','aa');
      for(const target of targets){
        const report=await review({stage:'calculate',object:sheet+'!B1:E4',targets:[target]});
        const r=report.results[0];
        assert.deepEqual(['B1','C1','D1'].map(c=>inspect(r,c).value),['aa',target===first?'aa':'#NAME?','aa']);
        for(const row of [3,4])for(const [i,p] of [0,.001,.999,1].entries()){
          const actual=inspect(r,'BCDE'[i]+row).value;
          if(target===first&&row===4)assert.equal(actual,'#NAME?');
          else if(p===0||p===1)assert.equal(actual,target===first?p:'#NUM!');
          else assert.ok(Math.abs(actual-(1-Math.sqrt(1-p)))<2e-14);
        }
      }
      for(const target of [{...second,version:'next'},{...second,language:'en-US'},{...second,purpose:'print'}]){
        const r=(await review({stage:target.purpose==='print'?'print':'calculate',targets:[target],object:sheet+'!C1'})).results[0];
        if(target.purpose==='print')assert.equal(JSON.parse(r.decisions.find(d=>d.rule==='print:'+sheet+'!C1').behavior).text,'aa');
        assert.ok(r.issues.some(i=>i.code==='unverified-environment'));assert.equal(r.decisions.some(d=>d.basis==='observed'),false);
      }
      const before=await value('C1');assert.equal(before.formula.text,'TEXTBEFORE("aa:bb",":",1)');
      await round('Graph','B1','aa','xy',sheet,'TEXTBEFORE("xy:bb",":",1)');
      await expect('D1','aa');assert.equal((await value('C1')).formula.text,before.formula.text);await again('A1',91);
    }else if(key==='hidden'){
      const reports=await review({stage:'save',targets});
      const checks=[reports,await value('B1'),await value('C1'),await read('diagnostics'),await read('syntax','B1'),
        await preview({view:'formulaAudit',sheet,cell:'B1',direction:'precedents'}),await preview({view:'formulaAudit',sheet,direction:'errors'}),
        await preview({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:2,columnCount:3})];
      assert.ok(!JSON.stringify(checks).includes('SECRET_HIDE'));record('filtered',{checks});
      assert.equal(checks[1].value,418);assert.equal(checks[1].formula,undefined);
      await enter();await edit(set('B1',1),false);
    }else if(key==='rewire'){
      await round('Data','C1',6,6,sheet,'B1+1');
      for(const [ref,num,result]of [['A1',29,6],['B1',7,8]]){
        await edit(set(ref,num));const c=await expect('C1',result);assert.equal(c.formula.text,'B1+1');
        const dependencies=await read('precedents','C1');
        const old=await read('dependents','A1'),current=await read('dependents','B1');
        const calc=await preview({view:'xlsx-agent-ast',selector:{scope:'calculation',sheetId:sheet,cell:'C1'}});
        record('bindings',{dependencies,old,current,calc});
        assert.equal(old.items.length,0);assert.equal(current.items[0].cell,'C1');
      }
      await reopen();await expect('C1',8);
    }else if(key==='noformula'){
      await round('Data','A1',417,4172);
      const b=await expect('B1',418);assert.equal(b.formula,undefined);
      const c=await value('C1');assert.equal(c.formula.text,'_xludf.UNRESOLVED(A1)');record('unsupported',{c});await again('A1',8);
    }else if(key==='empty'||key==='blank'){
      const range=await tool('document_read',{id,xlsx:{scope:'range',sheetId:sheet,range:'A1:E3'}});
      record('source-status',{range});if(key==='empty')assert.equal(range.content.xlsx.sourceState,'empty');
      if(key==='blank'){
        const check=async()=>{
          const cells=await Promise.all(['A1','B1','C1','D1','E1'].map(ref=>value(ref)));
          record('blanks',{cells});assert.equal(cells[0].present,false);assert.equal(cells[1].present,true);
          assert.equal(cells[2].storageType,'s');assert.equal(cells[3].formula.text,'""');assert.equal(cells[4].value,0);
        };
        await check();await round('Data','A3','other',25);await check();
      }else await round('Data','A3',null,25);
      await again('A3',32);
    }else if(key==='base'){
      await round('Data','A1',417,4172);await expect('B1',4173);await expect('C1',8346);await again('A1',418);
    }else if(key==='spelling'){
      await round('Data','A1',1,2);
      const before=await value('C1'),formulaText=(await value('B1')).formula.text;
      assert.equal(formulaText,'_xlfn.ERF.PRECISE(A1)');
      assert.equal(before.value,'=ERF.PRECISE(A1)');
      assert.equal((await value('D1')).value,before.value.length);
      assert.equal(before.formula.text,'_xlfn.FORMULATEXT(B1)');
      const report=await review();
      for(const [ref,code] of [['B1','unrecognized-name'],['C1','formula-spelling']])assert.ok(
        report.results[0].issues.some(i=>i.object===sheet+'!'+ref&&i.code===code));
      if(tag==='CM-08'){
        await rejectExport();
        for(const change of [{kind:'workbook.setCalculation',mode:'manual'},picture('F1'),set('A1',3)]){
          await edit(change);
          const updated=await review();
          assert.ok(updated.origin.revision>report.origin.revision);
          await rejectExport();
          if(change.kind==='sheet.insertCellImage'){
            assert.ok(updated.results[0].issues.some(i=>i.code==='local-cell-image'&&i.object===sheet+'!F1'));
            assert.equal((await value('F1',sheet,true)).present,false);
          }else if(change.kind==='workbook.setCalculation'){
            assert.equal(updated.results[0].decisions.find(d=>d.rule==='calculation-mode').behavior,'manual');
          }else{
            await expect('A1',3);assert.equal((await value('A1',sheet,true)).value,2);
          }
          await move(-1);
          const restored=await review();
          assert.deepEqual(restored.results.map(r=>r.issues),report.results.map(r=>r.issues));
        }
      }
      assert.deepEqual(await value('C1'),before);
    }else if(['restricted','errors','tiny'].includes(key)){
      const initial=await value('B1'),dependent=await value('C1');
      assert.equal(initial.value,-1);assert.equal(dependent.value,key==='tiny'?false:-1);
      await review();
      await round('Data','A1',0,1);
      const result=await review();
      assert.equal(result.results[0].local,'allowed');
      for(const saved of [false,true]){
        const b=await value('B1',sheet,saved),c=await value('C1',sheet,saved);
        assert.equal(b.formula.text,initial.formula.text);
        assert.equal(c.formula.text,dependent.formula.text);
        if(key==='errors'){assert.equal(b.value,'#NUM!');assert.equal(c.value,77)}
        if(key==='tiny'){assert.ok(b.value>0&&b.value<1e-19);assert.equal(c.value,true)}
        if(key==='restricted'){assert.equal(b.value,3*0.1);assert.equal(c.value,b.value)}
        record('branch-values',{saved,b,c});
      }
      await again('A1',0);
    }else if(key.startsWith('manual')){
      await enter();await manual('A1',4172);await expect('B1',418);
      await move(-1);await move(1);await move(-1);await edit(set('A1',4172));await expect('B1',418);
      for(const [i,t] of targets.entries()){
        const r=await review({stage:'calculate',viewId:'window-'+i,targets:[t],object:sheet+'!B1:C1'});
        assert.equal(inspect(r.results[0],'C1').value,8346);
        assert.equal((await expect('C1',836)).calculationIssue.code,'MANUAL');
      }
      await move(-1);await move(1);await reopen();await expect('B1',key==='manualSave'?4173:418);await enter();await again('A1',12);
    }else throw Error('Unrecognized input '+key);
    await shot('xlsx-'+tag+'-final');record('verified',{final:await status()});
    await toggleMax(false);
  }
}
