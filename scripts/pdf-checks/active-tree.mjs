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
import { observeEngine } from './support/observe-engine.mjs';
import { installed, packageFile } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { syncBuiltinESMExports } from 'node:module';
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import { copyFileSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const sample = 'pdf-50-canal-native-links-bookmarks-and-text.pdf';
const stopped = new Set(['parsePdfDocumentModel','createPdfDocumentAst','compilePdfDocumentAst',
  'createPdfFile','createPdfIncrementalUpdate','rewritePdfDocument','createPreviewSnapshot']);
const counted = [...stopped,'interpretPdfPage','readPdfAgentAst','editPdfDocumentAst','applyPdfDocumentAstMutation'];
const counters = {};
const guards = [];
let stage = 'open';
const observe = name => {
  const calls = counters[stage] ??= {};
  calls[name] = (calls[name] ?? 0) + 1;
  if (stage === 'active' && stopped.has(name)) {
    guards.push(name);
    throw new Error('Forbidden during active PDF query or edit: ' + name);
  }
};
test('Current PDF AST is shared by tools and the editor without preview, compilation, or reparsing', ()=>
  observeEngine(counted,observe,async instrumented=>{
    const { sample:load, sha:digest, out, verifier, save } = await import('./support/runtime.mjs');
    const { withAgentWorkspace, invokeDocumentTool } = await import('../document-agent-fixture.mjs');
    const { readOfficeSelection } = await installed('growth.documents/dist/reference-selection.js');
    const built=path=>pathToFileURL(packageFile(path)).href;
    const restore=[];
    try {
      // Detect a materialized PDF even if its temporary filename has no extension.
      // Recovery writes are allowed to persist edit commands and original inputs.
      const originals=new Set();
      const recoveryWrites=[];
      for (const [api,names] of [[fs,['open','openSync','writeFile','writeFileSync','appendFile','appendFileSync','createWriteStream']],
        [fsp,['open','writeFile','appendFile']]]) {
        for (const name of names) {
          const native=api[name];
          api[name]=function(file,data,...args) {
            if (stage==='active') {
              const open=name.startsWith('open');
              const writable=!open || (typeof data==='number' ? data&(fs.constants.O_RDWR|fs.constants.O_WRONLY) : /[wa+]/u.test(data));
              if (writable && (/\.pdf(?:\.|$)/iu.test(String(file)) ||
                (typeof data==='string' || data instanceof Uint8Array) && Buffer.from(data.slice(0,5)).toString()==='%PDF-')) {
                if (typeof file==='number' && data instanceof Uint8Array && originals.has(digest(data))
                    && new Error().stack.includes('Documents.keepBase')) {
                  recoveryWrites.push(digest(data));
                  return native.call(this,file,data,...args);
                }
                guards.push(name);
                throw new Error('Unexpected PDF file during active editing: '+name);
              }
            }
            return native.call(this,file,data,...args);
          };
          restore.push(()=>{api[name]=native});
        }
      }
      syncBuiltinESMExports();
      await withAgentWorkspace(out, async (project,tree)=>{
        const path = join(project,sample);
        const twin = join(project,'twin.pdf');
        writeFileSync(path,load(sample));
        copyFileSync(path,twin);
        const before = readFileSync(path);
        const facts = { fixture:sample, source:digest(before), counters, guards, observations:[] };
        const {id:workspace} = await tree.dispatch('workspace.add',{name:'PDF AST',path:project});
        async function open(path) {
          const {id} = await tree.dispatch('document.open',{workspace,path});
          await tree.dispatch('document.mode',{id,edit:true});
          return id;
        }
        const id = await open(path);
        const other = await open(twin);
        const prepare = async name=>{
          const file=join(project,name);
          writeFileSync(file,load(name));
          return {id:await open(file),name,file,source:digest(readFileSync(file))};
        };
        const image=await prepare('pdf-57-canal-shared-image-occurrences.pdf');
        const form=await prepare('pdf-14-form-tree-and-validation.pdf');
        const pages=await prepare('pdf-09-page-organization.pdf');
        const tool=(name,input)=>invokeDocumentTool(tree,workspace,name,input);
        const read = async input => JSON.parse((await tool('document_read',input)).text);
        const query = async (scope,params={}) => (await read({id,pdf:{scope,...params}})).content;
        const selection = anchor => readOfficeSelection(async request =>
          (await tree.dispatch('document.preview',{id,...request})).content, {format:'pdf',page:1,...anchor},true);
        const replace = (target,text) => ({operation:'replaceText',pageNumber:1,target,text});
        const line = color => 'UPPER '+color+' TIDE LOWER';
        const search = async color => {
          const result = await read({id,pdf:{scope:'search',query:color+' TIDE'}});
          const item = result.content.items[0];
          assert.equal(item.parts[0].text,color+' TIDE');
          facts.observations.push([color,result.document.revision,result.content.revision]);
          return { target:item.parts[0].editTarget, revision:result.document.revision, snapshot:result.content.snapshot };
        };
        const original = await search('RED');
        const otherRead = await read({id:other,pdf:{scope:'search',query:'RED TIDE'}});
        const otherTarget = otherRead.content.items[0].parts[0].editTarget;
        assert.notEqual(otherTarget.documentId,original.target.documentId);
        const cursor=(await query('text',{limit:1})).nextCursor;
        assert.ok(cursor);
        await assert.rejects(read({id:other,pdf:{scope:'text',limit:1,cursor}}),/游标/u);
        await assert.rejects(query('text',{limit:2,cursor}),/游标/u);
        await assert.rejects(query('text',{limit:1,cursor:cursor+'!'}),/游标/u);
        await assert.rejects(read({id,path}));
        await assert.rejects(read({id:'does-not-exist'}));
        await assert.rejects(read({id,page:2,pdf:{scope:'text',page:1}}),/页码/u);
        await assert.rejects(read({id,word:{scope:'overview'}}),/格式/u);
        const edit = (revision,target,color) => tool('document_edit',{id,revision,edit:replace(target,line(color))});
        await assert.rejects(edit(original.revision,otherTarget,'WRONG'));
        for (const source of [facts.source,image.source,form.source,pages.source]) originals.add(source);
        facts.recoveryWrites=recoveryWrites;
        stage='active';
        await edit(original.revision,original.target,'BLUE');
        const blue = await search('BLUE');
        assert.equal(blue.target.nodeId,original.target.nodeId);
        await assert.rejects(edit(original.revision,blue.target,'WRONG'));
        await assert.rejects(edit(blue.revision,original.target,'WRONG'));
        await assert.rejects(query('text',{snapshot:original.snapshot}),/快照/u);
        await assert.rejects(query('text',{limit:1,cursor}),/游标/u);
        const page=await query('page',{page:1});
        const node=await query('node',{nodeId:blue.target.nodeId});
        assert.ok(page.streams.some(ref=>ref.objectNumber===node.ref.objectNumber));
        const ref={objectNumber:node.ref.objectNumber,generationNumber:node.ref.generationNumber};
        const object=await query('object',ref);
        assert.equal(object.value.encodedLength,'pending');
        await assert.rejects(query('object',{...ref,path:['data']}),/尚未编译/u);
        const nodePart=await query('node',{nodeId:blue.target.nodeId,path:[0],limit:5});
        assert.equal(nodePart.section.items,'UPPER');
        await assert.rejects(query('node',{nodeId:blue.target.nodeId,path:[1],limit:5,cursor:nodePart.nextCursor}),/游标/u);
        let part=nodePart,whole=part.section.items;
        while (part.nextCursor) {
          part=await query('node',{nodeId:blue.target.nodeId,path:[0],limit:5,cursor:part.nextCursor});
          whole+=part.section.items;
        }
        assert.equal(whole,line('BLUE'));
        assert.ok(part.complete);
        const stream=await query('content-stream',{...ref,limit:100});
        assert.deepEqual(stream.nodes.find(n=>n.nodeId===blue.target.nodeId),node.node);
        assert.deepEqual(node.node.operands,[line('BLUE')]);
        node.node.operands[0]='FORGED';
        assert.deepEqual((await query('node',{nodeId:blue.target.nodeId})).node.operands,[line('BLUE')]);
        await tree.dispatch('document.pdfEdit',{workspace,id,revision:blue.revision,edit:replace(blue.target,line('GREEN'))});
        const green=await search('GREEN');
        await assert.rejects(tool('document_edit',{id,revision:green.revision,edit:{operation:'batch',edits:[
          replace(green.target,'PARTIAL'),replace({...green.target,nodeId:'invalid'},'FAIL'),
        ]}}),/第 2 项/u);
        assert.deepEqual(await search('GREEN'),green);
        for (const [direction,color] of [['undo','BLUE'],['redo','GREEN']]) {
          await tree.dispatch('document.command',{workspace,id,direction});
          await search(color);
        }
        assert.deepEqual(readFileSync(path),before);
        renameSync(path,path+'.held');
        try {
          const all=(await read({id})).content;
          assert.deepEqual(all,(await read({id,page:1})).content);
          assert.deepEqual(all,await query('text',{page:1}));
          const pages=[];
          let next;
          do {
            const page=await query('text',{limit:1,cursor:next});
            next=page.nextCursor;
            pages.push(...page.items);
          } while (next);
          assert.deepEqual(pages,all.items);
          const current=await search('GREEN');
          const point=(type,offset)=>({type,address:{...current.target,offset}});
          const a=point('text-anchor',11),b=point('text-focus',6);
          assert.equal(await selection({targets:[a,b],excerpt:'FAKE'}),'GREEN');
          await assert.rejects(selection({targets:[a,{...b,address:{...b.address,revision:-1}}]}),/失效/u);
          const second=(await query('text',{page:2})).items[0];
          const cross={type:'text-focus',address:{...second.astSelection,pageNumber:2,offset:9}};
          assert.equal(await selection({targets:[point('text-anchor',6),cross]}),'GREEN TIDE LOWER\nB. Source');
          assert.equal(await selection({page:2,targets:[{...cross,type:'text-anchor'},{...b,address:{...b.address,pageNumber:1}}]}),
            'GREEN TIDE LOWER\nB. Source');
          assert.equal((await query('search',{query:'RED TIDE'})).items.length,0);
          assert.ok((await query('paragraphs')).items.some(p=>p.text.includes('GREEN')));
          assert.ok((await query('text',{order:'drawing'})).items.some(item=>item.text===line('GREEN')));
          assert.deepEqual(await search('GREEN'),current);
          facts.pages=pages.length;
        } finally { renameSync(path+'.held',path); }
        const ask = (doc,scope,params={})=>read({id:doc.id,pdf:{scope,...params}});
        const apply = (doc,revision,edit)=>tool('document_edit',{id:doc.id,revision,edit});
        const history = (doc,direction)=>tree.dispatch('document.command',{id:doc.id,workspace,direction});
        const pictures = await ask(image,'objects');
        const uses = pictures.content.items.filter(i=>i.type==='image');
        assert.deepEqual(uses.map(i=>i.page),[1,1,2]);
        assert.equal(new Set(uses.map(i=>i.item.occurrenceId)).size,3);
        assert.equal(new Set(uses.map(i=>i.item.resourceId.split(':').slice(0,3).join(':'))).size,1);
        const picture = uses[1].item;
        const placement = {operation:'setImagePlacement',pageNumber:1,imageName:picture.name,target:picture.editTarget,
          ...picture.editablePlacement,x:picture.editablePlacement.x+7};
        await assert.rejects(apply(image,pictures.document.revision,{...placement,pageNumber:2}));
        await apply(image,pictures.document.revision,placement);
        const xy=async()=> (await ask(image,'objects')).content.items.map(i=>i.item.editablePlacement.x);
        const oldX = uses.map(i=>i.item.editablePlacement.x);
        const newX = [oldX[0],oldX[1]+7,oldX[2]];
        assert.deepEqual(await xy(),newX);
        await history(image,'undo');
        assert.deepEqual(await xy(),oldX);
        await history(image,'redo');
        assert.deepEqual(await xy(),newX);
        const images=async()=> (await ask(image,'objects')).content.items.map(i=>i.item);
        const changedImage=await ask(image,'objects');
        const secondUse=changedImage.content.items[1].item;
        const replacement=execFileSync(verifier,
          ['-c','from PIL import Image; import sys;Image.new("RGB",(6,4),(0,25,241)).save(sys.stdout.buffer,format="PNG")']);
        const replaceOne={operation:'replaceImageOccurrence',pageNumber:1,imageName:secondUse.name,target:secondUse.editTarget,
          mimeType:'image/png',dataBase64:replacement.toString('base64')};
        await apply(image,changedImage.document.revision,replaceOne);
        const immutableKeys=items=>items.map(x=>x.resourceId.split(':').slice(0,3).join(':'));
        const originalKeys=immutableKeys(uses.map(i=>i.item));
        const newKeys=immutableKeys(await images());
        assert.equal(newKeys[0],originalKeys[0]);
        assert.equal(newKeys[2],originalKeys[2]);
        assert.notEqual(newKeys[1],originalKeys[1]);
        await history(image,'undo');
        assert.deepEqual(immutableKeys(await images()),originalKeys);
        await history(image,'redo');
        assert.deepEqual(immutableKeys(await images()),newKeys);
        const fields=await ask(form,'fields');
        const station=fields.content.items.find(f=>f.name==='station');
        assert.equal(station.value,'NB-032');
        const fill={operation:'setFormFieldValue',fieldName:'station',value:'NB-201'};
        await apply(form,fields.document.revision,fill);
        const getStation=async()=> (await ask(form,'fields')).content.items.find(f=>f.name==='station');
        assert.equal((await getStation()).value,'NB-201');
        assert.equal((await getStation()).defaultValue,'NB-032');
        await history(form,'undo');
        assert.equal((await getStation()).value,'NB-032');
        await history(form,'redo');
        assert.equal((await getStation()).value,'NB-201');
        const overview=await ask(pages,'overview');
        assert.equal(overview.content.pageCount,6);
        const heading=(await ask(pages,'text')).content.items.find(i=>i.text==='Foreword');
        const move={operation:'movePage',pageNumber:1,position:3};
        const replaceHeading=replace(heading.editTarget,'Foreword A');
        const batch={operation:'batch',edits:[move,replaceHeading]};
        await apply(pages,overview.document.revision,batch);
        const moved=await ask(pages,'text',{page:3});
        assert.equal(moved.content.items[0].text,'Foreword A');
        assert.equal(moved.content.items[0].pageId,heading.pageId);
        assert.equal(moved.content.items[0].editTarget.nodeId,heading.editTarget.nodeId);
        await history(pages,'undo');
        assert.equal((await ask(pages,'text')).content.items[0].text,'Foreword');
        await history(pages,'redo');
        assert.equal((await ask(pages,'text',{page:3})).content.items[0].text,'Foreword A');
        const addPage={operation:'insertBlankPage',position:2,width:500,height:280};
        const current=await ask(pages,'overview');
        await apply(pages,current.document.revision,addPage);
        const expanded=await ask(pages,'overview');
        assert.equal(expanded.content.pageCount,7);
        assert.equal(expanded.content.pages[3].pageId,heading.pageId);
        const blank=await ask(pages,'text',{page:2});
        assert.deepEqual(blank.content.items,[]);
        assert.ok(blank.content.complete);
        const paged={page:1,lastPage:6,limit:1};
        const beforeDelete=await ask(pages,'text',paged);
        assert.ok(beforeDelete.content.nextCursor);
        await apply(pages,expanded.document.revision,{operation:'deletePage',pageNumber:2});
        await assert.rejects(ask(pages,'text',{...paged,cursor:beforeDelete.content.nextCursor}),/游标/u);
        const restored=await ask(pages,'overview');
        assert.equal(restored.content.pageCount,6);
        assert.equal(restored.content.pages[2].pageId,heading.pageId);
        const annotate={operation:'addTextAnnotation',pageNumber:1,text:'AST witness',x:210,y:100,width:20,height:20};
        await apply(pages,restored.document.revision,annotate);
        const notes=async()=>JSON.stringify((await ask(pages,'annotations')).content.items);
        assert.match(await notes(),/AST witness/u);
        await history(pages,'undo');
        assert.doesNotMatch(await notes(),/AST witness/u);
        await history(pages,'redo');
        assert.match(await notes(),/AST witness/u);
        for(const doc of [pages,image,form]) assert.equal(digest(readFileSync(doc.file)),doc.source);
        facts.otherDocuments={originalKeys,newKeys,instances:uses.map(({page,item})=>[page,item.occurrenceId,item.resourceId]),oldX,newX,
          field:[station.value,(await getStation()).value],pageCounts:[6,7,6],pageId:heading.pageId};
        stage='render';
        const changed=await ask(image,'objects');
        const resource=changed.content.items[1].item.resourceId;
        await assert.rejects(tool('document_render',{id:image.id,resource,snapshot:pictures.content.snapshot}),/快照/u);
        const rendered=await tool('document_render',{id:image.id,resource,snapshot:changed.content.snapshot});
        assert.ok(tree.resources.bytes(rendered.resources[0]).length>0);
        stage='savedPath';
        const saved=await read({path,pdf:{scope:'search',query:'RED TIDE'}});
        assert.equal(saved.content.origin.kind,'saved');
        assert.equal(saved.content.items[0].parts[0].text,'RED TIDE');
        assert.doesNotMatch(JSON.stringify(saved.content),/"editTarget"/u);
        stage='active';
        await search('GREEN');
        assert.deepEqual(readFileSync(path),before);
        assert.deepEqual(guards,[]);
        for (const name of ['interpretPdfPage','readPdfAgentAst','editPdfDocumentAst','applyPdfDocumentAstMutation']) {
          assert.ok(counters.active[name]>0,name);
        }
        stage='save';
        await tree.dispatch('document.save',{id});
        const bytes=readFileSync(path);
        facts.output=digest(bytes);
        assert.notEqual(facts.output,facts.source);
        assert.ok(before.equals(bytes.subarray(0,before.length)));
        assert.ok(counters.save.compilePdfDocumentAst>0 && counters.open.parsePdfDocumentModel>0);
        for (const name of counted) assert.ok(instrumented.has(name),name);
        const extracted=execFileSync(verifier,
          ['-c','import sys,pypdf; print(pypdf.PdfReader(sys.argv[1],strict=True).pages[0].extract_text())',path],{encoding:'utf8'});
        assert.ok(extracted.includes(line('GREEN')));
        const reopened=execFileSync(process.execPath,['--input-type=module','-e',
          "import {readFileSync} from 'node:fs';"+
          "import {parsePdfDocumentAst} from "+JSON.stringify(built('growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentAst.js'))+";"+
          "import {readPdfAgentAst} from "+JSON.stringify(built('growth.document.pdf/dist/engine/pdfRuntime/document/pdfAgentAst.js'))+";"+
          "const ast=parsePdfDocumentAst(readFileSync(process.argv[1])); console.log(JSON.stringify(readPdfAgentAst(ast,{scope:'search',query:'GREEN TIDE'})))",path],
          {encoding:'utf8'});
        assert.ok(JSON.parse(reopened).items[0].parts[0].editTarget);
        stage='authority';
        const sessionA=(await tree.dispatch('session.new',{workspace,name:'PDF query A'})).id;
        const sessionB=(await tree.dispatch('session.new',{workspace,name:'PDF query B'})).id;
        const scoped=async(session,input)=>{
          let reply=await tree.dispatch('tool.invoke',{workspace,session,name:'document_read',input});
          if (reply.detailResource) reply=JSON.parse(tree.resources.bytes(reply.detailResource));
          if (!reply.ok) throw new Error(reply.text);
          return JSON.parse(reply.text);
        };
        const firstSlice={scope:'text',page:1,limit:1};
        const firstRequest=await scoped(sessionA,{id:other,pdf:firstSlice});
        const next={...firstSlice,cursor:firstRequest.content.nextCursor};
        assert.ok(next.cursor);
        await assert.rejects(scoped(sessionB,{id:other,pdf:next}),/游标|当前会话/u);
        assert.ok((await scoped(sessionA,{id:other,pdf:next})).content.items.length);
        const foreign=Buffer.concat([before,Buffer.from('\n% externally replaced identical content nodes\n')]);
        writeFileSync(twin,foreign);
        const refreshed=await open(twin);
        const afterReplace=await read({id:refreshed,pdf:{scope:'search',query:'RED TIDE'}});
        const newTarget=afterReplace.content.items[0].parts[0].editTarget;
        assert.equal(newTarget.nodeId,otherTarget.nodeId);
        assert.notEqual(newTarget.documentId,otherTarget.documentId);
        await assert.rejects(tool('document_edit',{id:refreshed,revision:afterReplace.document.revision,
          edit:replace(otherTarget,line('CROSS'))}),/different document|不同文档/u);
        assert.deepEqual(readFileSync(twin),foreign);
        const latest=await scoped(sessionA,{id:refreshed,pdf:firstSlice});
        const revoked={id:refreshed,pdf:{...firstSlice,cursor:latest.content.nextCursor}};
        await tree.dispatch('document.discard',{workspace,id:refreshed,revision:latest.document.revision});
        await assert.rejects(scoped(sessionA,revoked));
        await assert.rejects(scoped(sessionB,revoked));
        const again=await open(twin);
        assert.notEqual(again,refreshed);
        await assert.rejects(scoped(sessionA,{...revoked,id:again}),/游标/u);
        const mixed=await prepare('pdf-ui-native-caret-mixed-direction-20261211.pdf');
        const cluster=(await ask(mixed,'search',{query:'Á',normalize:'NFC'})).content.items[0].parts[0];
        const excerpt=(start,end)=>readOfficeSelection(async request=>
          (await tree.dispatch('document.preview',{id:mixed.id,...request})).content,{format:'pdf',page:1,targets:[
            {type:'text-anchor',address:{...cluster.selection,offset:start}},
            {type:'text-focus',address:{...cluster.selection,offset:end}}],excerpt:'FORGED'},true);
        assert.equal(await excerpt(cluster.end,cluster.start),'A\u0301');
        await assert.rejects(excerpt(cluster.start,cluster.start+1),/失效/u);
        facts.authority={sameNode:newTarget.nodeId,documentChanged:true,original:digest(before),external:digest(foreign),
          actorMismatchRejected:true,discardRevokes:true,cluster:[cluster.start,cluster.end]};
        stage='otherSaves';
        for (const doc of [pages,image,form]) {
          await tree.dispatch('document.save',{id:doc.id});
          const result=readFileSync(doc.file);
          assert.notEqual(doc.source,digest(result));
          const content=async(scope,page)=>JSON.parse((await tool('document_read',{path:doc.file,pdf:{scope,page}})).text).content.items;
          if (doc===pages) {
            assert.equal((await content('text',3))[0].text,'Foreword A');
            assert.match(JSON.stringify(await content('annotations',1)),/AST witness/u);
          } else if (doc===image) {
            const check=(await content('objects')).map(i=>i.item);
            assert.deepEqual(check.map(i=>i.editablePlacement.x),newX);
            assert.deepEqual(immutableKeys(check),newKeys);
          }
          else assert.equal((await content('fields')).find(f=>f.name==='station').value,'NB-201');
          copyFileSync(doc.file,join(out,doc.name));
        }
        save('active-ast',facts);
        copyFileSync(path,join(out,'active-ast.pdf'));
      });
    } finally {
      stage='cleanup';
      for (const restoreMethod of restore) restoreMethod();
      syncBuiltinESMExports();
    }
  })
);
