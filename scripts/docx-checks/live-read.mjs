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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'live-read');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, before, test } from 'node:test';
import { gzipSync } from 'node:zlib';
import { unzipSync, zipSync } from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');

const fixtures = checkFiles.fixtures;
const output = join(checkFiles.output, 'live-read');
if (output) mkdirSync(output, {recursive:true});
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const inspectState = ({id,revision,cursor,dirty,canUndo,canRedo,version}) => ({id,revision,cursor,dirty,canUndo,canRedo,version});
const batch = (...commands) => ({kind:'document.batch',commands});
const text = (paragraphId,value) => ({kind:'word.setParagraph',paragraphId,runs:[{text:value}]});

let tree, root, project, workspace;
const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
before(async ()=>{
  root=realpathSync(mkdtempSync(join(tmpdir(),'docx-live-read-')));
  project=join(root,'project');
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  tree=new RunningTree(join(root,'runtime'));
  ({id:workspace}=await tree.dispatch('workspace.add',{name:'Word',path:project}));
});
after(async ()=>{
  await tree?.close();
  if (prior===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
  if (root) rmSync(root,{force:true,recursive:true});
});

// All targets originate in document_read. A preview is used only as a separate
// comparison oracle. Both routes edit copies, saving a particular revision.
function scenario(label, sample, run, variant) {
  for (const route of ['editor','agent']) test(label+' / '+route, async () => {
    const name = sample.endsWith('.docx') ? sample :
      readdirSync(fixtures).find(file=>file.startsWith('docx-'+sample+'-') && file.endsWith('.docx'));
    assert.ok(name,sample);
    const file = label.split(' ')[0]+'-'+route;
    const path = join(project,file+'-'+name);
    copyFileSync(join(fixtures,name),path);
    const original = readFileSync(path);
    if (variant) {
      // Construct one controlled test input *before* opening it. All later
      // reads and edits, including edits of malformed fixtures, use the AST.
      const parts=unzipSync(original), {part,change}=variant;
      const xml=Buffer.from(parts[part]).toString();
      const patched=change(xml);
      assert.notEqual(patched,xml);
      parts[part]=Buffer.from(patched);
      writeFileSync(path,zipSync(parts,{mtime:new Date(2026,0,1)}));
    }
    const records = [{label,name,route,sha256:hash(original),
      ...(variant?{variantPart:variant.part,variantSha256:hash(readFileSync(path))}:{})}];
    try {
      let id, phase='initial', step=0;
      const status = async () => inspectState(await tree.dispatch('document.status',{id}));
      const open = async () => {
        const previous=id;
        ({id}=await tree.dispatch('document.open',{workspace,path}));
        assert.notEqual(id,previous);
        await tree.dispatch('document.mode',{id,edit:true});
        records.push({phase,open:await status()});
      };
      await open();
      const invoke = async (name,args) => {
        const input = {id,...args};
        let reply;
        try { reply=await tree.dispatch('tool.invoke',{workspace,name,input}); }
        catch (error) {
          records.push({step,phase,name,input,error:error.message,code:error.code});
          throw error;
        }
        if (reply.detailResource) reply=JSON.parse(tree.resources.bytes(reply.detailResource).toString());
        if (!reply.ok) {
          records.push({step,phase,name,input,error:reply.text});
          throw new Error(reply.text);
        }
        const result=JSON.parse(reply.text);
        records.push({step,phase,name,input,result});
        return result;
      };
      const cursors=new Map(), references=new Map();
      const read = async (scope,options={})=>{
        const selector={scope,...options};
        const before=await status();
        try {
          const data=await invoke('document_read',{word:selector});
          assert.deepEqual(data.source,{kind:'session',id,revision:before.revision});
          assert.equal(data.document.revision,before.revision);
          assert.equal(data.content.kind,'docx.ast-selection');
          const page=data.content.word;
          assert.equal(page.scope,scope);
          const key=[scope,options.id,options.storyId,options.query,options.commentText].join('/');
          if (page.nextCursor) cursors.set(key,{...selector,cursor:page.nextCursor});
          if (page.nodeRef) references.set(key,{scope,id:options.id,storyId:options.storyId,
            reviewMode:options.reviewMode,nodeRef:page.nodeRef});
          return page;
        } finally {
          assert.deepEqual(await status(),before,'reading must not change session state');
        }
      };
      const pages=async (scope,options={})=>{
        const result=[], seen=new Set();
        let cursor;
        do {
          const page=await read(scope,{limit:2,...options,...(cursor?{cursor}:{})});
          if (page.nextCursor) {
            assert.ok(!seen.has(page.nextCursor),'cursor must advance');
            assert.ok(page.nextOffset!==undefined);
            seen.add(page.nextCursor);
          }
          cursor=page.nextCursor;
          result.push(page);
        } while (cursor);
        return result;
      };
      const list=async (...args)=>(await pages(...args)).flatMap(page=>page.items);
      const preview=async ()=>{
        const data=await tree.dispatch('document.preview',{id});
        assert.equal(data.document.revision,(await status()).revision);
        return data.content.word;
      };
      const write=async (command,revision)=>{
        revision ??= (await status()).revision;
        if (route==='agent') {
          const result=await invoke('document_edit',{revision,command});
          assert.equal(result.change.baseRevision,revision);
          assert.equal(result.change.origin,'agent');
        } else {
          try { await tree.dispatch('document.command',{id,revision,command}); }
          catch (error) {
            records.push({phase,step,name:'document.command',id,revision,command,error:error.message,code:error.code});
            throw error;
          }
          records.push({phase,step,name:'document.command',id,revision,command,result:await status()});
        }
      };
      const digest=async ()=>{
        const {layout,...semantic}=await read('digest');
        return semantic;
      };
      const cycle=async (command,verify)=>{
        step++;
        phase='before';
        const bytes=readFileSync(path), before=await status();
        assert.equal(before.dirty,false);
        const oldDigest=await digest();
        await verify(false,phase);
        const pending=[...cursors.values(),...references.values()];
        cursors.clear(); references.clear();
        phase='live';
        await write(command,before.revision);
        const live=await status();
        assert.equal(live.dirty,true);
        assert.equal(live.revision,before.revision+1);
        for (const {scope,...options} of pending)
          await assert.rejects(read(scope,options),/续读|过期|节点引用|失效|版本|引用|纸面布局/u);
        await verify(true,phase);
        const liveDigest=await digest();
        assert.notDeepEqual(liveDigest,oldDigest);
        assert.deepEqual(readFileSync(path),bytes);
        await assert.rejects(write(command,before.revision),/版本|过期|revision/u);
        assert.deepEqual(await status(),live);
        for (const direction of ['undo','redo']) {
          phase=direction;
          await tree.dispatch('document.command',{id,direction});
          const changed=direction==='redo';
          const current=await status();
          records.push({phase,step,current});
          assert.equal(current.dirty,changed);
          assert.equal(current.cursor,changed?live.cursor:before.cursor);
          assert.deepEqual(await digest(),changed?liveDigest:oldDigest);
          await verify(changed,phase);
        }
        assert.deepEqual(readFileSync(path),bytes);
        phase='save';
        const {revision}=await status();
        await tree.dispatch('document.save',{id,revision});
        assert.equal((await status()).dirty,false);
        assert.notDeepEqual(readFileSync(path),bytes);
        records.push({phase,step,revision,sha256:hash(readFileSync(path))});
        if (output) copyFileSync(path,join(output,file+'-'+step+'.docx'));
        await tree.dispatch('document.discard',{id});
        phase='reopen';
        await open();
        assert.equal((await status()).dirty,false);
        await verify(true,phase);
        cursors.clear(); references.clear();
      };
      const resource=async ({path:resource,nodeRef})=>{
        const before=await status();
        try {
          const reply=await tree.dispatch('document.resource',{id,resource,nodeRef,revision:before.revision});
          const bytes=Buffer.from(reply.base64,'base64');
          records.push({phase,step,name:'document.resource',id,resource,nodeRef,revision:before.revision,sha256:hash(bytes)});
          return bytes;
        } catch(error) {
          records.push({phase,step,name:'document.resource',id,resource,nodeRef,error:error.message});
          throw error;
        } finally { assert.deepEqual(await status(),before); }
      };
      const saved=async (scope,options={})=>{
        const data=await invoke('document_read',{id:undefined,path,word:{scope,...options}});
        assert.equal(data.source.kind,'saved');
        assert.ok(data.source.version);
        return data.content.word;
      };
      const publish=async (layout,revision)=>{
        revision??=(await status()).revision;
        const request={id,revision,view:'word-paper-positions',...layout};
        records.push({phase,step,name:'document.preview',request});
        return tree.dispatch('document.preview',request);
      };
      const dispatch=async (name,args)=>{
        try {
          const result=await tree.dispatch(name,args);
          records.push({phase,step,name,input:args,result});
          return result;
        } catch(error) {
          records.push({phase,step,name,input:args,error:error.message,code:error.code});
          throw error;
        }
      };
      await run({read,pages,list,preview,cycle,status,invoke,write,resource,saved,original,publish,dispatch,path});
      assert.deepEqual(readFileSync(join(fixtures,name)),original);
      await tree.dispatch('document.discard',{id});
      records.push({result:'PASS',step});
    } finally {
      if (output) writeFileSync(join(output,file+'.json.gz'),gzipSync(JSON.stringify(records)));

    }
  });
}

scenario('RQ-01 first editable location in blank paper','86',async ({read,cycle})=>{
  const first=(await read('overview')).firstEditablePosition;
  assert.ok(first?.paragraphId);
  assert.equal(first.offset,0);
  await cycle(text(first.paragraphId,'登记录入'),async changed=>{
    const overview=await read('overview');
    assert.equal(overview.blockCount,1);
    assert.deepEqual(overview.firstEditablePosition,first);
    assert.equal((await read('paragraph',{id:first.paragraphId})).text,changed?'登记录入':'');
  });
});

scenario('RQ-01-04 inserted section, changed page size, retired section reference','22',async ({read,list,cycle,preview})=>{
  const body=await list('body');
  const sections=async ()=>{
    const word=await preview(), overview=await read('overview',{limit:1});
    assert.equal(overview.blockCount,word.blocks.length);
    assert.equal(overview.total,word.sections.length);
    const rows=await list('overview',{limit:1});
    for (const [i,s] of rows.entries()) {
      assert.equal(s.id,word.sections[i].id);
      const blocks=await list('section',{id:s.id,limit:3});
      assert.deepEqual(blocks.map(b=>b.id),word.blocks.slice(s.startBlockIndex,s.endBlockIndex).map(b=>b.id));
      assert.deepEqual((await read('section',{id:s.id})).section,s);
    }
    return rows;
  };
  await cycle({kind:'word.insertSectionBreak',afterParagraphId:body[5].id,sectionStart:'nextPage'},async changed=>{
    const entries=await sections();
    assert.equal(entries.length,changed?3:2);
    assert.equal(entries[0].endBlockIndex,changed?6:8);
    assert.ok(entries.at(-1).footers[0].inherited);
  });
  const previous=await sections(), last=previous.at(-1);
  await cycle({kind:'word.setSectionLayout',sectionId:last.id,pageWidth:842,pageHeight:595,orientation:'landscape',
    margins:{left:72,right:54}},async changed=>{
    const rows=await sections(), s=rows.at(-1);
    assert.deepEqual(rows.slice(0,-1),previous.slice(0,-1));
    assert.deepEqual(s.headers,last.headers);
    assert.deepEqual(s.footers,last.footers);
    const p=s.pageLayout;
    assert.deepEqual([p.width,p.height,p.orientation,p.margins.left,p.margins.right],changed?[842,595,'landscape',72,54]:[612,792,'portrait',61.9,61.9]);
  });
  await cycle({kind:'word.deleteSectionBreak',sectionId:previous[1].id},async changed=>{
    assert.equal((await sections()).length,changed?2:3);
    if (changed) await assert.rejects(read('section',{id:last.id}),/分节节点/u);
  });
});

scenario('RQ-02 style hierarchy and explicit body level','22',async ({list,read,preview,cycle})=>{
  const body=await list('body'), id=body[1].id;
  const update=paragraphFormat=>({kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat});
  for(const [format,prior,level] of [[{styleId:'Heading2'},undefined,1],[{outlineLevel:2},1,2],
      [{outlineLevel:9},2,undefined],[{styleId:'Normal'},undefined,undefined]]) {
    await cycle(update(format),async changed=>{
      const rows=await list('outline',{limit:1}), word=await preview();
      assert.deepEqual(rows.map(r=>[r.id,r.outlineLevel]),word.outline.map(r=>[r.paragraphId,r.level]));
      assert.equal(rows.find(r=>r.id===id)?.outlineLevel,changed?level:prior);
      const detail=await read('paragraph',{id});
      if (changed && format.styleId) assert.equal(detail.styleId,format.styleId);
      if (changed && format.outlineLevel===9) assert.equal(detail.outlineLevel,9);
    });
  }
});

scenario('RQ-03 paginate a moved paragraph across a table','22',async ({list,preview,cycle})=>{
  const before=await list('body'), ids=before.map(b=>b.id), moved=ids.slice();
  assert.equal(before[3].type,'table');
  moved.splice(1,1); moved.splice(5,0,ids[1]);
  await cycle({kind:'word.moveParagraphs',paragraphIds:[ids[1]],targetParagraphId:ids[5],position:'after'},async changed=>{
    const current=(await list('body',{limit:3})).map(b=>b.id);
    assert.deepEqual(current,changed?moved:ids);
    assert.deepEqual(current,(await preview()).blocks.map(b=>b.id));
    assert.equal(new Set(current).size,current.length);
  });
});

scenario('RQ-05 contiguous UTF-16 ranges, hyperlinks and comments','86',async ({read,list,pages,cycle})=>{
  const id=(await list('body'))[0].id, emoji='👩🏽‍💻', href='https://example.org/ink';
  const runs=[{text:'甲'+emoji+'乙',bold:true},{text:'原稿',href}];
  const value=runs.map(r=>r.text).join('');
  await cycle(batch({kind:'word.setParagraph',paragraphId:id,runs},
    {kind:'word.addComment',startParagraphId:id,endParagraphId:id,startOffset:0,endOffset:1,
      text:'定位',author:'J',date:'2026-12-01T00:00:00Z'}),async changed=>{
    const detail=await read('paragraph',{id,explainFormat:true});
    const slices=await pages('paragraph',{id,limit:2});
    assert.equal(slices.map(x=>x.text).join(''),detail.text);
    assert.equal(detail.text,changed?value:'');
    let offset=0;
    for (const page of slices) {
      assert.equal(page.offsetUnit,'utf-16');
      assert.equal(page.startOffset,offset);
      for(const run of page.runs) assert.equal(run.text,value.slice(run.startOffset,run.endOffset));
      offset=page.endOffset;
    }
    if (changed) {
      assert.equal(slices[1].text,emoji);
      for(const offset of [2,3,5,6]) await assert.rejects(read('paragraph',{id,offset}),/字符中间/u);
      assert.equal(detail.runs[0].formatSources.bold,'direct');
      assert.equal(detail.runs.at(-1).href,href);
      const [comment]=await list('comments');
      assert.deepEqual([comment.startParagraphId,comment.endParagraphId],[id,id]);
      assert.equal(detail.text.slice(comment.startOffset,comment.endOffset),'甲');
    }
  });
});

scenario('RQ-06 logical columns, header and nested table after an outer merge','20',async ({list,read,cycle})=>{
  const outer=(await list('body')).find(item=>item.type==='table');
  const row=(await list('table',{id:outer.id}))[3];
  const inner=row.cells[1].nestedTableIds[0];
  const original=await list('table',{id:inner});
  await cycle({kind:'word.mergeTableCells',tableId:outer.id,startCellId:row.cells[2].id,endCellId:row.cells[3].id},
    async changed=>{
      const current=await list('table',{id:outer.id,limit:1});
      assert.ok(current[0].repeatHeader);
      const column=await list('table',{id:outer.id,column:4});
      assert.deepEqual(column[3].cells,[current[3].cells.at(-1)]);
      assert.equal(column[3].cells[0].colSpan??1,changed?2:1);
      assert.equal(current[3].cells[1].nestedTableIds[0],inner);
      const innerTable=await read('table',{id:inner});
      assert.equal(innerTable.depth,2);
      assert.deepEqual(innerTable.tablePath,[outer.id]);
      assert.equal(innerTable.cellId,row.cells[1].id);
      assert.deepEqual(await list('table',{id:inner}),original);
      const cell=await read('cell',{id:original[0].cells[0].id});
      assert.deepEqual(cell.tablePath,[outer.id,inner]);
      assert.equal(cell.tableId,inner);
    });
});

scenario('RQ-07 merge and split using coordinates and identity, repeated text','43',async ({read,list,cycle})=>{
  const {id}=(await list('body')).find(b=>b.type==='table');
  const original=await list('table',{id});
  const a=original[1].cells[0], b=original[2].cells[1];
  const check=async merged=>{
    const rows=await list('table',{id,column:2,limit:1});
    const first=rows[1].cells[0], follower=rows[2].cells[0];
    const detail=await read('cell',{id:follower.id,limit:1});
    assert.deepEqual([detail.tableId,detail.rowId,detail.row,detail.column,detail.colSpan],
      [id,rows[2].id,3,merged?1:2,merged?2:1]);
    assert.equal(detail.masterCellId,merged?a.id:follower.id);
    const master=await read('cell',{id:detail.masterCellId,limit:1});
    assert.equal(master.rowSpan,merged?2:1);
    if (merged) {
      assert.equal(first.rowSpan,2);
      assert.equal(master.verticalMerge,'restart');
      assert.equal(detail.verticalMerge,'continue');
      const blocks=await list('cell',{id:master.id,limit:1});
      assert.deepEqual(blocks.map(p=>p.id),original.slice(1,3).flatMap(r=>r.cells.slice(0,2).map(c=>c.firstBlock.id)));
    }
    const same=await Promise.all(rows.slice(3).map(row=>read('cell',{id:row.cells[0].id})));
    assert.equal(same[0].items[0].preview,same[1].items[0].preview);
    assert.notEqual(same[0].id,same[1].id);
    assert.notEqual(same[0].items[0].id,same[1].items[0].id);
    const p=await read('paragraph',{id:same[0].items[0].id});
    assert.equal(p.cellId,same[0].id);
    assert.equal(p.text,'14');
  };
  await cycle({kind:'word.mergeTableCells',tableId:id,startCellId:a.id,endCellId:b.id},check);
  await cycle({kind:'word.splitTableCell',tableId:id,cellId:a.id},changed=>check(!changed));
});

scenario('RQ-08-16 same search in body, independent header and text box','90',async ({read,list,cycle})=>{
  const body=await list('body'), para=body[4];
  const stories=await list('stories'), box=stories.find(s=>s.kind==='text-box');
  const header=stories.find(s=>s.kind==='header'), second=header.references[1].sectionId;
  const query='dispatch', original='Independent radio dispatch.', replacement='Radio dispatch.';
  const search=storyId=>list('search',{query,storyId,limit:1});
  const verify=async changed=>{
    const regions=await list('stories',{limit:2});
    for (const kind of ['body','header','footer','comment','footnote','endnote','text-box'])
      assert.ok(regions.some(s=>s.kind===kind),kind);
    const headers=regions.filter(s=>s.kind==='header');
    assert.equal(headers.length,changed?2:1);
    const originalHeader=headers.find(s=>s.id===header.id);
    const originalBlocks=await list('stories',{id:header.id,limit:1});
    const oldSource=await read('paragraph',{storyId:header.id,id:originalBlocks[0].id});
    assert.equal(oldSource.text,'Spillway filing header');
    assert.equal(originalHeader.references.length,changed?1:2);
    const currentHeader=headers.find(s=>s.references.some(r=>r.sectionId===second));
    assert.equal(currentHeader.references.at(-1).inherited,!changed);
    if(changed) assert.notEqual(currentHeader.partPath,header.partPath);
    const all=await search('*');
    assert.equal(all.length,changed?3:1);
    assert.equal((await search()).length,changed?1:0);
    for (const hit of all) {
      const {storyId,paragraphId:id,startOffset,endOffset}=hit;
      const paragraph=await read('paragraph',{storyId,id});
      assert.equal(paragraph.text.slice(startOffset,endOffset),query);
      const exact=await search(storyId);
      assert.deepEqual(exact,[hit]);
      assert.equal(hit.replacementCandidate,storyId==='word:story:body');
      assert.equal(hit.offsetUnit,'utf-16');
    }
    const drawing=(await read('drawings',{id:box.frames[0].drawingId})).item;
    assert.equal(drawing.paragraphId,box.frames[0].paragraphId);
    assert.equal(drawing.text,changed?replacement:original);
    assert.equal((await read('stories',{id:box.id})).items[0].preview,drawing.text);
  };
  await cycle(batch(text(para.id,'工单😀 dispatch'),
    {kind:'word.setHeaderFooter',sectionId:second,story:'header',type:'default',text:'Header dispatch',alignment:'left'},
    {kind:'word.setTextBoxText',drawingId:box.frames[0].drawingId,text:replacement}),verify);
  const [hit]=await search();
  const {paragraphId,startOffset,endOffset,expectedText}=hit;
  await cycle({kind:'word.replaceFoundRanges',ranges:[{paragraphId,startOffset,endOffset,expectedText}],replacement:'确认'},
    async changed=>{
      assert.equal((await search()).length,changed?0:1);
      assert.equal((await search('*')).length,changed?2:3);
      assert.equal((await read('paragraph',{id:para.id})).text,changed?'工单😀 确认':'工单😀 dispatch');
    });
});

const png=()=>readFileSync(join(fixtures,'docx-72-berth-route.png'));
const picture=()=>({fileName:'route.png',mimeType:'image/png',base64:png().toString('base64')});
scenario('RQ-09 new image relationship distinguished from saved package','86',async ({read,list,cycle,saved,resource})=>{
  const rel='word/_rels/document.xml.rels', path='word/media/route.png';
  const para=(await list('body'))[0];
  const deps={dependencies:true,limit:1};
  const related=page=>page.items.filter(x=>x.path===path);
  await cycle({kind:'word.insertImage',paragraphId:para.id,offset:0,width:40,height:40,...picture()},async(changed,phase)=>{
    const parts=await list('package',{limit:5});
    const relations=await list('package',deps);
    assert.equal(parts.some(x=>x.path===path),changed);
    const savedVersion=await saved('package',{dependencies:true,limit:100});
    assert.equal(related(savedVersion).length,phase==='reopen'?1:0);
    assert.equal(parts.some(p=>p.path===rel),changed);
    if(changed) assert.equal((await read('package',{id:rel})).part.origin,phase!=='reopen'?'ast':'source');
    else await assert.rejects(read('package',{id:rel}),/没有部件/u);
    const links=relations.filter(x=>x.path===path);
    assert.equal(links.length,Number(changed));
    if (changed) {
      assert.deepEqual([links[0].part,links[0].status,links[0].target],['word/document.xml','embedded','media/route.png']);
      const [drawing]=await list('drawings');
      assert.equal(drawing.resourceId,path);
      const [entry]=await list('resources');
      assert.equal(entry.path,path);
      assert.equal(hash(await resource(entry)),hash(png()));
    }
  });
});

scenario('RQ-21 one of two shared image references changes, stale host token denied','23',async ({read,list,cycle,resource,original})=>{
  const [a,b]=await list('drawings',{limit:1});
  assert.equal(a.resourceId,b.resourceId);
  const prior=unzipSync(original)[a.resourceId];
  assert.notEqual(hash(prior),hash(png()));
  const old=(await list('resources')).find(x=>x.path===a.resourceId);
  await cycle({kind:'word.replaceImage',drawingId:a.id,...picture()},async (changed,phase)=>{
    const before=(await read('drawings',{id:a.id})).item;
    const peer=(await read('drawings',{id:b.id})).item;
    assert.equal(before.resourceId===peer.resourceId,!changed);
    const entries=await list('resources',{limit:1});
    for(const [drawing,expected] of [[before,changed?png():prior],[peer,prior]]){
      const entry=entries.find(e=>e.path===drawing.resourceId);
      assert.ok(entry?.nodeRef);
      const view=await read('resources',{id:entry.id,nodeRef:entry.nodeRef});
      assert.equal(view.item.path,entry.path);
      assert.equal(hash(await resource(entry)),hash(expected));
    }
    if(phase!=='before') await assert.rejects(resource(old),/nodeRef|失效/u);
  });
});

scenario('RQ-10 update embedded series and preserve the other chart sources','45',async ({read,list,cycle})=>{
  const charts=await list('charts',{limit:1});
  const {id}=charts.find(c=>c.drawingId==='11');
  const series=await list('charts',{id,limit:1});
  const values=[42,43,52];
  const peers=await Promise.all(charts.filter(c=>c.id!==id).map(c=>list('charts',{id:c.id,limit:1})));
  await cycle({kind:'word.updateChart',drawingId:id,title:'检验压力',embeddedSeries:{plotIndex:0,seriesIndex:0,values}},
    async changed=>{
      const chart=(await read('charts',{id})).chart;
      assert.equal(chart.workbook.kind,'embedded');
      assert.equal(chart.dataSource,'embedded');
      const items=await list('charts',{id,limit:1});
      assert.equal(chart.seriesCount,items.length);
      assert.deepEqual(items[0].values,changed?values:[42,39,52]);
      assert.equal(items[0].valueFormula,"'Review Data'!$B$2:$B$4");
      assert.deepEqual(items.slice(1),series.slice(1));
      const others=await Promise.all(charts.filter(c=>c.id!==id).map(c=>list('charts',{id:c.id,limit:1})));
      assert.deepEqual(others,peers);
      for(const item of [...items,...others.flat()]) {
        assert.equal(item.values?.length??0,Math.min(8,item.valueCount));
        assert.equal(item.categories?.length??0,Math.min(8,item.categoryCount));
      }
    });
});

scenario('ChartSpacing exact axis and plot identity from AST reads','45',async ({read,list,cycle,status,write})=>{
  const chart=(await list('charts'))[0], {id}=chart;
  const source=await read('charts',{id}), category=chart.axes.find(axis=>axis.type==='category');
  assert.equal(category.labelOffset,100);
  const spacing={kind:'word.updateChart',drawingId:id,
    plotSpacing:{plotIndex:source.items[0].plotIndex,gapWidth:241,overlap:-35},
    axisLabelOffset:{axisId:category.id,percent:210}};
  await cycle(spacing,async changed=>{
    const {chart:current,items}=await read('charts',{id});
    assert.deepEqual(current.axes,source.chart.axes.map(axis=>axis.id===category.id&&changed?{...axis,labelOffset:210}:axis));
    assert.deepEqual(items,source.items.map(item=>changed?{...item,gapWidth:241,overlap:-35}:item));
  });
  const prior=await status();
  await assert.rejects(write({...spacing,axisLabelOffset:{axisId:category.crossesAxisId,percent:17}}),/unique category/u);
  assert.deepEqual(await status(),prior);
});

scenario('RQ-12 inherited and overridden run colors and a removed style','18',async ({read,list,cycle})=>{
  const paragraph=(await list('body')).find(b=>b.styleId==='TransferNote');
  const style=async id=>(await read('styles',{id})).style;
  const {basedOn}=await style(paragraph.styleId);
  assert.equal(basedOn,'MeasurementBase');
  const color='#135246';
  await cycle(batch({kind:'word.updateStyle',styleId:basedOn,runFormat:{color}},
    {kind:'word.deleteStyle',styleId:'SpareJacket'}),async changed=>{
    const styles=await list('styles',{limit:65});
    assert.equal(styles.some(s=>s.id==='SpareJacket'),!changed);
    if (changed) await assert.rejects(style('SpareJacket'),/没有对象/u);
    const detail=await read('paragraph',{id:paragraph.id,explainFormat:true});
    const [inherited,override]=detail.runs;
    assert.deepEqual(detail.format.paragraph.chain.slice(0,2).map(x=>x.id),[paragraph.styleId,basedOn]);
    assert.equal(inherited.color,changed?color:'#234E6E');
    assert.equal(inherited.formatSources.color,'paragraphStyle');
    assert.equal(override.color,'#AD3131');
    assert.equal(override.formatSources.color,'direct');
    assert.equal((await style(basedOn)).runFormat.color,inherited.color);
  });
});

scenario('RQ-13 promote a branch, correlate the parent edges and shape cache','94',async ({read,list,cycle})=>{
  const {id}=(await list('diagrams'))[0];
  const nodes=await list('diagrams',{id,limit:2});
  const find=(items,label)=>items.find(n=>n.text===label);
  const moving=find(nodes,'Gauge log'), inlet=find(nodes,'Intake'), lead=find(nodes,'Shift lead');
  await cycle({kind:'word.changeDiagramLevel',drawingId:id,nodeId:moving.id,direction:'promote'},async changed=>{
    const current=await list('diagrams',{id,limit:2}), node=find(current,'Gauge log');
    assert.deepEqual(current.map(n=>n.id).sort(),nodes.map(n=>n.id).sort());
    assert.equal(node.parentId,changed?lead.id:inlet.id);
    assert.equal(find(current,'Gauge audit').parentId,moving.id);
    const {diagram}=(await read('drawings',{id})).item;
    const link=diagram.connections.find(c=>c.type==='parent-of'&&c.destinationId===moving.id);
    assert.deepEqual([node.parentId,node.order],[link.sourceId,link.sourceOrder]);
    const y=label=>diagram.cachedDrawing.find(shape=>shape.label?.text===label).y;
    assert.equal(y('Gauge log')===y('Intake'),changed);
    assert.ok(y('Gauge audit')>y('Gauge log'));
  });
});

scenario('RQ-14 reply text pagination and thread-local resolution','27',async ({read,list,cycle,pages})=>{
  const roots=await list('comments'), root=roots.find(c=>c.id==='42');
  const reply=(await list('comments',{id:root.id}))[0], emoji='👩🏽‍💻', value=('甲'+emoji+'é').repeat(64);
  await cycle(batch({kind:'word.updateComment',commentId:reply.id,author:reply.author,text:value},
    {kind:'word.setCommentResolved',commentId:root.id,resolved:true}),async changed=>{
    const other=comments=>comments.filter(c=>c.id!==root.id);
    assert.deepEqual(other(await list('comments')),other(roots));
    const detail=await read('comments',{id:root.id});
    assert.equal(detail.comment.resolved===true,changed);
    const child=(await list('comments',{id:root.id,limit:1})).find(c=>c.id===reply.id);
    assert.deepEqual([child.author,child.replyToCommentId,child.startParagraphId,child.startOffset,child.endOffset],
      [reply.author,root.id,root.startParagraphId,root.startOffset,root.endOffset]);
    const slices=await pages('comments',{id:child.id,commentText:true,limit:47});
    assert.equal(slices.map(p=>p.text).join(''),changed?value:reply.text);
    if (changed) {
      await assert.rejects(read('comments',{id:child.id,commentText:true,offset:3}),/字素边界/u);
      const ends=new Set([...new Intl.Segmenter('zh',{granularity:'grapheme'}).segment(value)].map(p=>p.index+p.segment.length));
      assert.ok(slices.every(p=>ends.has(p.endOffset)));
    }
  });
});

scenario('RQ-19 denominator-only edit preserves numerator, siblings and empty slots','33',async ({read,list,cycle})=>{
  const items=await list('equations',{limit:1});
  const trees=async ()=>Promise.all(items.map(async ({id})=>(await read('equations',{id})).item.ast));
  const prior=await trees();
  const fraction=(await read('equations',{id:items[0].id})).item;
  const path=[0,1,0,0], changedTree=structuredClone(prior);
  const leaf=path.reduce((node,index)=>node.children.filter(c=>c.kind==='element')[index],changedTree[0]);
  const expected=leaf.children[0].text, replacement='coefficient+8';
  leaf.children[0].text=replacement;
  await cycle({kind:'word.editMathSlot',paragraphId:fraction.paragraphId,ordinal:fraction.ordinal,path,expected,text:replacement},
    async changed=>{
      const all=await trees();
      assert.deepEqual(all,changed?changedTree:prior);
      const detail=(await read('equations',{id:items[0].id})).item;
      assert.equal(detail.text,changed?fraction.text.replace(expected,replacement):fraction.text);
      assert.equal(detail.ast.children[0].name,'f');
      assert.deepEqual(detail.ast.children[0].children.map(x=>x.name),['num','den']);
    });
});

scenario('RQ-11 binding and display are independently addressable','76-xml',async ({read,list,cycle})=>{
  const control=(await list('controls',{limit:1})).find(c=>c.title==='Dispatch reference');
  const {id}=control;
  const view=async ()=>(await read('controls',{id})).control;
  const original=await view(), value='当地调度 122';
  await cycle({kind:'word.updateContentControl',contentControlId:id,value},async changed=>{
    const item=await view();
    assert.equal(item.text,changed?value:original.text);
    assert.equal(item.binding.value,changed?value:original.binding.value);
    assert.equal(item.binding.xpath,'/fac:inspection[1]/fac:dispatch[1]/fac:reference[1]');
    assert.equal(item.binding.storeItemId,original.binding.storeItemId);
    assert.equal(item.title,original.title);
    assert.equal(item.type,'plain-text');
    assert.equal(item.paragraphId,original.paragraphId);
    assert.equal(item.showingPlaceholder===true,false);
    const hits=await list('search',{query:item.text});
    assert.ok(hits.length);
    assert.ok(hits.every(x=>!x.replacementCandidate));
  });
});
scenario('RQ-11-lock locked nested control does not inherit another choice value','39',async ({read,list,cycle,write,status})=>{
  const controls=await list('controls');
  const choice=controls.find(c=>c.title==='Release decision');
  const locked=controls.find(c=>c.lock==='both');
  const values=await list('controls',{id:choice.id,limit:1});
  const selected=values.find(v=>v.value!==choice.selectedValue);
  await cycle({kind:'word.updateContentControl',contentControlId:choice.id,value:selected.value},async changed=>{
    const item=(await read('controls',{id:choice.id})).control;
    assert.equal(item.selectedValue,changed?selected.value:choice.selectedValue);
    assert.equal(item.text,changed?selected.displayText:choice.text);
    assert.deepEqual(await list('controls',{id:choice.id,limit:1}),values);
    const officer=(await read('controls',{id:locked.id})).control;
    assert.equal(officer.lock,'both');
    assert.ok(controls.some(c=>c.id===officer.parentContentControlId));
    assert.equal(officer.text,locked.text);
    const state=await status();
    await assert.rejects(write({kind:'word.updateContentControl',contentControlId:locked.id,value:'bad'}),/锁定|locked/u);
    assert.deepEqual(await status(),state);
  });
});

scenario('RQ-15 dirty plain REF cache detected and refreshed from bookmark source','22',async ({list,read,cycle})=>{
  const [a,b]=await list('body');
  const mark={kind:'word.insertBookmark',name:'Gauge',startParagraphId:a.id,endParagraphId:a.id,startOffset:0,endOffset:5};
  const field={kind:'word.insertField',paragraphId:b.id,offset:0,representation:'simple',instruction:'REF Gauge',result:'Relay'};
  const find=async ()=>(await list('fields',{limit:1})).find(f=>f.instruction===field.instruction);
  await cycle(batch(mark,field),async changed=>assert.equal(!!await find(),changed));
  const {id}=await find();
  const verify=async (current,expected,stale)=>{
    const detail=await read('fields',{id});
    const value=await read('paragraph',{id:a.id});
    assert.equal(value.text.slice(0,5),current);
    assert.equal(detail.field.instruction,field.instruction);
    assert.equal(detail.syntax.items[0].text,field.instruction);
    assert.equal(detail.field.result,expected);
    assert.equal(detail.field.locked,false);
    assert.equal(detail.field.hasCachedResult,true);
    assert.deepEqual(detail.dependencies.sources,[{type:'bookmark',key:'gauge'}]);
    assert.equal(detail.dependencies.dirty,stale);
    assert.equal(detail.dependencies.reason,stale?'bookmark-result-mismatch':undefined);
  };
  await cycle({kind:'word.editTextSelection',paragraphId:a.id,startOffset:1,endOffset:2,text:'A'},
    changed=>verify(changed?'RAlay':'Relay','Relay',changed));
  await cycle({kind:'word.refreshFields',fieldIds:[id]},changed=>verify('RAlay',changed?'RAlay':'Relay',!changed));
});

scenario('RQ-17 move both endpoints and rename a bookmark in a cross-paragraph selection','docx-46-cedar-well-clipboard-source.docx',async ({list,read,cycle})=>{
  const [a,b,c]=await list('body');
  const mark={kind:'word.insertBookmark',name:'Cedar',startParagraphId:a.id,startOffset:0,endParagraphId:b.id,endOffset:b.length};
  const locate=async name=>(await list('bookmarks',{limit:1})).find(m=>m.name===name);
  await cycle(mark,async changed=>assert.equal(!!await locate(mark.name),changed));
  const {id}=await locate(mark.name);
  await cycle(batch({kind:'word.moveParagraphs',paragraphIds:[a.id,b.id],targetParagraphId:c.id,position:'after'},
    {kind:'word.renameBookmark',bookmarkId:id,name:'NewCedar'}),async changed=>{
      const item=(await read('bookmarks',{id})).item;
      assert.equal(item.name,changed?'NewCedar':'Cedar');
      const order=(await list('body')).slice(0,3).map(b=>b.id);
      assert.deepEqual(order,changed?[c.id,a.id,b.id]:[a.id,b.id,c.id]);
      assert.deepEqual([item.startParagraphId,item.startOffset,item.endParagraphId,item.endOffset],[a.id,0,b.id,b.length]);
      for(const p of [a,b]) assert.equal((await read('paragraph',{id:p.id})).text.length,p.length);
    });
});
scenario('RQ-17-reference inspect dependencies after rename and removal','51',async ({list,read,cycle})=>{
  const book=(await list('bookmarks',{limit:1}))[0];
  const field=(await list('fields')).find(f=>f.instruction.includes(book.name));
  await cycle({kind:'word.renameBookmark',bookmarkId:book.id,name:'NewGauge'},async changed=>{
    const name=changed?'NewGauge':book.name;
    const item=(await read('bookmarks',{id:book.id})).item;
    assert.equal(item.name,name);
    const detail=await read('fields',{id:field.id});
    assert.ok(detail.field.instruction.includes('PAGEREF '+name));
    assert.ok(detail.dependencies.sources.some(s=>s.key===name.toLowerCase()));
    const p=await read('paragraph',{id:field.paragraphId});
    assert.ok(p.runs.some(r=>r.href==='#'+name));
  });
  await cycle({kind:'word.deleteBookmark',bookmarkId:book.id},async changed=>{
    assert.equal((await list('bookmarks')).some(b=>b.id===book.id),!changed);
    const detail=await read('fields',{id:field.id});
    assert.ok(detail.field.instruction.includes('PAGEREF NewGauge'));
    assert.equal(detail.dependencies.problem,changed?'field-bookmark-missing':undefined);
  });
});

scenario('RQ-20 accepted revision and independent original, markup and final projections','26',async ({read,list,cycle})=>{
  const revisions=await list('revisions',{limit:3});
  const [a,b,c]=revisions;
  assert.deepEqual([a.type,b.type,c.type],['insert','delete','insert']);
  const paragraph=async reviewMode=>read('paragraph',{id:a.paragraphId,reviewMode});
  await cycle({kind:'word.resolveRevision',revisionId:a.id,resolution:'accept'},async changed=>{
    const pending=await list('revisions',{limit:3});
    assert.deepEqual(pending.map(r=>r.id),revisions.slice(Number(changed)).map(r=>r.id));
    const markup=await paragraph('markup'), original=await paragraph('original'), final=await paragraph('final');
    await assert.rejects(read('paragraph',{id:a.paragraphId,reviewMode:'original',nodeRef:final.nodeRef}),/nodeRef/u);
    assert.equal(original.text.includes(a.text),changed);
    assert.ok(original.text.includes(b.text)&&!original.text.includes(c.text));
    assert.ok(final.text.includes(a.text)&&!final.text.includes(b.text)&&final.text.includes(c.text));
    assert.ok([a,b,c].every(r=>markup.text.includes(r.text)));
    for(const r of [b,c]){
      const {item}=await read('revisions',{id:r.id});
      assert.equal(item.logicalId,r.logicalId);
      const addressed=item.locations.filter(l=>l.paragraphId===a.paragraphId);
      assert.equal(addressed.map(l=>markup.text.slice(l.startOffset,l.endOffset)).join(''),r.text);
    }
    assert.deepEqual(await list('revisions',{limit:3}),pending);
  });
});

scenario('RQ-22 theme scripts, declaration and embedded fonts remain distinct','14',async ({read,list,cycle,resource,original})=>{
  const source=unzipSync(original);
  const fonts=await list('fonts',{limit:5});
  const embedded=fonts.find(f=>f.name==='Echo Ink Fixture Metric');
  const para=(await list('body',{limit:50})).find(b=>b.length>8);
  const requested='Test Unsupported Face 1216';
  await cycle({kind:'word.setRunFormat',paragraphId:para.id,startOffset:0,endOffset:3,format:{fontFamily:requested}},
    async changed=>{
      const current=await list('fonts',{limit:5});
      assert.deepEqual(current,fonts);
      assert.equal(current.some(f=>f.name===requested),false);
      const {themeFonts}=await read('fonts');
      assert.equal(themeFonts.major.latin,'Calibri');
      assert.equal(themeFonts.minor.scripts.Hans,'宋体');
      const {item}=await read('fonts',{id:embedded.id});
      assert.equal(item.embeddings.length,4);
      assert.equal(embedded.embeddingCount,item.embeddings.length);
      const assets=await list('resources');
      for (const font of item.embeddings) {
        const asset=assets.find(f=>f.id===font.resourceId);
        assert.ok(asset);
        const bytes=Buffer.from(source[font.partPath]);
        assert.equal(hash(bytes),font.sha256);
        const key=Buffer.from(font.fontKey.replace(/[{}-]/gu,''),'hex').reverse();
        for(let i=0;i<32;i++) bytes[i]^=key[i%16];
        assert.equal(hash(await resource(asset)),hash(bytes));
      }
      const paragraph=await read('paragraph',{id:para.id});
      assert.equal(paragraph.runs[0].fontFamily===requested,changed);
    });
});

scenario('RQ-23 distinguish relationship-only and formatting-only changes','86',async ({read,list,cycle})=>{
  const id=(await list('body'))[0].id;
  const first='https://example.org/one', last='https://example.org/two';
  await cycle({kind:'word.setParagraph',paragraphId:id,runs:[{text:'Link',href:first},{text:' plain'}]},
    async changed=>assert.equal((await read('paragraph',{id})).text,changed?'Link plain':''));
  const compare=async (previous,changed,kind)=>{
    const current=await read('digest');
    assert.equal(current.algorithm,'SHA-256');
    assert.equal(current.text,previous.text);
    assert.equal(current.structure,previous.structure);
    assert.equal(current.formatting===previous.formatting,!changed);
    assert.equal(current.relationships===previous.relationships,!changed||kind==='format');
    assert.equal(current.semantic===previous.semantic,!changed);
  };
  const before=await read('digest');
  await cycle({kind:'word.setHyperlinkTarget',paragraphId:id,offset:0,expectedHref:first,href:last},
    changed=>compare(before,changed,'relationship'));
  const rel=await read('digest');
  await cycle({kind:'word.setRunFormat',paragraphId:id,startOffset:5,endOffset:10,format:{bold:true}},
    changed=>compare(rel,changed,'format'));
});

scenario('RQ-24-25 replacement and invalidation of an AST-bound layout and backward range','22',
  async ({read,pages,list,cycle,status,publish})=>{
    const [a,b]=await list('body',{limit:12}), [section]=await list('overview');
    const textA=(await read('paragraph',{id:a.id})).text;
    const textB=(await read('paragraph',{id:b.id})).text;
    const selection={start:{paragraphId:a.id,offset:3},end:{paragraphId:b.id,offset:5},backward:true};
    let serial=0, previous;
    await cycle({kind:'word.setSectionLayout',sectionId:section.id,pageWidth:760},async (changed,phase)=>{
      const revision=(await status()).revision;
      const actual=(await read('section',{id:section.id})).section;
      assert.equal(actual.pageLayout.width,changed?760:612);
      const empty=async ()=>{
        for (const scope of ['page','selection']) await assert.rejects(read(scope),/纸面布局/u);
      };
      await empty();
      const paper={label:'i',sectionId:section.id,width:actual.pageLayout.width*4/3,height:1056,storyType:'default',
        spans:[{paragraphId:a.id,start:0,text:'untrusted'},{paragraphId:b.id,start:0,end:10}]};
      const report={environment:'node-fixture/geometry',serial:++serial,selection,pages:[paper,
        {label:'ii',sectionId:section.id,spans:[{paragraphId:b.id,start:10}]}]};
      if (phase==='live') await assert.rejects(publish(report,previous),/版本已过期/u);
      previous=revision;
      await publish(report);
      const page=await read('page',{page:1,limit:1});
      assert.equal(page.layoutSerial,serial);
      assert.equal(page.physical,1);
      assert.equal(page.pageCount,2);
      assert.equal(page.paper.width,paper.width);
      assert.equal(page.items[0].text,textA);
      assert.equal(page.sectionId,section.id);
      const continuation=await read('page',{page:1,limit:1,cursor:page.nextCursor});
      assert.equal(continuation.items[0].text,textB.slice(0,10));
      const second=await read('page',{page:2});
      assert.equal(second.items[0].text,textB.slice(10));
      assert.equal(second.layoutId,page.layoutId);
      await assert.rejects(read('page',{page:3}),/页码超出/u);
      const selected=await pages('selection',{limit:1});
      assert.equal(selected.length,2);
      for (const p of selected) {
        assert.equal(p.layoutId,page.layoutId);
        assert.equal(p.layoutSerial,serial);
        assert.equal(p.backward,true);
        assert.deepEqual(p.start,selection.start);
        assert.deepEqual(p.end,selection.end);
      }
      assert.deepEqual(selected.map(p=>p.items[0].text),[textA.slice(3),textB.slice(0,5)]);
      await publish({...report,serial:++serial,pages:[paper],selection:undefined});
      const replacement=await read('page',{page:1});
      assert.equal(replacement.pageCount,1);
      assert.notEqual(replacement.layoutId,page.layoutId);
      await assert.rejects(read('page',{page:2}),/页码超出/u);
      await assert.rejects(read('page',{page:1,cursor:page.nextCursor}),/续读/u);
      await assert.rejects(read('selection'),/没有可读取的选区/u);
      await publish({...report,serial:++serial,pages:[]});
      await publish(report);
      await empty();
    });
  });

scenario('RQ-18-26 floating drawing follows the logical anchor before notes and linked table headers','29-gate',
  async ({list,read,cycle})=>{
    const [a,b]=await list('body'), href='https://example.org/check';
    const command=batch({kind:'word.setParagraph',paragraphId:a.id,runs:[{text:'核对信号',href}]},
      {kind:'word.insertImage',paragraphId:b.id,offset:0,width:40,height:40,...picture()});
    const verify=async (present,floating)=>{
      const order=await list('readingOrder',{limit:7});
      const entries=role=>order.filter(item=>item.role===role);
      assert.equal(entries('heading').length,2);
      assert.equal(entries('columnheader').length,5);
      const [table]=entries('table'), rows=await list('table',{id:table.id});
      const cell=entries('cell').find(c=>c.row===3 && c.column===2);
      assert.deepEqual(cell.headerIds,[rows[0].cells[1].id,rows[1].cells[1].id]);
      const notes=entries('noteref');
      assert.deepEqual(notes.map(n=>n.noteId),['7','18','41']);
      for(const ref of notes){
        const next=order[order.indexOf(ref)+1];
        assert.equal(next.storyId,ref.story);
        assert.equal(next.backlink.paragraphId,ref.paragraphId);
      }
      assert.equal(entries('link').length,Number(present));
      assert.equal(entries('image').length,Number(present));
      if(present){
        const [link]=entries('link'), [image]=entries('image');
        assert.equal(link.href,href);
        assert.equal(link.paragraphId,a.id);
        assert.equal(image.paragraphId,b.id);
        assert.ok(order.indexOf(link)<order.indexOf(image)&&order.indexOf(image)<order.indexOf(notes[0]));
        const picture=(await read('drawings',{id:image.drawingId})).item;
        assert.equal(picture.placement,floating?'floating':'inline');
        assert.equal(picture.paragraphId,b.id);
        assert.equal(picture.resourceId,'word/media/route.png');
        assert.ok((await list('package',{dependencies:true})).some(d=>d.path===picture.resourceId));
      }
    };
    await cycle(command,changed=>verify(changed,false));
    const [image]=await list('drawings');
    await cycle({kind:'word.setImageProperties',drawingId:image.id,placement:'floating',horizontalOffset:100,verticalOffset:140},
      changed=>verify(true,changed));
  });

scenario('RQ-10-invalid preserve malformed sibling source and a 12-point cache with only eight samples','45',
  async ({list,read,cycle})=>{
    const [{id}]=await list('charts');
    const verify=async changed=>{
      const [edited,broken]=await list('charts',{id,limit:1});
      assert.deepEqual(edited.values,changed?[42,47,52]:[42,39,52]);
      assert.equal(broken.valueFormula,'#REF!');
      assert.equal(broken.valueCount,12);
      assert.equal(broken.values.length,8);
      assert.deepEqual(broken.values,[35,35,35,103,104,105,106,107]);
      const chart=(await read('drawings',{id})).item.chart;
      assert.deepEqual(chart.plots[0].series[1].values.slice(8),[108,109,110,111]);
      assert.equal(chart.plots[0].series[1].valueFormula,'#REF!');
    };
    await cycle({kind:'word.updateChart',drawingId:id,embeddedSeries:{plotIndex:0,seriesIndex:0,values:[42,47,52]}},verify);
  },{part:'word/charts/inspection-pressure.xml',change(xml){
    const more=Array.from({length:9},(_,i)=>'<c:pt idx="'+(i+3)+'"><c:v>'+(i+103)+'</c:v></c:pt>').join('');
    return xml.replace(/<c:ser><c:idx val="1"\/>[\s\S]*?<\/c:ser>/u,series=>series
      .replace("'Review Data'!$C$2:$C$4",'#REF!').replace('<c:ptCount val="3"/><c:pt idx="0"><c:v>35',
        '<c:ptCount val="12"/><c:pt idx="0"><c:v>35').replace('</c:numCache>',more+'</c:numCache>'));
  }});
scenario('RQ-11-repeated preserve duplicate display labels under content and control locks','06',
  async ({list,read,cycle,write,status})=>{
    const drop=(await list('controls',{limit:1})).find(c=>c.type==='dropdown');
    const [body]=await list('body');
    await cycle(text(body.id,'锁定列表复核'),async changed=>{
      const {control}=await read('controls',{id:drop.id});
      assert.equal(control.title,'状态');
      assert.equal(control.tag,'fixture-702');
      assert.equal(control.text,'待检查');
      assert.equal(control.lock,'both');
      const choices=await list('controls',{id:drop.id,limit:1});
      assert.deepEqual(choices.map(c=>[c.displayText,c.value]),[['待检查','待检查'],['已复核','复核A'],['已复核','复核B']]);
      const before=await status();
      await assert.rejects(write({kind:'word.updateContentControl',contentControlId:drop.id,value:'复核B'}),/锁定|locked/u);
      assert.deepEqual(await status(),before);
      assert.equal((await read('paragraph',{id:body.id})).text,changed?'锁定列表复核':body.preview);
    });
  },{part:'word/document.xml',change:xml=>xml.replace('<w:dropDownList>','<w:lock w:val="sdtContentLocked"/><w:dropDownList>')
    .replace('w:value="已复核"','w:value="复核A"').replace('w:displayText="需跟进" w:value="需跟进"','w:displayText="已复核" w:value="复核B"')});

scenario('RQ-18-group retain nested group identity and keep MC fallback inactive','75-gantry',
  async ({list,read,cycle,original})=>{
    assert.match(Buffer.from(unzipSync(original)['word/document.xml']).toString(),/original-group-preview/u);
    const [{id}]=await list('drawings',{limit:1});
    const source=(await read('drawings',{id})).item;
    const hierarchy=items=>items.map(i=>[i.kind,i.items?hierarchy(i.items):[]]);
    const initial=hierarchy(source.group.items);
    assert.equal(initial[0][1][1][0],'group');
    await cycle({kind:'word.setImageProperties',drawingId:id,placement:'floating',horizontalOffset:100,verticalOffset:110,rotation:90},
      async changed=>{
        const current=await list('drawings',{limit:1});
        assert.deepEqual(current.map(d=>d.id),[id]);
        assert.equal(current[0].placement,changed?'floating':'inline');
        const {item}=await read('drawings',{id});
        assert.equal(item.paragraphId,source.paragraphId);
        assert.deepEqual(hierarchy(item.group.items),initial);
        if(changed) assert.deepEqual([item.horizontalOffset,item.verticalOffset,item.group.items[0].rotation],[100,110,90]);
      });
  });

scenario('AS-08-10 denied cross-workspace reads and exact selection lifetime across restart','20',
  async ({read,invoke,list,status,cycle,saved,dispatch,path,publish})=>{
    const {id}=await status();
    const outside=path+'-other';
    mkdirSync(outside);
    const other=(await tree.dispatch('workspace.add',{path:outside,name:'Separated'})).id;
    const first=(await list('body'))[0];
    const table=(await list('body')).find(t=>t.type==='table');
    const nested=(await list('table',{id:table.id})).flatMap(r=>r.cells).flatMap(c=>c.nestedTableIds)[0];
    const cell=(await list('table',{id:nested}))[0].cells[0];
    const range={format:'docx',start:{paragraphId:first.id,offset:0},end:{paragraphId:first.id,offset:2}};
    const verifyReference=async (reference,scope=workspace)=>(await dispatch('reference.validate',{workspace:scope,references:[reference]}))[0];
    const before=await status();
    const make=anchor=>({kind:'document',documentId:id,revision:before.revision,anchor});
    const selected=await verifyReference(make(range));
    const inTable=await verifyReference(make({format:'docx',tableId:nested,nodes:[cell.id]}));
    assert.ok(selected.selectionVersion&&inTable.selectionVersion);
    const oldChild=await read('cell',{id:cell.id});
    const marker='本机草稿标记';
    await publish({environment:'stale/synthetic',serial:1,pages:[{label:'1',
      spans:[{paragraphId:first.id,start:0,end:3,text:'不得读取页面文字'}]}]});
    assert.equal((await read('page',{page:1})).items[0].text,first.preview.slice(0,3));
    await cycle(text(first.id,marker),async(changed,phase)=>{
      const current=await status();
      const expected=changed?marker:first.preview;
      const visible=(await invoke('document_read',{}));
      assert.deepEqual(visible.source,{kind:'session',id:current.id,revision:current.revision});
      assert.equal(visible.content.word.blocks[0].text,expected);
      assert.equal((await read('paragraph',{id:first.id})).text,expected);
      assert.equal((await list('search',{query:marker})).length,Number(changed));
      assert.equal((await saved('paragraph',{id:first.id})).text,phase==='reopen'?marker:first.preview);
      const locate=await read('cell',{id:cell.id});
      assert.equal(locate.tableId,nested);
      assert.deepEqual(locate.items,oldChild.items);
      if (phase==='before' || phase==='undo') {
        assert.equal((await verifyReference(selected)).selectionVersion,selected.selectionVersion);
      } else if (phase!=='reopen') {
        for(const item of [selected,inTable]) await assert.rejects(verifyReference(item),/选区已失效/u);
      }
      if(phase!=='before') await assert.rejects(read('cell',{id:cell.id,nodeRef:oldChild.nodeRef}),/nodeRef/u);
      if (phase==='live') {
        await assert.rejects(read('page',{page:1}),/纸面布局/u);
        const unauthorized=word=>dispatch('tool.invoke',{workspace:other,name:'document_read',input:{id,word}});
        for (const word of [undefined,{scope:'search',query:marker},{scope:'cell',id:cell.id}])
          await assert.rejects(unauthorized(word),/工作区|会话|访问|授权|范围|权限/u);
        await assert.rejects(verifyReference(selected,other),/工作区|会话|访问|授权|范围|权限/u);
        const fresh=await verifyReference({...make(range),revision:current.revision});
        await tree.close();
        tree=new RunningTree(join(root,'runtime'));
        const restored=await status();
        assert.equal(restored.dirty,true);
        assert.equal(restored.cursor,current.cursor);
        assert.equal((await read('paragraph',{id:first.id})).text,marker);
        await assert.rejects(read('page',{page:1}),/纸面布局/u);
        assert.equal((await verifyReference(fresh)).selectionVersion,fresh.selectionVersion);
        await assert.rejects(verifyReference(selected),/选区已失效/u);
        const child=await read('cell',{id:cell.id});
        assert.equal(child.tableId,nested);
        assert.deepEqual(child.items,locate.items);
      }
    });
  });

scenario('RQ-03-mixed preserve control owners, images and imported content across body pages','39',
  async ({list,read,cycle,preview})=>{
    const rows=await list('body',{limit:1});
    const ids=rows.map(b=>b.id);
    assert.ok(ids.every(Boolean));
    assert.equal(new Set(ids).size,ids.length);
    assert.ok(rows.some(b=>b.type==='image'));
    assert.ok(rows.some(b=>b.type==='alt-chunk'));
    const controls=await list('controls');
    const target=controls.find(c=>c.title==='Release decision');
    const choices=await list('controls',{id:target.id,limit:1});
    const option=choices.find(c=>c.value!==target.selectedValue);
    await cycle({kind:'word.updateContentControl',contentControlId:target.id,value:option.value},async changed=>{
      const blocks=await list('body',{limit:1});
      assert.deepEqual(blocks.map(b=>b.id),ids);
      const model=(await preview()).blocks;
      assert.deepEqual(blocks.map(b=>[b.type,b.id]),model.map(b=>[b.type,b.id??b.drawingId]));
      const owners=blocks.filter(b=>b.parentContentControlId);
      assert.equal(owners.length,2);
      for (const b of owners) {
        assert.ok(controls.some(c=>c.id===b.parentContentControlId));
        assert.equal((await read('paragraph',{id:b.id})).parentContentControlId,b.parentContentControlId);
      }
      const paragraph=await read('paragraph',{id:target.paragraphId});
      assert.ok(paragraph.text.includes(changed?option.displayText:target.text));
    });
  });

scenario('RQ-19-empty empty radical degree remains a present slot after a denominator edit','33',
  async ({read,list,cycle})=>{
    const [first]=await list('equations');
    const detail=async ()=>(await read('equations',{id:first.id})).item;
    const a=await detail(), fraction=a.ast.children[0];
    const [num,den]=fraction.children;
    const degree=num.children[0].children.find(n=>n.name==='deg');
    assert.deepEqual(degree.children,[]);
    const expected=den.children[0].children[0].children[0].text;
    await cycle({kind:'word.editMathSlot',paragraphId:first.paragraphId,ordinal:a.ordinal,
      path:[0,1,0,0],expected,text:'rate+2'},async changed=>{
        const item=await detail();
        const [current,denominator]=item.ast.children[0].children;
        assert.deepEqual(current,num);
        assert.equal(denominator.children[0].children[0].children[0].text,changed?'rate+2':expected);
        assert.equal(item.text,changed?a.text.replace(expected,'rate+2'):a.text);
      });
  },{part:'word/document.xml',change:xml=>xml.replace('<m:deg><m:r><m:t>9</m:t></m:r></m:deg>','<m:deg/>')});
