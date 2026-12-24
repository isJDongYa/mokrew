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
import { documentTestProject } from '../document-test-project.mjs';
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'paragraph-closure');
// Run on a built tree and the test1 root. Exercise the two public edit
// callers on independent source copies and inspect the persisted XML as well.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import {createHash} from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { mapWordPoint } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/textPositions.js');
const docs={
  D011:'docx-04-multilingual-formatting.docx',D012:'docx-05-tracked-changes-comments.docx',
  D013:'docx-06-content-controls.docx',D023:'docx-12-footnotes-across-pages.docx',
  D070:'docx-46-cedar-well-clipboard-source.docx',D141:'docx-95-strict-invalid-lexicals.docx',
};
const fixtures=checkFiles.fixtures;
const src=key=>readFileSync(join(fixtures,docs[key]));
const sha=x=>createHash('sha256').update(x).digest('hex');
const main='word/document.xml';
const results={tree:buildId(),
  sources:Object.fromEntries(Object.entries(docs).map(([key,name])=>[key,{name,sha256:sha(src(key))}])),edits:[],rejections:[]};
const suite = documentTestProject(checkFiles.output, 'Paragraph closure', () => {
  for(const [key,item] of Object.entries(results.sources))assert.equal(sha(src(key)),item.sha256);
  writeFileSync(join(checkFiles.output,'paragraphs.json'),JSON.stringify(results,null,2)+'\n');
});
const run=(text,props='')=>'<w:r>'+(props?'<w:rPr>'+props+'</w:rPr>':'')+'<w:t>'+text+'</w:t></w:r>';
const p=body=>'<w:p>'+body+'</w:p>';
const mark='<w:bookmarkStart w:id="344" w:name="Spot"/>';
const end='<w:bookmarkEnd w:id="344"/>';
const link=content=>'<w:hyperlink w:anchor="Spot" w:tooltip="Gate">'+content+'</w:hyperlink>';
const cell=p(run('Cell'));
const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1600"/></w:tblGrid><w:tr><w:tc>'+cell+'</w:tc></w:tr></w:tbl>';
const number='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const section='<w:sectPr><w:pgSz w:w="12600" w:h="15780"/></w:sectPr>';
const variant=(key,mutate)=>{
  const parts=unzipSync(src(key));
  const xml=Buffer.from(parts[main]).toString(),changed=mutate(xml);
  assert.notEqual(xml,changed);
  parts[main]=Buffer.from(changed);
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
};
const prepend=(key,extra)=>variant(key,xml=>xml.replace('<w:body>','<w:body>'+extra));
const move=(id,startOffset,endOffset,targetOffset,targetParagraphId=id)=>({kind:'word.moveText',
  startParagraphId:id,endParagraphId:id,targetParagraphId,startOffset,endOffset,targetOffset});
const next='word:para:11226777';
const split=(id,startOffset,endOffset=startOffset)=>({kind:'word.splitAtSelection',paragraphId:id,startOffset,endOffset,newParagraphId:next});
const joinAt=(id,other)=>({kind:'word.joinParagraphs',paragraphId:id,nextParagraphId:other});
const runs=text=>[{text}];
const changes=(before,after)=>{
  const a=unzipSync(before),b=unzipSync(after);
  return [...new Set([...Object.keys(a),...Object.keys(b)])].filter(path=>!a[path]||!b[path]||sha(a[path])!==sha(b[path])).sort();
};
const spot=(w,text)=>{
  const b=w.bookmarks.find(b=>b.name==='Spot');
  assert.ok(b);
  assert.equal(b.startParagraphId,b.endParagraphId);
  assert.equal(w.blocks.find(a=>a.id===b.startParagraphId).text.slice(b.startOffset,b.endOffset),text);
  return [b.startOffset,b.endOffset];
};
const textOf=w=>w.blocks.map(b=>b.text??b.type);
const missing='word:para:1FFFABCD';
const canonical=x=>JSON.parse(JSON.stringify(x));
function fingerprint(word){
  const blocks=list=>list.map(b=>b.type==='table'
    ? [b.id,b.rows.map(r=>r.cells.map(c=>blocks(c.blocks)))]
    : [b.id,b.text,b.styleId,b.numberingId,b.runs?.map(r=>[r.text,r.href,r.bold,r.italic])]);
  const markers=items=>items.map(a=>[a.id,a.startParagraphId,a.startOffset,a.endParagraphId,a.endOffset,a.referenceParagraphId]);
  return sha(JSON.stringify([blocks(word.blocks),markers(word.bookmarks),markers(word.comments)]));
}
async function cycle(key,doc,bytes,scenario){
  for(const actor of ['editor','agent']){
    const path=join(suite.path,key+'-'+actor+'.docx');
    writeFileSync(path,bytes);
    const call=suite.call;
    const {id}=await call('open',{path,editor:true});
    let openInEditor=true;
    try{
      const status=()=>call('status',{id});
      const native=()=>suite.session('docx',id);
      await call('mode',{id,edit:true});
      const initial=await status(),original=native().ast();
      const views=[];
      const preview=async()=>{
        const data=await call('preview',{id});
        assert.equal(data.document.revision,(await status()).revision);
        return data.content.word;
      };
      const invoke=(name,input)=>suite.tool(id,name,input);
      const read=async(scope='body',target)=>{
        const data=await invoke('document_read',{word:{scope,...(scope==='body'?{limit:100}:{}),...(target?{id:target}:{})}});
        assert.deepEqual(data.source,{kind:'session',id,revision:(await status()).revision});
        return data.content.word;
      };
      const checkViews=async()=>{
        const w=await preview();
        const body=await read();
        const current=native().ast().word;
        views.push({revision:(await status()).revision,projection:fingerprint(current)});
        assert.deepEqual(textOf(current),textOf(w));
        for(const [i,row] of body.items.entries()){
          const b=w.blocks[i];
          assert.equal(row.id,b.id);
          if(row.type==='paragraph')assert.equal(row.preview,b.text.length>160?b.text.slice(0,160)+'…':b.text);
        }
        assert.equal(body.items.length,w.blocks.length);
        return actor==='editor'?w.blocks:body.items;
      };
      const ids=await checkViews();
      const edit=(command,revision=initial.revision)=>actor==='agent'
        ? invoke('document_edit',{command,revision}) : call('command',{id,command,revision});
      const reject=async(command,pattern)=>{
        const before=await status(),ast=native().ast();
        let message;
        await assert.rejects(edit(command),error=>{
          message=error.message;
          assert.match(message,pattern);return true;
        });
        assert.strictEqual(native().ast(),ast);
        assert.deepEqual(await status(),before);
        assert.equal(sha(readFileSync(path)),sha(bytes));
        results.rejections.push({key,doc,actor,kind:command.kind,message});
      };
      const plan=await scenario({ids,original:original.word,read,reject});
      if(!plan)continue;
      const {command,verify}=plan;
      const receipt=await edit(command);
      const updated=await status();
      assert.equal(updated.revision,initial.revision+1);
      assert.equal(updated.cursor,initial.cursor+1);
      assert.equal(updated.dirty,true);
      assert.equal(receipt.change.origin,actor);
      assert.equal(receipt.change.baseRevision,initial.revision);
      const changed=native().ast();
      assert.notStrictEqual(changed,original);
      const check=async()=>{
        await checkViews();
        const detail=verify(native().ast().word,receipt.change);
        const target=detail.target;
        if(detail.table){
          const table=await read('table',detail.table);
          const cell=table.items[0].cells[0];
          assert.equal(cell.id,detail.cell);
          assert.deepEqual(cell.paragraphIds,detail.paragraphs);
          assert.equal((await read('paragraph',next)).text,'ll');
        }
        if(target){
          const query=await read('paragraph',target);
          assert.equal(query.text,changed.word.blocks.find(b=>b.id===target).text);
        }
        assert.equal(sha(readFileSync(path)),sha(bytes));
        return canonical(detail);
      };
      const detail=await check();
      await reject(command,/版本|revision|过期/iu);
      const undo=await call('command',{id,direction:'undo',revision:updated.revision});
      assert.strictEqual(native().ast(),original);
      assert.equal(undo.dirty,false);
      assert.equal(sha(native().serialize()),sha(bytes));
      await checkViews();
      const redo=await call('command',{id,direction:'redo',revision:undo.revision});
      assert.strictEqual(native().ast(),changed);
      assert.deepEqual(await check(),detail);
      if(key==='WC-009'){
        assert.equal(undo.change.selection.backward,true);
        assert.equal(undo.change.selection.start.offset,8);
        assert.equal(undo.change.selection.end.offset,10);
        assert.equal(redo.change.selection.start.paragraphId,next);
        assert.equal(redo.change.selection.start.offset,0);
      }
      const saved=await call('save',{id,revision:redo.revision});
      const disk=readFileSync(path);
      assert.equal(saved.version,sha(disk));
      assert.equal(saved.dirty,false);
      const parts=changes(bytes,disk);
      assert.deepEqual([...receipt.change.changedParts].sort(),parts);
      assert.deepEqual(parts,[main]);
      const xml=Buffer.from(unzipSync(disk)[main]).toString();
      plan.xml?.(xml);
      await call('discard',{id});
      openInEditor=false;
      const cold=open(docs[doc],readFileSync(path));
      try{
        assert.deepEqual(verify(cold.ast().word,receipt.change),detail);
        assert.deepEqual(views.map(v=>v.revision),[initial.revision,updated.revision,undo.revision,redo.revision]);
        assert.equal(views[0].projection,views[2].projection);
        assert.equal(views[1].projection,views[3].projection);
        assert.notEqual(views[0].projection,views[1].projection);
        const reopened=fingerprint(cold.ast().word);
        assert.equal(reopened,views[3].projection);
        assert.equal(sha(cold.serialize()),sha(disk));
        assert.deepEqual(textOf(cold.ast().word),textOf(changed.word));
        results.edits.push({key,doc,actor,kind:command.kind,source:sha(bytes),saved:sha(disk),
          command,views,reopened,revisions:[initial.revision,updated.revision,undo.revision,redo.revision,saved.revision],parts,detail});
      }finally{cold.close()}
    }finally{
      if(openInEditor)await call('discard',{id});
    }
  }
}

test('WC-001 grapheme replacement across bold and linked runs',()=>cycle('WC-001','D141',
  prepend('D141',p(run('甲ÁB','<w:b/>')+link(run('LINK','<w:i/>'))+run('尾'))+p(mark+run('Point')+end)),
  async({ids,reject})=>{
    const paragraphId=ids[0].id;
    const command={kind:'word.editTextSelection',paragraphId,startOffset:1,endOffset:6,text:'É𠮷',expectedText:'ÁBLI'};
    await reject(move(paragraphId,2,4,8),/grapheme/u);
    await reject(move(paragraphId,4,8,2),/grapheme/u);
    await reject({...command,startOffset:2,expectedText:'́BLI'},/grapheme/u);
    await reject({...command,paragraphId:missing},/not found/u);
    return {command,verify(w,c){
      const a=w.blocks[0];
      assert.equal(a.text,'甲É𠮷NK尾');
      assert.equal(a.runs[0].bold,true);
      const linked=a.runs.filter(r=>r.href);
      assert.deepEqual(linked.map(r=>[r.text,r.href,r.italic]),[['NK','#Spot',true]]);
      assert.equal(a.runs.at(-1).text,'尾');
      assert.equal(a.runs.at(-1).href,undefined);
      assert.equal(c.selection.start.offset,5);
      const moved=mapWordPoint({paragraphId,offset:6},c.positionChanges);
      assert.equal(moved.offset,5);
      return {target:paragraphId,caret:moved.offset,link:linked[0].href,bold:true};
    }};
  }));

test('WC-002 drag a complete bookmark to a downstream pre-deletion offset',()=>cycle('WC-002','D011',
  prepend('D011',p(run('abc')+mark+run('LED','<w:b/>')+end+run('defg'))+p(link(run('See')))),
  async({ids,reject})=>{
    const id=ids[0].id,command=move(id,3,6,9);
    await reject(move(id,3,6,4),/overlap/u);
    await reject(move(id,3,5,9),/bookmark/u);
    await reject({...command,targetParagraphId:missing},/not found/u);
    return {command,verify(w){
      assert.equal(w.blocks[0].text,'abcdefLEDg');
      assert.equal(w.blocks[0].runs.find(r=>r.text==='LED').bold,true);
      const positions=spot(w,'LED');
      assert.deepEqual(positions,[6,9]);
      assert.equal(w.blocks[1].runs[0].href,'#Spot');
      return {target:id,positions,bold:true};
    }};
  }));

for (const [from,to,drop,result] of [[1,3,6,'cdeabf'],[5,7,2,'aefbcd'],[2,4,6,'adebcf'],[3,5,1,'cdabef']]) {
  const ref='<w:fldSimple w:instr=" REF Spot ">'+run('abcdef')+'</w:fldSimple>';
  test('WC-002 keep a containing bookmark fixed when moving from '+from,()=>cycle('WC-002-within-'+from,'D011',
    prepend('D011',p(run('X')+mark+run('abcdef')+end+run('Z'))+p(link(run('See'))+ref)),
    async({ids,original,reject})=>{
      const id=ids[0].id,bookmark=original.bookmarks.find(b=>b.name==='Spot');
      assert.equal(bookmark.id,'344');
      assert.deepEqual(spot(original,'abcdef'),[1,7]);
      if(to<7)await reject(move(id,from,to,7),/bookmark/u);
      await reject(move(id,from,to,8),/bookmark/u);
      await reject(move(id,from,to,0),/bookmark/u);
      await reject(move(id,from,to,1,ids[1].id),/bookmark/u);
      await reject(move(id,0,2,5),/bookmark/u);
      return {command:move(id,from,to,drop),verify(w){
        assert.equal(w.blocks[0].text,'X'+result+'Z');
        assert.deepEqual(spot(w,result),[1,7]);
        assert.deepEqual(w.bookmarks,original.bookmarks);
        assert.equal(w.blocks[1].runs[0].href,'#Spot');
        return {target:id,bookmark:bookmark.id,extent:result};
      },xml:x=>{
        assert.ok(x.includes(mark)&&x.includes(end));
        assert.ok(x.includes('w:instr=" REF Spot "'));
      }};
    }));
}

test('WC-002 drop at position zero of an isolated bookmark',()=>cycle('WC-002-origin','D011',
  prepend('D011',p(mark.replace('Spot','_GoBack')+run('abcdef')+end+run('Z'))),
  async({ids,original,reject})=>{
    const id=ids[0].id,bookmark=original.bookmarks.find(b=>b.id==='344');
    assert.equal(bookmark.name,'_GoBack');
    assert.deepEqual([bookmark.startOffset,bookmark.endOffset],[0,6]);
    await reject(move(id,1,3,6),/bookmark/u);
    return {command:move(id,1,3,0),verify(w){
      assert.equal(w.blocks[0].text,'bcadefZ');
      assert.deepEqual(w.bookmarks,original.bookmarks);
      return {target:id,bookmark:bookmark.id};
    }};
  }));

test('WC-002 refuse drops onto an ambiguous bookmark start',async()=>{
  const second='<w:bookmarkStart w:id="345" w:name="Other"/>';
  const close='<w:bookmarkEnd w:id="345"/>';
  const content=mark+run('abcdef')+end;
  for (const [key,body] of [
    ['coincident',run('X')+second+content+close],
    ['nested',second+run('X')+content+close],
    ['adjacent',second+run('X')+close+content],
    ['collapsed',run('X')+second+close+content],
    ['crossing',second+run('X')+mark+run('a')+close+run('bcdef')+end],
  ]) {
    await cycle('WC-002-edge-'+key,'D011',prepend('D011',p(body)),async({ids,reject})=>{
      await reject(move(ids[0].id,3,5,1),/bookmark/u);
    });
  }
});

test('WC-002 move a comment and inner bookmark within two enclosing bookmarks',()=>cycle('WC-002-nested','D012',
  variant('D012',x=>x.replace('<w:commentRangeStart w:id="0"/>',mark+'<w:bookmarkStart w:id="345" w:name="Outer"/><w:commentRangeStart w:id="0"/>')
    .replace(run('周五下午'),run('周')+'<w:bookmarkStart w:id="346" w:name="Day"/>'+run('五下')+'<w:bookmarkEnd w:id="346"/>'+run('午'))
    .replace(' 完成，运维组会复核当前记录。</w:t></w:r>',' 完成，运维组会复核当前记录。</w:t></w:r><w:bookmarkEnd w:id="345"/>'+end)),
  async({ids,original,reject})=>{
    const id=ids[3].id,body=original.blocks[3].text;
    await reject(move(id,8,10,14),/comment/u);
    return {command:move(id,7,11,14),verify(w){
      const expected=body.slice(0,7)+body.slice(11,14)+'周五下午'+body.slice(14);
      assert.equal(w.blocks[3].text,expected);
      for(const name of ['Spot','Outer']){
        const b=w.bookmarks.find(b=>b.name===name);
        assert.deepEqual(b,original.bookmarks.find(b=>b.name===name));
        assert.deepEqual([b.startOffset,b.endOffset],[7,body.length]);
      }
      const inner=w.bookmarks.find(b=>b.name==='Day');
      assert.deepEqual([inner.id,inner.startOffset,inner.endOffset],['346',11,13]);
      const [note]=w.comments;
      assert.equal(w.comments.length,1);
      assert.deepEqual([note.id,note.startOffset,note.endOffset,note.referenceOffset],[original.comments[0].id,10,14,14]);
      return {target:id,range:[10,14],inner:[11,13]};
    }};
  }));

test('WC-002 reject ambiguous, nonlocal, protected and tracked bookmark moves',async()=>{
  const content=mark+run('abcdef')+end;
  const cases=[
    ['duplicate-name',p(content)+p('<w:bookmarkStart w:id="345" w:name="sPOT"/>'+run('Other')+'<w:bookmarkEnd w:id="345"/>')],
    ['duplicate-id',p(content)+p(mark.replace('Spot','Other')+run('Other')+end)],
    ['extra-end',p(content)+p(end+run('Other'))],
    ['spanning',p(mark+run('abcdef'))+p(run('Other')+end)],
    ['column',p(content.replace('/>',' w:colFirst="0" w:colLast="1"/>'))],
    ['displaced',p(content.replace('/>',' w:displacedByCustomXml="prev"/>'))],
    ['simple-field',p(content+'<w:fldSimple w:instr=" REF Spot ">'+run('cache')+'</w:fldSimple>'),/field/u],
    ['complex-field',p(content+'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF Spot </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'),/field/u],
    ['permission',p('<w:permStart w:id="11" w:edGrp="everyone"/>'+content+'<w:permEnd w:id="11"/>'),/protected/u],
    ['revision',p(content+'<w:ins w:id="510" w:author="QA" w:date="2026-11-25T08:00:00Z">'+run('X')+'</w:ins>'),/revision/u],
    ['tracking',p(content)]
  ];
  for(const [key,fragment,reason] of cases){
    let bytes=prepend('D011',fragment);
    if(key==='tracking'){
      const parts=unzipSync(bytes),settings='word/settings.xml';
      parts[settings]=Buffer.from(Buffer.from(parts[settings]).toString().replace('</w:settings>','<w:trackRevisions/></w:settings>'));
      bytes=Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
    }
    await cycle('WC-002-refuse-'+key,'D011',bytes,async({ids,original,reject})=>{
      if(key==='tracking')assert.equal(original.trackChanges,true);
      await reject(move(ids[0].id,0,2,5),reason??/bookmark/u);
    });
  }
});

const two=ids=>({kind:'word.setParagraphs',paragraphs:ids.slice(0,2).map(({id},i)=>({paragraphId:id,runs:runs('Changed '+i)}))});
test('WC-004 set two paragraphs as a unit',()=>cycle('WC-004','D011',src('D011'),async({ids,reject})=>{
  const command=two(ids);
  await reject({...command,paragraphs:[command.paragraphs[0],{paragraphId:missing,runs:runs('bad')}]},/not found/u);
  return {command,verify(w){
    assert.deepEqual(textOf(w).slice(0,3),['Changed 0','Changed 1','字体与下划线']);
    return {target:ids[1].id,first:ids[0].id,style:w.blocks[0].styleId};
  }};
}));
test('WC-004 an editable first paragraph and protected second reject together',async()=>{
  const s=open(docs.D011,src('D011'));
  const p=s.ast().word.blocks[0];
  const point=offset=>({paragraphId:p.id,offset});
  s.apply({kind:'word.setEditableRange',range:{start:point(0),end:point(p.text.length)}});
  s.apply({kind:'word.setDocumentProtection',protection:{edit:'readOnly',enforcement:true,formatting:false}});
  const bytes=s.save();s.close();
  await cycle('WC-004-locked','D011',bytes,async({ids,reject,original})=>{
    assert.equal(original.editableRanges[0].start.paragraphId,ids[0].id);
    assert.equal(original.editableRanges[0].end.paragraphId,ids[0].id);
    assert.ok(original.settings.documentProtection.enforcement);
    await reject(two(ids),/只读保护/u);
  });
});

test('WC-006 delete a final bookmarked paragraph without leaving an end marker',()=>cycle('WC-006','D011',
  variant('D011',xml=>xml.replace('<w:sectPr',p(mark+run('Last')+end)+'<w:sectPr')),
  async({ids,reject,original})=>{
    const last=original.blocks.at(-1);
    assert.equal(ids.at(-1).id,last.id);
    assert.equal(last.text,'Last');
    const command={kind:'word.deleteParagraph',paragraphId:last.id};
    await reject({...command,paragraphId:missing},/not found/u);
    return {command,verify(w){
      const tail=w.blocks.at(-1);
      assert.equal(tail.id,original.blocks.at(-2).id);
      assert.equal(tail.text,original.blocks.at(-2).text);
      assert.equal(w.bookmarks.length,0);
      return {target:tail.id,count:w.blocks.length};
    },xml:x=>assert.doesNotMatch(x,/w:bookmark(?:Start|End)/u)};
  }));
test('WC-006 reject deleting one edge of a bookmark or the only cell paragraph',()=>cycle('WC-006-limits','D011',
  prepend('D011',p(mark+run('First'))+p(run('Second')+end)+table),async({ids,reject,original})=>{
    for(const {id} of ids.slice(0,2))await reject({kind:'word.deleteParagraph',paragraphId:id},/orphan/u);
    await reject({kind:'word.moveParagraphs',paragraphIds:[ids[0].id],targetParagraphId:ids[3].id,position:'after'},/bookmark/u);
    const cell=original.blocks[2].rows[0].cells[0].blocks[0];
    await reject({kind:'word.deleteParagraph',paragraphId:cell.id},/cell must retain/u);
  }));

test('WC-007 merged style, list ID and the surviving paragraph section',()=>cycle('WC-007','D011',
  prepend('D011',p('<w:pPr><w:pStyle w:val="ListNumber"/>'+number+'</w:pPr>'+run('One'))+
    p('<w:pPr><w:pStyle w:val="Heading1"/>'+section+'</w:pPr>'+run('Two','<w:i/>'))),
  async({ids,original,reject})=>{
    const command={kind:'word.mergeParagraph',firstParagraphId:ids[0].id,secondParagraphId:ids[1].id,runs:runs('OneTwo')};
    await reject({...command,firstParagraphId:ids[1].id,secondParagraphId:ids[2].id},/same section/u);
    await reject({...command,secondParagraphId:ids[2].id},/adjacent/u);
    assert.notEqual(original.blocks[0].styleId,original.blocks[1].styleId);
    return {command,verify(w){
      const a=w.blocks[0];
      assert.equal(a.text,'OneTwo');
      assert.equal(a.id,ids[0].id);
      assert.equal(a.styleId,original.blocks[0].styleId);
      assert.equal(a.numberingId,'1');
      assert.equal(a.runs.at(-1).italic,true);
      assert.equal(w.blocks[1].id,ids[2].id);
      assert.equal(w.sections.length,2);
      assert.equal(w.sections[0].endBlockIndex,1);
      return {target:a.id,style:a.styleId,numbering:a.numberingId,sectionEnd:1};
    },xml:x=>{
      assert.equal(x.match(/<w:sectPr\b/gu)?.length,2);
      assert.equal(x.match(/<w:numPr\b/gu)?.length,1);
    }};
  }));

test('WC-008 preserve both halves of a hyperlink and its surrounding bookmark',()=>cycle('WC-008','D011',
  prepend('D011',p(run('LEFT')+mark+link(run('LINK','<w:i/>'))+end+run('END'))),
  async({ids,reject})=>{
    const command={kind:'word.splitParagraph',paragraphId:ids[0].id,beforeRuns:runs('LEFTLI'),afterRuns:runs('NKEND')};
    await reject({...command,paragraphId:missing},/not found/u);
    return {command,verify(w){
      const [a,b]=w.blocks;
      assert.deepEqual([a.text,b.text],['LEFTLI','NKEND']);
      const links=[a,b].map(p=>p.runs.find(r=>r.href));
      assert.deepEqual(links.map(r=>[r.text,r.italic,r.href]),[['LI',true,'#Spot'],['NK',true,'#Spot']]);
      const [bookmark]=w.bookmarks;
      assert.deepEqual([bookmark.startParagraphId,bookmark.startOffset,bookmark.endParagraphId,bookmark.endOffset],[a.id,4,b.id,2]);
      return {target:b.id,first:a.id,links:links.map(r=>r.text),start:4,end:2};
    },xml:x=>assert.equal(x.match(/w:tooltip="Gate"/gu)?.length,2)};
  }));

test('WC-009 split a backwards selection inside the anchored comment',()=>cycle('WC-009','D012',src('D012'),
  async({ids,reject,original})=>{
    const id=ids[3].id,command=split(id,10,8),text=original.blocks[3].text;
    await reject({...command,newParagraphId:ids[0].id},/exist|duplicate/u);
    return {command,verify(w,c){
      assert.deepEqual(textOf(w).slice(3,5),[text.slice(0,8),text.slice(10)]);
      assert.equal(w.blocks[4].id,next);
      assert.equal(c.selection.start.paragraphId,next);
      assert.equal(c.selection.start.offset,0);
      const [a]=w.comments;
      assert.equal(a.id,original.comments[0].id);
      assert.deepEqual([a.startParagraphId,a.startOffset,a.endParagraphId,a.endOffset,a.referenceParagraphId],[id,7,next,1,next]);
      assert.equal(w.revisions.length,original.revisions.length);
      return {target:next,anchor:[7,1],selection:c.selection};
    }};
  }));

const getCell=block=>block.rows[0].cells[0];
test('WC-011 move two referenced paragraphs across a table without changing their identity',()=>cycle('WC-011','D070',
  variant('D070',xml=>xml.replace('<w:p w14:paraId="00004621">',s=>s+mark)
    .replace('</w:r></w:p><w:p><w:r><w:t>The incoming labels','</w:r>'+end+'</w:p>'+table+'<w:p>'+link(run('See'))+'<w:r><w:t>The incoming labels')),
  async({ids,reject,original,read})=>{
    const [a,b,t,d]=ids.map(r=>r.id);
    const cell0=getCell(original.blocks[2]);
    const cellId=(await read('table',t)).items[0].cells[0].paragraphIds[0];
    assert.equal(cell0.blocks[0].id,cellId);
    const command={kind:'word.moveParagraphs',paragraphIds:[a,b],targetParagraphId:d,position:'after'};
    await reject({...command,targetParagraphId:a},/source range/u);
    await reject({...command,targetParagraphId:cellId},/block container/u);
    await reject({...command,position:'around'},/before or after/u);
    await reject({...command,paragraphIds:[a,d],targetParagraphId:b},/contiguous/u);
    return {command,verify(w){
      const [tab,ref,first,second]=w.blocks;
      assert.deepEqual(w.blocks.map(b=>b.id),[t,d,a,b]);
      assert.equal(getCell(tab).blocks[0].id,cellId);
      assert.equal(getCell(tab).blocks[0].text,'Cell');
      assert.equal(first.text,original.blocks[0].text);
      assert.equal(first.styleId,original.blocks[0].styleId);
      assert.equal(second.text,original.blocks[1].text);
      assert.equal(ref.runs[0].href,'#Spot');
      assert.deepEqual(spot(w,second.text),[0,second.text.length]);
      assert.equal(w.bookmarks[0].startParagraphId,b);
      return {target:b,order:[t,d,a,b],bookmark:[0,second.text.length],cellId};
    },xml:x=>assert.equal(x.match(/w:rStyle w:val="IntakeLabel"/gu)?.length,1)};
  }));

test('ED-04 refuse cross-container drag and merge, allow an in-cell split',()=>cycle('ED-04-cell','D011',
  prepend('D011',p(run('Body'))+table+p(run('Tail'))),async({ids,reject,original,read})=>{
    const [body,tab,tail]=ids.map(b=>b.id);
    const id=(await read('table',tab)).items[0].cells[0].paragraphIds[0];
    const cell=getCell(original.blocks[1]);
    assert.equal(cell.blocks[0].id,id);
    await reject(move(body,0,1,1,id),/block container/u);
    await reject(move(id,0,1,0,body),/block container/u);
    await reject(joinAt(body,id),/same section/u);
    await reject(joinAt(body,tail),/adjacent/u);
    await reject({kind:'word.mergeParagraph',firstParagraphId:body,secondParagraphId:id,runs:runs('BodyCell')},/share a parent/u);
    return {command:split(id,2),verify(w,c){
      const current=getCell(w.blocks[1]);
      assert.equal(w.blocks[0].text,'Body');
      assert.equal(w.blocks[2].text,'Tail');
      assert.equal(w.blocks[1].id,tab);
      assert.equal(current.id,cell.id);
      assert.deepEqual(current.blocks.map(b=>[b.id,b.text]),[[id,'Ce'],[next,'ll']]);
      assert.equal(c.selection.start.paragraphId,next);
      return {table:tab,cell:cell.id,paragraphs:[id,next],caret:c.selection.start.offset};
    }};
  }));

test('ED-04 preserve unresolved revisions and comment anchors during a neighboring split',()=>cycle('ED-04-review','D012',
  src('D012'),async({ids,reject,original})=>{
    const [, , {id:before},{id:review},{id:rev}]=ids;
    await reject(move(review,7,10,14),/comment/u);
    await reject({kind:'word.deleteParagraph',paragraphId:review},/comment/u);
    await reject(move(rev,0,2,5),/revision/iu);
    await reject(split(rev,6),/revision/iu);
    await reject({kind:'word.deleteParagraph',paragraphId:rev},/revision/iu);
    await reject({kind:'word.splitParagraph',paragraphId:review,beforeRuns:runs('A'),afterRuns:runs('B')},/comment/u);
    await reject({kind:'word.mergeParagraph',firstParagraphId:before,secondParagraphId:review,runs:runs('replaced')},/comment/u);
    await reject({kind:'word.mergeParagraph',firstParagraphId:review,secondParagraphId:rev,runs:runs('changed')},/revision/iu);
    return {command:split(before,2),verify(w){
      const anchors=w=>w.comments.map(a=>[a.id,a.startParagraphId,a.startOffset,a.endParagraphId,a.endOffset,a.referenceParagraphId]);
      assert.deepEqual(anchors(w),anchors(original));
      assert.deepEqual(w.revisions.map(r=>[r.id,r.type]),original.revisions.map(r=>[r.id,r.type]));
      assert.deepEqual(textOf(w).slice(4),textOf(original).slice(3));
      assert.equal(w.blocks[2].text+w.blocks[3].text,original.blocks[2].text);
      return {target:next,comments:w.comments.length,revisions:w.revisions.length};
    }};
  }));

test('ED-04 keep control content, IDs and text intact and reject unsupported structural edits',()=>cycle('ED-04-controls','D013',
  src('D013'),async({ids,reject,original})=>{
    const target=ids[2].id;
    await reject(move(target,1,2,3),/control/u);
    await reject(split(target,7),/objects/u);
    await reject({kind:'word.deleteParagraph',paragraphId:target},/control/u);
    await reject({kind:'word.splitParagraph',paragraphId:target,beforeRuns:runs('A'),afterRuns:runs('B')},/control/u);
    await reject({kind:'word.mergeParagraph',firstParagraphId:ids[1].id,secondParagraphId:target,runs:runs('replaced')},/control/u);
    await reject(joinAt(ids[1].id,target),/objects/u);
    return {command:split(ids[0].id,2),verify(w){
      assert.ok(original.contentControls.length>0);
      assert.deepEqual(w.contentControls.map(a=>[a.contentControlId,a.type,a.text,a.paragraphId]),original.contentControls.map(a=>[a.contentControlId,a.type,a.text,a.paragraphId]));
      assert.deepEqual(textOf(w).slice(2),textOf(original).slice(1));
      assert.equal(w.blocks[0].text+w.blocks[1].text,original.blocks[0].text);
      return {target:next,controls:w.contentControls.length};
    }};
  }));

test('ED-04 retain note references at a legal split and refuse destructive edits',()=>cycle('ED-04-note','D023',
  src('D023'),async({ids,reject,original,read})=>{
    const i=original.blocks.findIndex(b=>b.text?.startsWith('Record anchor for the short footnote'));
    assert.ok(i>=0);
    const id=ids[i].id,source=original.blocks[i];
    const refs=block=>block.runs.flatMap(r=>r.noteReference?[r.noteReference]:[]);
    assert.equal(refs(source).length,1);
    const visible=await read('paragraph',id);
    assert.equal(visible.text,source.text);
    await reject(move(id,0,3,9),/note/u);
    await reject({kind:'word.deleteParagraph',paragraphId:id},/notes/u);
    return {command:split(id,6),verify(w){
      const a=w.blocks[i],b=w.blocks[i+1];
      assert.equal(a.text,source.text.slice(0,6));
      assert.equal(b.text,source.text.slice(6));
      assert.deepEqual(refs(a),[]);
      assert.deepEqual(refs(b),refs(source));
      assert.deepEqual(textOf(w).slice(i+2),textOf(original).slice(i+1));
      return {target:next,note:refs(b)[0]};
    }};
  }));

test('ED-04 carry the link, tooltip and complete bookmark when dragging the linked text',()=>cycle('ED-04-link','D011',
  prepend('D011',p(run('LEFT')+mark+link(run('LINK','<w:i/>'))+end+run('END'))),
  async({ids})=>{
    const id=ids[0].id;
    return {command:move(id,4,8,11),verify(w){
      const a=w.blocks[0];
      assert.equal(a.text,'LEFTENDLINK');
      const linked=a.runs.filter(r=>r.href);
      assert.deepEqual(linked.map(r=>[r.text,r.href,r.italic]),[['LINK','#Spot',true]]);
      assert.deepEqual(spot(w,'LINK'),[7,11]);
      return {target:id,href:linked[0].href,bookmark:[7,11]};
    },xml:x=>assert.equal(x.match(/w:tooltip="Gate"/gu)?.length,1)};
  }));

test('ED-04 merge linked text across both halves of an anchored comment',()=>cycle('ED-04-join','D012',
  variant('D012',xml=>xml.replace('<w:body>','<w:body>'+p(mark+run('Point')+end))
    .replace('<w:t>周五下午</w:t></w:r>', '<w:t>周五</w:t></w:r></w:p><w:p>'+link(run('下午')))),
  async({ids,original})=>{
    const [first,second]=ids.slice(4,6).map(p=>p.id);
    const [initial]=original.comments;
    assert.deepEqual([initial.startParagraphId,initial.endParagraphId],[first,second]);
    return {command:joinAt(first,second),verify(w){
      const [c]=w.comments;
      assert.deepEqual([c.startParagraphId,c.startOffset,c.endParagraphId,c.endOffset,c.referenceParagraphId],[first,7,first,11,first]);
      assert.equal(w.blocks[4].text.slice(7,11),'周五下午');
      assert.deepEqual(w.blocks[4].runs.filter(r=>r.href).map(r=>[r.text,r.href]),[['下午','#Spot']]);
      assert.equal(w.blocks[5].id,original.blocks[6].id);
      return {target:first,comment:[7,11],link:'#Spot'};
    }};
  }));

test('ED-04 move a complete comment and its nested bookmark as one unit',()=>cycle('ED-04-comment-move','D012',
  variant('D012',x=>x.replace(run('周五下午'),run('周')+mark+run('五下')+end+run('午'))),
  async({ids,original,reject})=>{
    const id=ids[3].id;
    assert.deepEqual(spot(original,'五下'),[8,10]);
    await reject(move(id,8,10,0),/comment/u);
    await reject(move(id,7,9,0),/bookmark/u);
    await reject(move(id,0,2,9),/comment/u);
    return {command:move(id,7,11,0),verify(w){
      const text=original.blocks[3].text;
      assert.equal(w.blocks[3].text,'周五下午'+text.slice(0,7)+text.slice(11));
      assert.deepEqual(spot(w,'五下'),[1,3]);
      const [a]=w.comments;
      assert.equal(w.comments.length,1);
      assert.equal(a.id,original.comments[0].id);
      assert.equal(a.text,original.comments[0].text);
      assert.deepEqual([a.startParagraphId,a.startOffset,a.endParagraphId,a.endOffset,a.referenceParagraphId,a.referenceOffset],[id,0,id,4,id,4]);
      return {target:id,anchor:[0,4],bookmark:[1,3],reference:4};
    },xml:x=>{
      for(const name of ['commentRangeStart','commentRangeEnd','commentReference','bookmarkStart','bookmarkEnd'])
        assert.equal(x.split('<w:'+name+' ').length,2);
    }};
  }));

test('ED-04 do not move an annotation without its reference',()=>cycle('ED-04-missing-reference','D012',
  variant('D012',x=>x.replace('<w:commentReference w:id="0"/>','')),
  async({ids,reject})=>{
    await reject(move(ids[3].id,7,11,0),/comment/u);
  }));
