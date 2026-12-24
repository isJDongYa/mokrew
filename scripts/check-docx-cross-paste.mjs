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
import { installed, buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { docxClipboardFragment } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/clipboardFragment.js');
const { wordPasteCommands, rememberWordFragment, captureWordCopy, wordCopyHistory, clearWordCopies } = await installed('growth.document.docx/dist/ui/word-clipboard.js');

const root=join(resolve(process.argv[2] ?? process.env.MOKREW_TEST1_DIR),'__echoink_document_fixtures__','docx');
const out=resolve(process.argv[3] ?? 'dist/test-results/docx-cross-paste');
mkdirSync(out,{recursive:true});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const name='docx-04-multilingual-formatting.docx', media='docx-72-berth-route.png';
const file=f=>readFileSync(join(root,f));
const bytes=file(name),png=file(media),existing=file('docx-87-fallback-certificate.png');
const report={build:buildId(),docx:hash(bytes),png:hash(png),existing:hash(existing),results:[]};
assert.ok(report.docx.startsWith('629a721c6698'));
const copy=(n,data)=>{ const p=join(out,n); writeFileSync(p,data); return readFileSync(p); };
const session=(data=copy(name,bytes))=>open(name,data);
const paragraphs=s=>s.ast().word.blocks.filter(b=>b.type==='paragraph');
const batch=commands=>({kind:'document.batch',commands});
const textStyle='TransferLabel', bodyStyle='TransferHeading';
function prepare(source) {
  const s=session(), [a,b]=paragraphs(s);
  const levels=Array.from({length:9},(_,i)=>({format:i?'decimal':source?'upperRoman':'lowerLetter',
    pattern:i?'%1.%2':source?'(%1)':'%1.',start:i?1:source?3:5,indent:(i+1)*24,hanging:18,restart:i,suffix:'space'}));
  const label=source?'Imported':'Destination';
  s.apply(batch([
    {kind:'word.createStyle',styleId:textStyle,name:'Transfer Label',styleType:'character',
      runFormat:{bold:source,color:source?'A12534':'17509D',fontSize:13,complexScriptFontSize:null}},
    {kind:'word.createStyle',styleId:bodyStyle,name:'Transfer Heading',styleType:'paragraph',
      paragraphFormat:{alignment:source?'center':'right',spaceAfter:source?17:6}},
    ...[a,b].map((p,i)=>({kind:'word.editTextSelection',paragraphId:p.id,startOffset:0,endOffset:p.text.length,styleMode:'source',
      runs:[{text:label+(i?' B':' A'),styleId:textStyle,format:{complexScriptFontSize:i?14:16}},
        {text:i?' Tail':' Link',href:i?'#Carry':'https://example.org/'+label}]})),
    ...[a,b].map(p=>({kind:'word.setParagraphFormat',paragraphId:p.id,paragraphFormat:{styleId:bodyStyle}})),
    {kind:'word.editList',action:'set',scope:'selected',startParagraphId:a.id,endParagraphId:b.id,
      listType:'number',levels,paragraphLevels:[0,1]},
    {kind:'word.insertImage',paragraphId:a.id,offset:3,fileName:'Clipboard image 1.png',mimeType:'image/png',base64:(source?png:existing).toString('base64'),width:23,height:24},
    {kind:'word.insertBookmark',name:'Carry',startParagraphId:a.id,endParagraphId:b.id,startOffset:1,endOffset:3},
  ]));
  // Force a drawing ID collision too, independent of the allocator seed.
  const pack=unzipSync(s.save()),main='word/document.xml';
  pack[main]=strToU8(strFromU8(pack[main]).replace(/<wp:docPr id="[0-9]+"/u,'<wp:docPr id="997"'));
  const input=copy(source?'source.docx':'destination.docx',zipSync(pack));
  s.close();
  return session(input);
}
const src=prepare(true), dest=prepare(false);
const [a,b]=paragraphs(src), [d,e,target]=paragraphs(dest);
const fragment=docxClipboardFragment(src.ast(),{start:{paragraphId:a.id,offset:0},end:{paragraphId:b.id,offset:b.text.length}},n=>src.readPreviewResource(n).bytes);
assert.equal(fragment.images.length,1);
assert.equal(fragment.marks.length,1);
assert.equal(a.numberingId,d.numberingId);
assert.equal(a.styleId,d.styleId);
assert.notEqual(a.numberingDefinition.format,d.numberingDefinition.format);
const select={paragraphId:target.id,startOffset:0,endOffset:target.text.length};
const command={kind:'word.pasteParagraphs',...select,fragment};
const original=dest.save(), styles=s=>s.ast().word.styleSheet.styles;
const image=p=>p.runs.find(r=>r.image).image;
const sourceImage=image(a);
assert.equal(sourceImage.resourceId,image(d).resourceId);
assert.equal(sourceImage.drawingId,image(d).drawingId);
assert.notEqual(hash(png),hash(existing));
const body=s=>s.ast().word;
report.inputs={source:hash(src.save()),destination:hash(original),style:[a.styleId,a.runs[0].styleId],
  list:[a.numberingId,a.numberingDefinition.format,d.numberingId,d.numberingDefinition.format],samePath:sourceImage.resourceId};
src.close();
function refused(s,label,bad,pattern) {
  const before=s.ast(),bytes=s.serialize(),state=s.state();
  assert.throws(()=>s.apply(bad),pattern);
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
  assert.deepEqual(s.serialize(),bytes);
  (report.refused??=[]).push(label);
}
refused(dest,'stale text',{...command,expectedText:'outdated'},/selection text changed/iu);
refused(dest,'wrong bookmark range',{...command,fragment:{...fragment,marks:[{...fragment.marks[0],finish:2}]}},/bookmark/iu);
refused(dest,'invalid bookmark after text, styles and images',{...command,fragment:{...fragment,marks:[{...fragment.marks[0],name:'Invalid mark'}]}},/bookmark/iu);
refused(dest,'invalid picture',{...command,fragment:{...fragment,images:[{...fragment.images[0],base64:'n/a'}]}},/base64|image|picture|PNG/iu);
const prep=dest.plan(command),draft=prep.ast().word.blocks.find(p=>p.id===target.id);
assert.equal(draft.text,a.text);
assert.equal(paragraphs(dest)[2].text,target.text);
prep.discard();
assert.deepEqual(dest.serialize(),original);
const xml=(archive,path)=>strFromU8(archive[path]);
const issues=async s=>(await s.validateSchema()).issues.map(i=>i.xpath).sort();
const sourceLevel=p=>[p.numberingLevel,p.numberingDefinition.format,p.numberingDefinition.start,
  p.numberingDefinition.levelText,p.numberingDefinition.suffix,p.numberingDefinition.paragraphFormat.leftIndent];
function verify(s,index,count) {
  const ps=paragraphs(s), [first,second]=ps.slice(index,index+2);
  assert.deepEqual(ps.slice(0,2).map(p=>[p.id,p.text,p.styleId,p.numberingId,sourceLevel(p)]),
    [d,e].map(p=>[p.id,p.text,p.styleId,p.numberingId,sourceLevel(p)]));
  assert.equal(new Set(ps.map(p=>p.id)).size,ps.length);
  assert.deepEqual([first.text,second.text],[a.text,b.text]);
  assert.equal(first.numberingId,second.numberingId);
  assert.notEqual(first.numberingId,d.numberingId);
  assert.deepEqual([first,second].map(sourceLevel),[a,b].map(sourceLevel));
  const abstractId=id=>body(s).numbering.instances.find(n=>n.id===id).abstractId;
  assert.notEqual(abstractId(first.numberingId),abstractId(d.numberingId));
  const label='Transfer Label (2)',heading='Transfer Heading (2)';
  const find=name=>styles(s).find(item=>item.name===name);
  assert.equal(styles(s).filter(item=>item.name.startsWith('Transfer ')).length,4);
  assert.equal(find('Transfer Label').runFormat.color,'#17509D');
  assert.equal(find('Transfer Heading').paragraphFormat.alignment,'right');
  assert.equal(find(heading).paragraphFormat.alignment,'center');
  assert.equal(find(heading).paragraphFormat.spaceAfter,17);
  assert.equal(find(label).runFormat.color,'#A12534');
  assert.equal(find(label).runFormat.complexScriptFontSize,undefined);
  assert.notEqual(find(heading).id,bodyStyle);
  assert.notEqual(find(label).id,textStyle);
  for (const [p,size] of [[first,16],[second,14]]) {
    assert.equal(p.styleId,find(heading).id);
    const runs=p.runs.filter(r=>r.text&&!r.href);
    assert.ok(runs.length);
    assert.ok(runs.every(r=>r.styleId===find(label).id&&r.bold&&r.color==='#A12534'&&r.directFormat?.complexScriptFontSize===size));
  }
  const links=[ps[0],ps[1],first,second].map(p=>p.runs.find(r=>r.href)?.href);
  assert.deepEqual(links,['https://example.org/Destination','#Carry','https://example.org/Imported','#Carry_'+count]);
  const marks=body(s).bookmarks,mark=marks.find(m=>m.name==='Carry_'+count);
  assert.equal(new Set(marks.map(m=>m.id)).size,count+1);
  assert.equal(marks.find(m=>m.name==='Carry').startParagraphId,d.id);
  assert.deepEqual([mark.startParagraphId,mark.startOffset,mark.endParagraphId,mark.endOffset],[first.id,1,second.id,3]);
  const picture=image(first);
  assert.notEqual(picture.resourceId,sourceImage.resourceId);
  assert.notEqual(picture.drawingId,image(ps[0]).drawingId);
  assert.equal(hash(s.readPreviewResource(image(ps[0]).resourceId).bytes),hash(existing));
  assert.equal(hash(s.readPreviewResource(picture.resourceId).bytes),hash(png));
  assert.deepEqual([picture.width,picture.height],[23,24]);
  const drawings=ps.flatMap(p=>p.runs.filter(r=>r.image).map(r=>r.image.drawingId));
  assert.equal(drawings.length,count+1);
  assert.equal(new Set(drawings).size,drawings.length);
  const archive=unzipSync(s.serialize()),rels=xml(archive,'word/_rels/document.xml.rels');
  const ids=Array.from(rels.matchAll(/<Relationship\s[^>]*Id="([^"]+)"/gu),m=>m[1]);
  assert.equal(new Set(ids).size,ids.length);
  const refs=Array.from(xml(archive,'word/document.xml').matchAll(/\br:(?:id|embed)="([^"]+)"/gu),m=>m[1]);
  assert.ok(refs.every(id=>ids.includes(id)));
  for(const path of ['word/styles.xml','word/stylesWithEffects.xml']){
    const source=xml(archive,path);
    for(const name of [label,heading])assert.equal(source.split('w:val="'+name+'"').length-1,1);
    const text=source.split('w:styleId="'+find(label).id+'"')[1].split('</w:style>')[0];
    assert.doesNotMatch(text,/<w:szCs\b/u);
  }
  return {paragraphs:[first.id,second.id],styles:[find(heading).id,find(label).id],directSizes:[16,14],
    list:[first.numberingId,abstractId(first.numberingId)],levels:[sourceLevel(first),sourceLevel(second)],
    links,mark,picture:picture.resourceId,drawings};
}
async function persist(s,label,op,index,count){
  const input=s.serialize(),prior=await issues(s),before=s.ast();
  const receipt=s.apply(op),after=s.ast();
  assert.equal(receipt.changed,true);
  assert.deepEqual(receipt.positionChanges.map(item=>item.kind),['text','split']);
  const checked=verify(s,index,count);
  assert.ok(s.undo());
  assert.equal(s.ast(),before);
  assert.deepEqual(s.serialize(),input);
  assert.ok(s.redo());
  assert.equal(s.ast(),after);
  assert.deepEqual(verify(s,index,count),checked);
  const saved=s.save(),x=unzipSync(input),y=unzipSync(saved);
  const changed=Array.from(new Set([...Object.keys(x),...Object.keys(y)])).filter(k=>!x[k]||!y[k]||hash(x[k])!==hash(y[k])).sort();
  assert.deepEqual([...receipt.changedParts].sort(),changed);
  const wanted=['word/document.xml','word/numbering.xml'];
  const relationships='word/_rels/document.xml.rels';
  if(count===1) wanted.push(relationships,checked.picture,'word/styles.xml','word/stylesWithEffects.xml');
  else {
    // A subsequent paste keeps each drawing ID distinct while reusing the
    // identical resource and its existing relationship in this same part.
    assert.equal(hash(x[checked.picture]),hash(png));
    assert.deepEqual(y[checked.picture],x[checked.picture]);
    assert.deepEqual(y[relationships],x[relationships]);
    assert.deepEqual(Object.keys(y).filter(part=>part.startsWith('word/media/')&&hash(y[part])===hash(png)),[checked.picture]);
    const pictures=paragraphs(s).flatMap(p=>p.runs.flatMap(r=>r.image?.resourceId===checked.picture?[r.image]:[]));
    assert.equal(pictures.length,count);
    assert.equal(new Set(pictures.map(item=>item.drawingId)).size,count);
  }
  assert.deepEqual(changed,wanted.sort());
  s.close();
  const cold=session(copy(label+'.docx',saved)),schema=await issues(cold);
  assert.deepEqual(verify(cold,index,count),checked);
  assert.deepEqual(cold.save(),saved);
  assert.deepEqual(schema,prior);
  report.results.push({label,input:hash(input),output:hash(saved),changed,prior,schema,checked,undo:true,redo:true,reopen:true});
  console.log(label,'OK');
  return cold;
}
const first=await persist(dest,'native',command,2,1);
const next=paragraphs(first)[4];
const second=await persist(first,'reuse-style',{...command,paragraphId:next.id,endOffset:next.text.length},4,2);
second.close();
const paper=session(original);
const html=rememberWordFragment('<p>fallback</p>',async()=>fragment);
const commands=await wordPasteCommands({html,plain:'fallback'},'source',select,styles(paper),false,['Carry']);
const pasted=await persist(paper,'clipboard',batch(commands),2,1);
pasted.close();
// Explicit history selection can still access the old rich fragment.
const copied={plain:'fallback',html};
captureWordCopy('local',copied)();
const newer={plain:'newer',html:rememberWordFragment('<p>newer</p>')};
captureWordCopy('local',newer)();
captureWordCopy('other',{plain:'independent'})();
captureWordCopy('local',{plain:'failed write'});
assert.deepEqual(wordCopyHistory('local'),[newer,copied]);
const historical=session(original);
const restore=await wordPasteCommands(wordCopyHistory('local')[1],'source',select,styles(historical),false,['Carry']);
const oldCopy=await persist(historical,'older-clipboard-item',batch(restore),2,1);
oldCopy.close();
for(let i=0;i<14;i++)captureWordCopy('local',{plain:String(i)})();
assert.deepEqual(wordCopyHistory('local').map(item=>item.plain),Array.from({length:12},(_,i)=>String(13-i)));
captureWordCopy('local',{plain:'x'.repeat(8_000_001)})();
assert.equal(wordCopyHistory('local')[0].plain,'13');
captureWordCopy('other',{plain:'independent'})();
clearWordCopies('local');
assert.equal(wordCopyHistory('local').length,0);
assert.equal(wordCopyHistory('other')[0].plain,'independent');
clearWordCopies('other');
report.history={limit:12,olderFragment:true,failedWriteIgnored:true,otherWorkspaceUnaffected:true,oversizeIgnored:true};
// Partial endpoints retain the surrounding paragraphs' local properties.
// Test unsupported source formatting, and the explicit use-destination mode.
for(const styleMode of ['source','destination']) {
  const local=session(original), old=local.ast(), partial=structuredClone(fragment);
  for(const p of partial.paragraphs) for (const run of p.runs) {
    if (styleMode==='source') {
      delete run.named;
      run.format={color:'invalid color',fontSize:-5};
    }
  }
  partial.images=[]; partial.marks=[];
  const startOffset=1,endOffset=target.text.length-1;
  const result=local.apply({...command,styleMode,fragment:partial,startOffset,endOffset});
  const changed=local.ast();
  const check=s=>{
    const [head,tail]=paragraphs(s).slice(2,4);
    assert.deepEqual([head.text,tail.text],[target.text[0]+a.text,b.text+target.text.at(-1)]);
    assert.deepEqual([head.styleId,tail.styleId],[target.styleId,target.styleId]);
    assert.deepEqual([head.numberingId,tail.numberingId],[target.numberingId,target.numberingId]);
    assert.equal(styles(s).filter(item=>item.name.startsWith('Transfer ')).length,2);
    assert.ok(!head.runs.some(r=>r.color==='#A12534'||r.fontSize===-5));
    return [head.text,tail.text];
  };
  const text=check(local);
  assert.ok(local.undo()); assert.equal(local.ast(),old); assert.deepEqual(local.serialize(),original);
  assert.ok(local.redo()); assert.equal(local.ast(),changed); check(local);
  const data=local.save();
  local.close();
  const cold=session(copy('partial-'+styleMode+'.docx',data));
  check(cold); assert.deepEqual(cold.save(),data);
  cold.close();
  (report.partial??=[]).push({styleMode,text,parts:result.changedParts,undo:true,redo:true,reopen:true,saved:hash(data)});
  console.log('partial-'+styleMode,'OK');
}
assert.equal(report.build,buildId());
assert.equal(report.docx,hash(file(name)));
assert.equal(report.png,hash(file(media)));
assert.equal(report.existing,hash(file('docx-87-fallback-certificate.png')));
writeFileSync(join(out,'cross-paste.json'),JSON.stringify(report,null,2)+'\n');
