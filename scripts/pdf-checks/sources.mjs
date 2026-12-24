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
import { textSample, ocrSampleName } from './support/ocr-sample.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { read, parse, setup, save, sample, sha } from './support/runtime.mjs';
const mixed='pdf-core-mokrew-k024-text-sources-20261214-c191.pdf';

test('PDF-K-024/161 style, language, hidden content and source geometry are independent',()=>{
  const ast=parse(sample(mixed));
  const all=read(ast,{scope:'text-sources',glyphDetails:true,editHints:true});
  const group=sourceType=>read(ast,{scope:'text-sources',sourceType,editHints:true}).items;
  const runs=group('native');
  assert.deepEqual(runs.map(r=>[r.text,r.fontName,r.fontSize,r.style.color,r.language]),[
    ['CANAL','Courier',12,[0,0,0],'en'],['42','Helvetica-Bold',16,[0,0,1],'en'],['rue','Courier',10,[.6,0,0],'fr-FR']]);
  for(const r of runs) {
    const [hit]=read(ast,{scope:'text',rect:r.rect,order:'drawing',glyphDetails:true}).items;
    assert.deepEqual(hit.editTarget,r.editTarget);
    assert.equal(hit.language,r.language);
    assert.equal(hit.clusters.map(c=>c.text).join(''),r.text);
    assert.deepEqual(hit.transform,r.transform);
    assert.equal(r.editing.actions[0].edit.operation,'replaceText');
  }
  assert.equal(group('invisible')[0].text,'INVISIBLE');
  const outline=group('outline'),candidate=group('outline-candidate');
  assert.equal(outline.length,1);
  assert.equal(candidate.length,1);
  assert.deepEqual(outline[0].rect,[15,120,47,140]);
  assert.equal(outline[0].language,'en-US');
  assert.equal(outline[0].text,'HI');
  assert.equal(candidate[0].text,undefined);
  assert.equal(candidate[0].textKnown,false);
  assert.deepEqual(candidate[0].rect,[15,80,47,100]);
  assert.deepEqual(group('image')[0].userRect,[15,20,105,54]);
  assert.equal(all.items.length,7);
  for(const r of all.items.filter(x=>x.sourceType!=='native')) {
    assert.ok(r.readOnly && !r.editTarget);
    assert.deepEqual(r.editing.actions,[]);
    assert.ok(r.editing.alternatives.length && r.editing.alternatives.every(a=>a.changesNativeText===false));
  }
  const fig=read(parse(sample('pdf-61-native-tagged-copy-and-reading-order.pdf')),{scope:'text',sourceType:'vector-label'});
  assert.equal(fig.items[0].text,'Vector witness');
  assert.equal(fig.items[0].language,'en');
  assert.throws(()=>read(ast,{scope:'text',sourceType:'image'}),/来源/u);
  save('sources',{mixed,all,fig});
});

test('PDF-K-024/130/161 document_read separates alternatives, failed replacements leave bytes and history unchanged',()=>setup(async ctx=>{
  const proof=[];
  for (const [file,page,reason] of [
    [mixed,1,'outline'],[mixed,1,'unlabelled-vector'],['pdf-05-image-only-ocr.pdf',1,'image'],
    ['pdf-68-passive-media-and-print-annotations.pdf',1,'shared-stream'],
    ['pdf-60-native-cid-vertical-and-cff-fonts.pdf',1,'unmapped'],
    ['pdf-40-native-text-clipping-and-type3-atlas.pdf',2,'type3'],
    [ocrSampleName,2,'ocr'],
  ]) {
    const source=textSample(file);
    const {id,path}=await ctx.open(file,source);
    const initial=await ctx.send('document.status',{id});
    const projected=await ctx.query(id,'text-sources',{page,editHints:true});
    const result=projected.items.find(x=>x.reason===reason);
    assert.ok(result?.readOnly && !result.editTarget,file+' '+reason);
    assert.deepEqual(result.editing.actions,[]);
    assert.equal(result.editing.reason,reason);
    const note=result.editing.alternatives.find(x=>x.kind==='annotation');
    assert.equal(note.output,'pdf-annotation');
    assert.equal(note.changesNativeText,false);
    const nodeId=result.nodeId??result.astSelection?.nodeId??result.vectorAlternative?.nodeId;
    assert.ok(nodeId);
    const target={documentId:projected.documentId,revision:projected.revision,nodeId,textOperandIndex:result.astSelection?.textOperandIndex??0};
    const edit={operation:'replaceText',pageNumber:page,target,text:'MISSING-CHARACTER-🚀'};
    const failure=await ctx.tool('document_edit',{id,revision:initial.revision,edit}).then(()=>undefined,e=>e.message);
    assert.ok(failure,file+' '+reason+' replacement unexpectedly accepted');
    assert.deepEqual(await ctx.send('document.status',{id}),initial);
    assert.equal(sha(readFileSync(path)),sha(source));
    const record={file,page,reason,nodeId,failure,alternatives:result.editing.alternatives};
    if(reason==='image') {
      const recognition=result.editing.alternatives.find(x=>x.kind==='recognition');
      assert.equal(recognition.output,'unconfirmed-candidates');
      const preview=await ctx.send('document.preview',{id,...recognition.preview,languages:['en-US']});
      const suggestions=await ctx.query(id,'ocr-candidates',{page});
      assert.equal(suggestions.stage,'unconfirmed');
      assert.equal(suggestions.candidateId,preview.content.candidateId);
      assert.ok(suggestions.total>0);
      assert.equal(suggestions.nativeEditable,false);
      assert.equal((await ctx.query(id,'text',{page})).items.length,0);
      assert.deepEqual(await ctx.send('document.status',{id}),initial);
      record.stage=suggestions.stage;
      record.total=suggestions.total;
    }
    if(reason==='outline'){
      const text='Keep HI outlines';
      await ctx.tool('document_edit',{id,revision:initial.revision,edit:{...note.edit,text}});
      const check=async(doc,expected)=>{
        const marked=await ctx.query(doc,'text-sources',{page,sourceType:'outline'});
        assert.equal(marked.items[0].text,'HI');
        assert.ok(!marked.items[0].editTarget);
        const annotations=await ctx.query(doc,'annotations',{page});
        assert.equal(JSON.stringify(annotations.items).includes(text),expected);
        assert.equal((await ctx.query(doc,'search',{query:text})).items.length,0);
      };
      await check(id,true);
      for(const direction of ['undo','redo']){
        await ctx.send('document.command',{id,direction});
        await check(id,direction==='redo');
      }
      await ctx.send('document.save',{id});
      await ctx.send('document.discard',{id});
      const reopened=await ctx.send('document.open',{path,editor:true});
      await check(reopened.id,true);
      record.annotatedCopy=sha(readFileSync(path));
      await ctx.send('document.discard',{id:reopened.id});
    } else await ctx.send('document.discard',{id});
    proof.push(record);
  }
  save('alternatives',proof);
}));
