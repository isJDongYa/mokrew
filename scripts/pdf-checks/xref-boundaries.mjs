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
import { installed } from '../document-check.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { out, parse, compile, engine, sha, sample, save, read } from './support/runtime.mjs';

const {applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
const { createPdfIncrementalUpdate:append } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { PdfSyntaxError } = await installed('document/dist/pdf/syntax/pdfSyntaxError.js');
const hybrid=sample('pdf-37-hybrid-reference-and-filter-pipeline.pdf');
const tagged=sample('pdf-08-tagged-incremental.pdf');
const ref=(objectNumber,generationNumber=0)=>({kind:'ref',objectNumber,generationNumber});
const dict=entries=>({kind:'dict',entries});
const write=(file,data)=>{const path=join(out,file);writeFileSync(path,data);return readFileSync(path)};
function replace(bytes,start,end,text) {
  assert.ok(start>=0 && end<=bytes.length && text.length<=end-start);
  const result=Buffer.from(bytes);
  result.write(text.padEnd(end-start),start,'latin1');
  return result;
}
function reportRejection(input,check) {
  let record;
  assert.throws(()=>parse(input),error=>{
    check(error);
    record={input:sha(input),message:error.message,...error};
    return true;
  });
  return record;
}
function withoutRetired(ast) {
  const {RetiredWitness,...entries}=ast.model.catalog.entries;
  assert.deepEqual(RetiredWitness,ref(22));
  assert.equal(ast.model.resolve(RetiredWitness),null);
  return apply(ast,{objects:[{ref:ast.model.trailer.entries.Root,value:dict(entries)}]});
}
function rewrite(ast,tag) {
  // 37 deliberately retains a reference to a freed object. A full rewrite
  // must refuse that dangling target. Drop only the private witness on a
  // new AST, leaving the original as a separate immutable test input.
  assert.throws(()=>compile(ast,{mode:'full'}),/22 0/u);
  const bytes=write(tag+'-full.pdf',compile(withoutRetired(ast),{mode:'full'}));
  const reopened=parse(bytes);
  assert.equal(reopened.model.objectReferences.unresolved.length,0);
  assert.deepEqual(read(reopened,{scope:'text'}).items.map(t=>t.text),['Harbor hybrid final']);
  assert.deepEqual(read(ast,{scope:'text'}).items.map(t=>t.text),['Harbor hybrid final']);
  return {full:sha(bytes),length:bytes.length,sections:reopened.model.xref.sections.map(s=>s.kind)};
}
function extendHybrid(input,ast,tag) {
  const bytes=write(tag+'-next.pdf',compile(apply(ast,{objects:[{ref:ref(27),value:'preservation'}]})));
  assert.deepEqual(bytes.subarray(0,input.length),input);
  const updated=parse(bytes);
  assert.equal(updated.model.resolve(ref(27)),'preservation');
  for (const id of [12,21]) assert.deepEqual(updated.model.resolve(ref(id)),ast.model.resolve(ref(id)));
  return {incremental:sha(bytes),...rewrite(updated,tag)};
}

test('PDF-S02-001 direct lengths bound data even with interior endstream and endobj',()=>{
  const prior=parse(tagged),newRef=ref(prior.model.trailer.entries.Size);
  const probe=Buffer.from('before\nendstream\nendobj\nxref\0%%EOF\rafter\n','latin1');
  const next=apply(prior,{objects:[
    {ref:newRef,value:{kind:'stream',dict:dict({}),data:probe}},
    {ref:prior.model.trailer.entries.Root,value:dict({...prior.model.catalog.entries,StreamProbe:newRef})}
  ]});
  const proof={};
  for (const mode of ['incremental','full']) {
    const bytes=write('bounded-'+mode+'.pdf',compile(next,{mode}));
    if (mode==='incremental') assert.deepEqual(bytes.subarray(0,tagged.length),tagged);
    const ast=parse(bytes),ref=ast.model.catalog.entries.StreamProbe,stream=ast.model.resolve(ref);
    assert.equal(stream.dict.entries.Length,probe.length);
    assert.deepEqual(stream.data,probe);
    const {dataSpan,endstreamSpan}=stream.source;
    assert.deepEqual(bytes.subarray(dataSpan.startOffset,dataSpan.endOffset),probe);
    assert.equal(bytes.toString('latin1',endstreamSpan.startOffset,endstreamSpan.endOffset),'endstream');
    proof[mode]={ref,dataSpan,endstreamSpan,digest:sha(bytes)};
  }
  save('bounded',{source:sha(tagged),payload:probe.toString('hex'),proof});
});

test('PDF-S02-002 length references report the owning stream and the exact fault byte',()=>{
  const direct=parse(hybrid),source=direct.model.objectSources.get('5 0'),length=direct.model.objectSources.get('23 1');
  const indirect=(id,token)=>replace(
    replace(hybrid,source.syntaxSpan.startOffset,source.syntaxSpan.endOffset,'\n<</Length '+id+' R>>'),
    length.valueSpan.startOffset,length.valueSpan.endOffset,token);
  const input=write('length-indirect.pdf',indirect('23 1','54')),active=parse(input);
  const stream=active.model.resolve(ref(5));
  assert.deepEqual(stream.dict.entries.Length,ref(23,1));
  assert.equal(stream.source.declaredLength,54);
  assert.deepEqual(stream.data,direct.model.resolve(ref(5)).data);
  assert.deepEqual(compile(active),input);
  const bytes=write('length-incremental.pdf',compile(apply(active,{objects:[{ref:ref(27),value:'length witness'}]})));
  assert.deepEqual(bytes.subarray(0,input.length),input);
  assert.deepEqual(parse(bytes).model.resolve(ref(5)).data,stream.data);
  const faults=[];
  for (const [id,token,offset] of [
    ['5 0','54',source.offset],['23 1','-1',length.offset],['23 1','999999',input.length],
    ['23 1','45',stream.source.dataSpan.startOffset+45],['23 0','54',stream.source.streamKeywordSpan.startOffset]
  ]) {
    faults.push(reportRejection(indirect(id,token),e=>{
      assert.ok(e instanceof PdfSyntaxError);
      assert.equal(e.offset,offset);
      assert.deepEqual(e.streamObject,{objectNumber:5,generationNumber:0,offset:source.offset});
      assert.deepEqual(e.lengthRef,ref(...id.split(' ').map(Number)));
      if (id==='5 0') {
        assert.equal(e.failure,'stream-length-cycle');
        assert.deepEqual(e.references,['5 0','5 0']);
      }
    }));
  }
  save('length',{source:sha(hybrid),input:sha(input),saved:sha(bytes),stream:stream.source,length,faults,...rewrite(active,'length')});
});

function checkOffsets(bytes) {
  const {model}=parse(bytes),sections=[];
  const marker=/startxref\s+(\d+)\s+%%EOF\s*$/u.exec(bytes.toString('latin1'));
  assert.ok(marker);
  assert.equal(model.xref.sections[0].startOffset,Number(marker[1]));
  for (const section of model.xref.sections) {
    const physical=[];
    for (const item of section.entries.values()) {
      if (item.kind!=='in-use') continue;
      const actual=/^(\d+)\s+(\d+)\s+obj\b/u.exec(bytes.toString('latin1',item.offset,item.offset+64));
      assert.ok(actual);
      assert.equal(Number(actual[1]),item.objectNumber);
      assert.equal(Number(actual[2]),item.generationNumber);
      physical.push([item.objectNumber,item.generationNumber,item.offset]);
    }
    sections.push({offset:section.startOffset,kind:section.kind,physical});
  }
  const free=[];
  for (const [key,entry] of model.xref.entries) if (entry.kind==='free') {
    assert.equal(model.objects.has(key),false);
    free.push(key);
  }
  return {digest:sha(bytes),sections,free};
}

test('PDF-S02-003/006 physical offsets, hybrid resolution within one revision and replacement in the next',()=>{
  const base=parse(hybrid),old=base.model.xref.sections.at(-1),newest=base.model.xref.sections[0];
  const overlap=[12,21].map(id=>id+' 1\n'+String(old.entries.get(id+' 0').offset).padStart(10,'0')+' 00000 n \n').join('');
  const pos=hybrid.indexOf('22 2\n',newest.startOffset);
  assert.ok(pos>newest.startOffset);
  const joined=write('hybrid-overlap.pdf',Buffer.concat([hybrid.subarray(0,pos),Buffer.from(overlap),hybrid.subarray(pos)]));
  const ast=parse(joined),m=ast.model;
  assert.equal(m.xref.sections[0].kind,'table');
  for (const key of ['12 0','21 0']) {
    assert.equal(m.xref.sections[0].entries.get(key).kind,'in-use');
    assert.equal(m.xref.sections[1].entries.get(key).kind,'compressed');
    assert.equal(m.xref.entries.get(key).kind,'compressed');
  }
  assert.equal(m.resolve(ref(12)),'Compressed second');
  assert.equal(m.resolve(ref(21)).entries.BaseFont.value,'Helvetica');
  assert.equal(m.resolve(ref(22)),null);
  const saved=write('hybrid-latest.pdf',compile(apply(ast,{objects:[{ref:ref(12),value:'Latest cross-reference'}]})));
  assert.deepEqual(saved.subarray(0,joined.length),joined);
  const after=parse(saved);
  assert.equal(after.model.resolve(ref(12)),'Latest cross-reference');
  assert.equal(after.model.resolve(ref(21)).entries.BaseFont.value,'Helvetica');
  const full=rewrite(after,'hybrid');
  save('hybrid',{original:checkOffsets(hybrid),overlap:checkOffsets(joined),saved:checkOffsets(saved),
    rewritten:checkOffsets(readFileSync(join(out,'hybrid-full.pdf'))),full,selected:m.objectSources.get('12 0'),
    replaced:after.model.objectSources.get('12 0')});
});

function adjustedStream(widths,index,rows) {
  const source=parse(hybrid).model.objectSources.get('26 0');
  const body=Buffer.concat(rows.flatMap(row=>widths.map((width,i)=>{
    const bytes=Buffer.alloc(width);
    let number=row[i];
    for(let j=width-1;j>=0;j--) {bytes[j]=number&255;number=Math.floor(number/256)}
    if (width) assert.equal(number,0);
    return bytes;
  })));
  const header='26 0 obj\n<</Type/XRef/Size 27/Root 1 0 R/Length '+body.length+
    '/W['+widths.join(' ')+']/Index['+index.join(' ')+']>>\nstream\n';
  return replace(hybrid,source.offset,source.objectSpan.endOffset,header+body.toString('latin1')+'\nendstream\nendobj');
}

test('PDF-S02-004 non-contiguous xref sections, omitted columns and invalid Index',()=>{
  const variants=[
    [[1,6,1],[12,1,21,1,26,1],[[2,25,1],[2,25,0],[1,2113,0]],['12 0','21 0','26 0']],
    [[0,6,2],[5,1,23,1,26,1],[[1,1786,0],[1,1891,1],[1,2113,0]],['5 0','23 1','26 0']],
    [[1,0,2],[0,1],[[0,0,65535]],['0 65535']],
    [[1,7,0],[21,1,26,1],[[2,25,0],[1,2113,0]],['21 0','26 0']]
  ];
  const proof=[];
  for (const [widths,index,rows,expected] of variants) {
    const file='widths-'+widths.join('')+'.pdf';
    const input=write(file,adjustedStream(widths,index,rows)),ast=parse(input);
    const entries=ast.model.xref.sections[1].entries;
    assert.deepEqual([...entries.keys()],expected);
    const values=[...entries.values()].map(e=>e.kind==='in-use'?[1,e.offset,e.generationNumber]
      :e.kind==='compressed'?[2,e.objectStreamNumber,e.objectStreamIndex]
      :[0,e.nextFreeObjectNumber,e.generationNumber]);
    assert.deepEqual(values,rows);
    assert.deepEqual(compile(ast),input);
    proof.push({file,sha:sha(input),widths,index,values,expected,...extendHybrid(input,ast,file.slice(0,-4))});
  }
  const rejected=[];
  for (const index of [[],[12,1,21],[12,1,12,1],[27,1],[12,1,21,'/Bad']]) {
    const bytes=adjustedStream([1,5,2],index,variants[0][2]);
    rejected.push(reportRejection(bytes,error=>{
      assert.ok(error instanceof PdfSyntaxError);
      assert.match(error.message,/Index/u);
      assert.equal(error.offset,2113);
    }));
  }
  save('columns',{source:sha(hybrid),proof,rejected});
});

test('PDF-S02-005 compressed object indices identify their container and exact decoded positions',()=>{
  const a=parse(hybrid),container=a.model.resolve(ref(26));
  const physical=container.source.dataSpan.startOffset;
  const expected=[['21 0',0,11],['12 0',1,66]];
  const originals=expected.map(([key,index,start])=>{
    const source=a.model.objectSources.get(key);
    assert.equal(source.objectStreamNumber,25);
    assert.equal(source.objectStreamIndex,index);
    assert.equal(source.syntaxSpan.startOffset,start);
    const syntax=a.model.inspectObjectSyntax(key.replace(' ',':'));
    assert.equal(syntax.space,'decoded-object-stream');
    assert.equal(syntax.objectStreamRef,'25:0');
    assert.equal(syntax.valueSpan.startOffset,start);
    return source;
  });
  const rejected=[];
  for (const [one,two,reason] of [[0,1,'identity-mismatch'],[1,1,'duplicate-slot'],[2,0,'out-of-range']]) {
    const broken=Buffer.from(hybrid);
    broken.writeUInt16BE(one,physical+6);
    broken.writeUInt16BE(two,physical+14);
    rejected.push(reportRejection(broken,error=>{
      assert.equal(error.code,'pdf-object-stream-index');
      assert.equal(error.failure,reason);
      assert.equal(error.objectStreamNumber,25);
      assert.equal(error.containerOffset,1928);
      assert.equal(error.sectionOffset,2113);
      if (reason==='identity-mismatch') {
        assert.equal(error.objectNumber,12);
        assert.equal(error.declaredObjectNumber,21);
        assert.equal(error.decodedOffset,11);
      }
    }));
  }
  save('directory',{source:sha(hybrid),physical,originals,rejected,...extendHybrid(hybrid,a,'directory')});
});

test('PDF-S02-007/008/010 deletion, two distinct Prev cycles and a minimal third revision',()=>{
  const ast=parse(tagged),m=ast.model;
  const deleted=write('freed.pdf',append(m,{objects:[],freedObjects:[ref(12)],trailerEntries:{Info:null}}));
  assert.deepEqual(deleted.subarray(0,tagged.length),tagged);
  const freed=parse(deleted),revisions=freed.model.xref.revisions;
  assert.deepEqual(revisions.map(r=>r.startOffset),[tagged.length,6910,5978]);
  assert.deepEqual(revisions.map(r=>r.previousOffset),[6910,5978,null]);
  assert.equal(freed.model.resolve(ref(12)),null);
  assert.equal(freed.model.objects.has('12 0'),false);
  assert.equal(freed.model.xref.entries.get('12 1').kind,'free');
  assert.ok(m.resolve(ref(12)).entries.Title);
  const first=tagged.indexOf('/ID [',5978),end=tagged.indexOf(']',first)+1;
  const prev=tagged.lastIndexOf('/Prev 5978');
  const cycles=[];
  for(const [input,last,sections] of [[replace(tagged,prev,prev+10,'/Prev 6910'),6910,1],
    [replace(tagged,first,end,'/Prev 6910'),5978,2]]) {
    cycles.push(reportRejection(input,error=>{
      assert.ok(error instanceof PdfSyntaxError);
      assert.equal(error.failure,'prev-cycle');
      assert.equal(error.offset,6910);
      assert.equal(error.lastTrustedOffset,last);
      assert.equal(error.sectionCount,sections);
    }));
  }
  const minimal=write('minimal.pdf',compile(apply(ast,{objects:[{ref:ref(23),value:'added'}]})));
  assert.deepEqual(minimal.subarray(0,tagged.length),tagged);
  const latest=parse(minimal).model;
  assert.equal(latest.resolve(ref(23)),'added');
  assert.equal(latest.trailer.entries.Size,24);
  assert.equal(latest.resolve(latest.trailer.entries.Root).entries.Type.value,'Catalog');
  assert.deepEqual(latest.trailer.entries.Root,m.trailer.entries.Root);
  assert.equal(latest.xref.revisions[0].previousOffset,6910);
  assert.deepEqual([...latest.xref.sections[0].entries.keys()],['0 65535','23 0']);
  const full={};
  for (const [label,document] of [['minimal',parse(minimal)],['freed',freed]]) {
    const bytes=write(label+'-full.pdf',compile(document,{mode:'full'})),output=parse(bytes);
    assert.equal(output.model.xref.revisions.length,1);
    assert.equal(output.model.objectReferences.unresolved.length,0);
    assert.equal(output.model.catalog.entries.Type.value,'Catalog');
    assert.equal(output.pages.length,ast.pages.length);
    if (label==='freed') assert.equal(output.model.trailer.entries.Info,undefined);
    else assert.deepEqual(output.model.resolve(output.model.trailer.entries.Info),m.resolve(ref(12)));
    full[label]={digest:sha(bytes),size:output.model.trailer.entries.Size};
  }
  save('chain',{input:sha(tagged),deleted:sha(deleted),minimal:sha(minimal),
    revisions:revisions.map(({startOffset,previousOffset})=>({startOffset,previousOffset})),
    free:freed.model.xref.entries.get('12 1'),cycles,size:latest.trailer.entries.Size,
    root:latest.trailer.entries.Root,added:latest.xref.entries.get('23 0'),full});
});
