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
import { engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { environmentBonds, raster } from './support/raster.mjs';
const archive='pdf-core-mokrew-k222-public-record-7a2e9e566f90.pdf',atlas='pdf-39-native-graphics-operator-atlas.pdf';
const {readPdfAstOperation,applyPdfDocumentAstMutation,compilePdfDocumentAst}=await engine('document/pdfDocumentAst');
const { pdfDict, pdfRef, maxPdfObjectNumber } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');

function parts(base,lines,number=1) {
  const page=base.model.getPageTree().pages[number-1],first=maxPdfObjectNumber(base.model)+1;
  const streams=lines.map((line,index)=>({ref:pdfRef(first+index),
    value:{kind:'stream',dict:pdfDict({}),data:Buffer.from(line,'latin1')}}));
  const pageNode={ref:page.pageRef,value:pdfDict({...page.dict.entries,Contents:streams.map(item=>item.ref)})};
  const bytes=compilePdfDocumentAst(applyPdfDocumentAstMutation(base,{objects:[pageNode,...streams]}));
  return {ast:parse(bytes),bytes,first};
}

test('PDF-K-F-006 PDF-K-I-001 a real dictionary crossing streams stays readable in page scope without inventing a writable physical node',()=>setup(async ctx=>{
  const original=sample(archive),path=join(ctx.project,archive);
  writeFileSync(path,original);
  const {id}=await ctx.send('document.open',{path,editor:true});
  const inspect=async key=>{
    const records=[];
    for(let objectNumber=38;objectNumber<=45;objectNumber++){
      const reply=await ctx.query(key,'content-stream',{page:3,objectNumber,limit:1});
      assert.equal(reply.opaque,false);
      assert.equal(reply.streamIndex,objectNumber-38);
      assert.deepEqual(reply.diagnostics,[]);
      if(objectNumber>=44) {
        const raw=await ctx.query(key,'content-stream',{objectNumber});
        assert.equal(raw.opaque,true);
        assert.equal(reply.continued,true);
        assert.equal(reply.readOnly,true);
      }
      records.push({objectNumber,total:reply.total,first:reply.nodes[0]});
    }
    assert.equal(records.reduce((count,r)=>count+r.total,0),6134);
    const tagged=records.at(-1).first;
    assert.equal(tagged.operator,'BDC');
    assert.equal(tagged.operands[0].value,'Suspect');
    assert.deepEqual(tagged.operands[1].entries,{Conf:0});
    assert.deepEqual(tagged.fragments.map(f=>[f.streamIndex,f.ref.objectNumber,f.sourceSpan.start,f.sourceSpan.end]),
      [[6,44,10967,10985],[7,45,0,7]]);
    assert.deepEqual((await ctx.query(key,'node',{handle:tagged.handle})).node,tagged);
    const words=[];
    for(const [word,ref] of [['intr8duced',44],['appropriationfortheimpwvementof',45]]){
      const rows=await ctx.query(key,'search',{page:3,query:word});
      assert.deepEqual(rows.unreadable,[]);
      const hit=rows.items[0].parts[0];
      assert.equal(hit.text,word);
      assert.equal(hit.editTarget,undefined);
      assert.equal(hit.readOnly,true);
      const call=await ctx.query(key,'node',{nodeId:hit.selection.nodeId});
      assert.equal(call.ref.objectNumber,ref);
      assert.equal(call.node.operator,'Tj');
      assert.equal(call.node.reason,'continued-stream');
      words.push({hit,call});
    }
    return {records,words};
  };
  const before=await inspect(id),state=await ctx.send('document.status',{id});
  const {call}=before.words[0];
  const target={...call.node.handle,streamObjectNumber:44,streamGenerationNumber:0,operatorIndex:call.node.index,textOperandIndex:0};
  await assert.rejects(ctx.tool('document_edit',{id,revision:state.revision,edit:{operation:'replaceText',
    pageNumber:3,text:'Unexpected',target}}),/跨内容流|只读|不可|失效/u);
  assert.deepEqual(await ctx.send('document.status',{id}),state);
  assert.deepEqual(readFileSync(path),original);
  await ctx.send('document.discard',{id});
  const updated=readFileSync(path);
  assert.deepEqual(updated,original);
  const after=await inspect((await ctx.send('document.open',{path,editor:true})).id);
  assert.deepEqual(after.records.map(r=>r.total),before.records.map(r=>r.total));
  const saved=join(out,'public-reopened.pdf');
  writeFileSync(saved,updated);
  const proof=JSON.parse(execFileSync(verifier,['-c',`
import pikepdf,sys,json,hashlib
with pikepdf.open(sys.argv[1],attempt_recovery=False) as f:
 page=f.pages[2]
 data=[s.read_bytes() for s in page.obj.Contents]
 assert len(data)==8 and len(pikepdf.parse_content_stream(page))==6134
 assert data[6].endswith(b'/Suspect <</Conf  ') and data[7].startswith(b'0 >>BDC')
 raw=b''.join(data)
 open(sys.argv[2],'wb').write(raw)
 print(json.dumps({'count':6134,'streams':[hashlib.sha256(s).hexdigest() for s in data]}))`,
   saved,join(out,'program.bin')],{encoding:'utf8'}));
  const control=parts(parse(original),[readFileSync(join(out,'program.bin'))],3);
  const pngs=[];
  for(const [name,ast] of [['original',parse(original)],['reopened',parse(updated)],['joined',control.ast]]){
    const png=await raster(archive,ast,3,1);
    writeFileSync(join(out,name+'.png'),png);
    assert.ok(png.length>10000);
    pngs.push(sha(png));
  }
  assert.equal(new Set(pngs).size,1);
  save('continuation',{archive,original:sha(original),saved:sha(updated),before,after,proof,pngs});
}));

test('PDF-K-F-006 refuse a partial operand edit but permit unrelated AST transactions in a native document',()=>setup(async ctx=>{
  const {bytes}=parts(parse(sample(atlas)),['BT /F1 21 Tf 52 110 Td (LO','CAL) Tj ET\n']);
  const path=join(ctx.project,'native.pdf');
  writeFileSync(path,bytes);
  const {id}=await ctx.send('document.open',{path,editor:true});
  await ctx.send('document.mode',{id,edit:true});
  const inspect=async key=>{
    const row=(await ctx.query(key,'text',{page:1})).items[0];
    assert.equal(row.text,'LOCAL');
    assert.equal(row.reason,'continued-stream');
    assert.equal(row.editTarget,undefined);
    const call=await ctx.query(key,'node',{nodeId:row.astSelection.nodeId});
    assert.equal(call.node.fragments.length,2);
    return call;
  };
  const before=await inspect(id),state=await ctx.send('document.status',{id});
  const target={...before.node.handle,streamObjectNumber:before.ref.objectNumber,streamGenerationNumber:0,
    operatorIndex:before.node.index,textOperandIndex:0};
  const edit=body=>ctx.tool('document_edit',{id,revision:state.revision,edit:body});
  await assert.rejects(edit({operation:'replaceText',pageNumber:1,target,text:'OTHER'}),/跨内容流/u);
  assert.deepEqual(await ctx.send('document.status',{id}),state);
  await edit({operation:'setMetadata',values:{Title:'Page programs'}});
  await assert.rejects(ctx.query(id,'node',{handle:before.node.handle}),/失效/u);
  const changes=[];
  for(const direction of ['undo','redo']){
    await ctx.send('document.command',{id,direction});
    changes.push(await inspect(id));
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const saved=readFileSync(path);
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const reopened=await inspect((await ctx.send('document.open',{path,editor:true})).id);
  writeFileSync(join(out,'native-saved.pdf'),saved);
  save('native',{before,changes,reopened,original:sha(bytes),saved:sha(saved)});
}));

test('PDF-K-F-006 fragmented arrays, hex strings, literal strings and dictionary operands share only the current occurrence',async()=>{
  const base=parse(sample(atlas)),head='BT /F1 21 Tf 52 110 Td ',tail=' ET\n';
  const cases=[
    [head+'(LO','CA','L) Tj'+tail],
    [head+'<4C4','F43','414C> Tj'+tail],
    [head+'[(LO) 0 ','(C) 0 (A)','(L)] TJ'+tail],
    ['/Span <</Lang (en)',' /Private [4 5',' 6] >> BDC '+head+'(LOCAL) Tj'+tail+'EMC\n'],
  ];
  const observations=[];
  for(const [index,pieces] of cases.entries()){
    const split=parts(base,pieces),joined=parts(base,[pieces.join('')]);
    const rows=ast=>read(ast,{scope:'text',page:1,order:'drawing'},{environmentBonds});
    const actual=rows(split.ast);
    assert.deepEqual(actual.unreadable,[]);
    assert.equal(actual.items.map(r=>r.text).join(''),'LOCAL');
    assert.ok(actual.items.every(row=>row.readOnly && !row.editTarget));
    const nodes=actual.items.map(row=>readPdfAstOperation(split.ast,row.astSelection.nodeId));
    assert.ok(nodes.every(node=>node.operation.fragments.length && node.contentAst.continued));
    const rendered=await raster(atlas,split.ast,1,1),control=await raster(atlas,joined.ast,1,1);
    assert.deepEqual(rendered,control);
    const broken=parts(base,pieces.slice(0,-1));
    assert.deepEqual(rows(broken.ast).unreadable,[1]);
    writeFileSync(join(out,'part-'+index+'.pdf'),split.bytes);
    observations.push({source:sha(split.bytes),control:sha(joined.bytes),raster:sha(rendered),runs:actual.items.map(r=>r.text),
      sources:nodes.map(n=>n.operation.fragments),broken:rows(broken.ast).errors});
  }
  save('parts',{atlas,samples:observations});
});
