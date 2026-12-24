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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {writeFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import { compile, engine, fixtures, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';

const city='pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf';
const form='pdf-14-form-tree-and-validation.pdf';
const choices='pdf-17-field-data-and-flatten.pdf';
const shared='pdf-ui-form-date-calculation-20261210.pdf';
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const valueEdit=(fieldName,value)=>({operation:'setFormFieldValue',fieldName,value});
const reset=fieldNames=>({operation:'resetForm',fieldNames});
const fields=ast=>Object.fromEntries(read(ast,{scope:'fields',limit:100}).items.map(f=>[f.name,f]));
const mapValues=ast=>Object.fromEntries(Object.entries(fields(ast)).map(([name,f])=>[name,f.value]));
const run=(code,...args)=>JSON.parse(execFileSync(verifier,['-c',code,...args],{encoding:'utf8'}));

test('PDF-K-028/154/155/156 inherited MaxLen, shared widget and Type 0 normal appearances persist',()=>setup(async({open,send,tool,query})=>{
  const {id,path}=await open(city);
  const get=async current=>(await query(current,'fields')).items.find(field=>field.name==='contact.city');
  const current=()=>get(id);
  const initial=await current();
  assert.deepEqual([initial.value,initial.defaultValue,initial.maxLength,initial.flags],['京','汉',3,2]);
  assert.deepEqual(initial.widgets.map(w=>w.pageNumber),[1,2]);
  const status=()=>send('document.status',{id});
  const start=await status();
  const field='contact.city';
  const next='中e\u0301';
  const edit=async value=>tool('document_edit',{id,revision:(await status()).revision,edit:valueEdit(field,value)});
  const rejected=[];
  for(const [value,reason] of [['',/必填/],[next+'京',/MaxLen/],['雪',/encode|字体|映射/]]) {
    await assert.rejects(edit(value),reason);
    assert.deepEqual(await current(),initial);
    assert.equal((await status()).revision,start.revision);
    rejected.push(value);
  }
  await edit(next);
  const after=await current();
  assert.equal(after.value,next);
  assert.equal(after.defaultValue,initial.defaultValue);
  assert.deepEqual(after.widgets.map(w=>[w.id,w.rect]),initial.widgets.map(w=>[w.id,w.rect]));
  for (const [i,w] of after.widgets.entries()) assert.notEqual(w.appearance.normal[0].ref,initial.widgets[i].appearance.normal[0].ref);
  for(const [direction,value] of [['undo','京'],['redo',next]]) {
    await send('document.command',{id,direction});
    assert.equal((await current()).value,value);
  }
  await send('document.save',{id});
  await send('document.discard',{id});
  const reopened=await send('document.open',{path,editor:true});
  assert.equal((await get(reopened.id)).value,next);
  const filled=join(out,'cid-filled.pdf'),restored=join(out,'cid-reset.pdf');
  writeFileSync(filled,readFileSync(path));
  await send('document.mode',{id:reopened.id,edit:true});
  await send('document.pdfEdit',{id:reopened.id,revision:(await send('document.status',{id:reopened.id})).revision,edit:reset(['contact'])});
  assert.equal((await get(reopened.id)).value,'汉');
  await send('document.save',{id:reopened.id});
  await send('document.discard',{id:reopened.id});
  assert.equal(fields(parse(readFileSync(path)))[field].value,'汉');
  writeFileSync(restored,readFileSync(path));
  const independent=run(String.raw`import pikepdf as p,pymupdf as m,sys,json,hashlib
result=[]
for file,expected in zip(sys.argv[1:],['京','中e\u0301','汉']):
    pages=[]
    with p.open(file,attempt_recovery=False) as doc,m.open(file) as rendered:
        assert not doc.check_pdf_syntax()
        form=doc.Root.AcroForm
        f=form.Fields[0].Kids[0]
        assert not form.NeedAppearances and str(f.V)==expected and str(f.DV)=='汉'
        assert len(f.Kids)==2
        for i,page in enumerate(doc.pages):
            w=page.Annots[0]
            assert w.objgen==f.Kids[i].objgen and w.Parent.objgen==f.objgen
            ap=w.AP.N
            font=ap.Resources.Font.City
            assert font.Subtype=='/Type0' and '/ToUnicode' in font and '/FontFile2' in font.DescendantFonts[0].FontDescriptor
            assert b' Tj' in ap.read_bytes() and b'/City ' in ap.read_bytes()
            assert list(rendered[i].widgets())[0].field_value==expected
            pix=lambda ann:rendered[i].get_pixmap(annots=ann).samples
            assert pix(True)!=pix(False)
            pages.append([hashlib.sha256(pix(True)).hexdigest(),hashlib.sha256(pix(False)).hexdigest()])
            # Read the existing normal stream as page content, without form synthesis.
            page.Contents=doc.make_stream(b'q 1 0 0 1 10 60 cm /W Do Q')
            page.Resources=p.Dictionary(XObject=p.Dictionary(W=ap))
            del page.Annots
        del doc.Root.AcroForm
        import io
        buf=io.BytesIO()
        doc.save(buf)
        with m.open(stream=buf.getvalue(),filetype='pdf') as apdoc:
            assert [pg.get_text().strip() for pg in apdoc]==[expected,expected], [pg.get_text() for pg in apdoc]
    result.append(pages)
for page in zip(*result):
    assert len(set(p[0] for p in page))==3 and len(set(p[1] for p in page))==1
print(json.dumps(result))`,join(fixtures,city),filled,restored);
  save('filled',{name:city,original:sha(sample(city)),filled:sha(readFileSync(filled)),reset:sha(readFileSync(restored)),
    initial,after,rejected,independent});
}));

test('PDF-K-154/155/156 reject invalid values atomically and save real choice and button states',()=>{
  const records=[];
  for(const [name,invalid,valid] of [
    [form,[['station','1234567890123'],['inspection.memo',''],['reviewed','Off'],['shift','Off'],['status','Review complete'],
      ['status',['F']],['supervisor','Signed']],[['status','R'],['shift','PM'],['inspection.memo','Bay 09\nOK']]],
    [choices,[['labels',['Seal','Seal']],['labels',['Invalid']],['followup','Yes'],['receiving','Unknown'],['sealed','Other'],
      ['approval','Signed']],[['labels',['Priority','Temperature']],['sealed','Off'],['receiving','Day']]],
    [shared,[['units_total','0'],['dispatch',''],['inspection_status',null],['inspection_date','2026-02-29']],
      [['inspection_date','2028-02-29'],['dispatch','H91']]],
  ]) {
    const input=sample(name),doc=open(name,input),original=doc.ast(),before=mapValues(original);
    const failures=[];
    for(const [field,val] of invalid) {
      assert.throws(()=>doc.apply(valueEdit(field,val)),error=>{failures.push([field,error.message]);return true});
      assert.equal(doc.ast(),original);
      assert.deepEqual(mapValues(doc.ast()),before);
    }
    const edits=valid.map(pair=>valueEdit(...pair));
    assert.throws(()=>doc.apply({operation:'batch',edits:[...edits,valueEdit(...invalid[0])]}));
    assert.equal(doc.ast(),original);
    doc.apply({operation:'batch',edits});
    const changed=mapValues(doc.ast());
    assert.deepEqual(changed,{...before,...Object.fromEntries(valid)});
    doc.undo();
    assert.deepEqual(mapValues(doc.ast()),before);
    doc.redo();
    const bytes=compile(doc.ast());
    doc.close();
    const recovered=open(name,bytes);
    assert.deepEqual(mapValues(recovered.ast()),changed);
    const output=join(out,name);
    writeFileSync(output,bytes);
    if (name===form) {
      const selected=fields(recovered.ast()).status;
      assert.equal(selected.options.find(option=>option.exportValue===selected.value).displayValue,'Review complete');
      recovered.apply(reset(['status','inspection']));
      assert.equal(mapValues(recovered.ast()).status,'P');
      assert.equal(mapValues(recovered.ast())['inspection.memo'],'Bay 07 OK');
      assert.equal(mapValues(recovered.ast()).shift,'PM');
      recovered.undo();
      assert.deepEqual(mapValues(recovered.ast()),changed);
    }
    const states=run(String.raw`import sys,pikepdf as p,json
with p.open(sys.argv[1],attempt_recovery=False) as doc:
    assert not doc.check_pdf_syntax()
    assert not doc.Root.AcroForm.get('/NeedAppearances',False)
    fields={str(o.T):o for o in doc.objects if isinstance(o,p.Dictionary) and '/T' in o}
    result={}
    for field in ['receiving','sealed','shift']:
        if field not in fields:continue
        item=fields[field]
        selected=str(item.V)
        states=[str(w.AS) for w in item.get('/Kids',[item])]
        assert set(states)==({selected} if selected=='/Off' else {selected,'/Off'})
        result[field]=states
    if 'labels' in fields:
        assert list(fields['labels'].I)==[0,1]
    if 'status' in fields:
        assert str(fields['status'].V)=='R' and b'Review complete' in fields['status'].AP.N.read_bytes()
print(json.dumps(result))`,output);
    records.push({name,input:sha(input),output:sha(bytes),before,changed,failures,states});
    recovered.close();
  }
  save('field-types',records);
});

test('PDF-K-156 recompute all selected states and preserve unrelated streams, alignment and border paint',()=>{
  const fixture='pdf-core-mokrew-k156-appearance-states-20261214-29d1.pdf';
  const before=sample(fixture),doc=open(fixture,before),initial=doc.ast(),untouched=fields(initial).Seal.widgets[0].appearance;
  const edit={operation:'batch',edits:[valueEdit('Dispatch','Route 7\nBay 2'),valueEdit('Count','OK'),valueEdit('Done','Yes')]};
  const status=doc.apply(edit);
  const changed=doc.ast();
  const verify=ast=>{
    const data=fields(ast);
    assert.equal(data.Dispatch.value,'Route 7\nBay 2');
    assert.equal(data.Count.value,'OK');
    assert.equal(data.Done.widgets[0].appearanceState,'Yes');
    assert.deepEqual(data.Seal.widgets[0].appearance,untouched);
    const state=['normal','rollover','down'];
    for(const field of ['Dispatch','Count']) {
      const ids=state.map(s=>data[field].widgets[0].appearance[s][0].ref);
      assert.equal(new Set(ids).size,3);
    }
    for(const s of state)assert.deepEqual(data.Done.widgets[0].appearance[s].map(item=>item.state).sort(),['Off','Yes']);
  };
  assert.equal(changed.contentStreams.size,6);
  verify(changed);
  doc.undo();
  assert.equal(doc.ast(),initial);
  assert.deepEqual(doc.serialize(),before);
  doc.redo();
  verify(doc.ast());
  const output=join(out,'states.pdf');
  writeFileSync(output,doc.serialize());
  doc.close();
  const reopened=open(fixture,readFileSync(output));
  verify(reopened.ast());
  const proof=run('import runpy,sys;sys.argv=sys.argv[1:];runpy.run_path(sys.argv[0])',
    'scripts/check-pdf-core-appearances.py',join(fixtures,fixture),output,out);
  save('states',{fixture,proof,changes:status.changedNodeIds});
});

test('PDF-K-156/219 page 25 0 R has a declared empty Flate stream, a truncated nonempty stream stays opaque',async()=>{
  const fixture='pdf-core-mokrew-k156-appearance-states-20261214-29d1.pdf',bytes=sample(fixture),initial=parse(bytes);
  const {readPdfAstContentStream,applyPdfDocumentAstMutation}=await engine('document/pdfDocumentAst');
  const {createPdfPreviewDocumentSourceFromAst:view}=await engine('pdfEngine');
  const ref=initial.pages[0].dict.entries.Contents;
  const stream=initial.model.resolve(ref);
  assert.equal(stream.data.length,0);
  assert.equal(stream.dict.entries.Filter.value,'FlateDecode');
  const content=readPdfAstContentStream(initial,ref);
  assert.equal(content.opaque,false);
  assert.deepEqual(content.nodes,[]);
  const failed=applyPdfDocumentAstMutation(initial,{objects:[{ref,value:{kind:'stream',
    dict:{kind:'dict',entries:{Length:2,Filter:stream.dict.entries.Filter}},data:Buffer.from([120,156])}}]});
  assert.equal(readPdfAstContentStream(failed,ref).opaque,true);
  await assert.rejects(view(fixture,failed).createPreviewSnapshot((_,id)=>id),/25 0 R/u);
  const page=(await view(fixture,initial).createPreviewSnapshot((_,id)=>id)).pages[0];
  assert.equal(page.annotations.length,4);
  assert.deepEqual(compile(initial),bytes);
});
