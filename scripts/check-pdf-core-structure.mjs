import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';

const fixtures=resolve(process.argv[2]);
const output=resolve(process.argv[3]);
mkdirSync(output,{recursive:true});
const modules=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=path=>import(pathToFileURL(join(modules,path+'.js')));
const {parsePdfDocumentAst:parse,compilePdfDocumentAst:compile}=await load('document/pdfDocumentAst');
const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:stage}=await load('editing/pdfDocumentSession');
const {readPdfAgentAst:read}=await load('document/pdfAgentAst');
const {createPdfPreviewDocumentSourceFromAst:render}=await load('pdfEngine');
const {invertPdfMatrix:invert}=await load('geometry/pdfGeometry');
const {pdfPageUserSpaceTransform:transform,pdfPageViewportSize:size}=await load('geometry/pdfPageGeometry');
const sample='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const get=name=>readFileSync(join(fixtures,name));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const write=(name,value)=>writeFileSync(join(output,name),value);
const report=(name,data)=>write(name+'.json',JSON.stringify(data,null,2));
const session=(name=sample)=>open(name,get(name));
const query=(ast,scope,options={})=>read(ast,{scope,...options});
const text=ast=>query(ast,'text').items.map(r=>r.text);
const line=color=>'UPPER '+color+' TIDE LOWER';
const replace=(target,value)=>({operation:'replaceText',pageNumber:1,target,text:value});
const change=(ast,color)=>replace(query(ast,'text').items[1].editTarget,line(color));
const field=(ast,scope)=>query(ast,scope).items;
const external=(python,...files)=>execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',
  ['-c',python,...files],{encoding:'utf8'});
const project=async ast=>(await render('snapshot.pdf',ast).createPreviewSnapshot(String,{pageLimit:1,textGeometry:'layout'})).pages[0];


const {createPdfIncrementalUpdate:append}=await load('document/pdfIncrementalUpdate');
const reference=(objectNumber,generationNumber=0)=>({kind:'ref',objectNumber,generationNumber});

test('PDF-K-051/052/053/058/059/175 multiple generations, removal, object reuse, cyclic xref and partial trailing edit',()=>{
  const name='pdf-36-lexical-objects-and-extensions.pdf';
  const original=get(name),a=parse(original);
  const {syntax}=query(a,'overview');
  assert.equal(syntax.headerVersion,'1.7');
  assert.equal(syntax.catalogVersion,'2.0');
  assert.equal(syntax.versionSource,'catalog');
  assert.equal(syntax.ending.declaredOffset,syntax.ending.selectedOffset);
  assert.equal(original.toString('latin1',syntax.ending.endOffset-5,syntax.ending.endOffset),'%%EOF');
  const incomplete=Buffer.concat([original,Buffer.from('11 0 obj\n<< /Title (partial')]);
  const recovered=parse(incomplete);
  const diagnosis=query(recovered,'diagnostics');
  assert.equal(diagnosis.items[0].code,'pdf-xref.incomplete-revision');
  assert.equal(diagnosis.items[0].offset,original.length);
  assert.equal(query(recovered,'overview').capabilities.edit,false);
  assert.ok(!field(recovered,'text')[0].editTarget);
  assert.throws(()=>open(name,incomplete),/未完成修订/u);
  assert.throws(()=>compile(recovered,{mode:'full'}),/未完成/u);
  assert.deepEqual(compile(recovered),incomplete);
  const id=Number(a.model.trailer.entries.Size);
  const one=reference(id),two=reference(id+1);
  const stream=Buffer.from('literal endstream\nendobj\n%%EOF middle\nendstream\nsecond','latin1');
  const first=append(a.model,{objects:[{ref:one,value:{kind:'stream',dict:{kind:'dict',entries:{}},data:stream}},
    {ref:two,value:'reference test'}]});
  const v1=parse(first);
  assert.deepEqual(v1.model.resolve(one).data,stream);
  const second=append(v1.model,{objects:[{ref:one,value:'changed (endobj)'}]});
  const v2=parse(second);
  assert.equal(v2.model.resolve(one),'changed (endobj)');
  const third=append(v2.model,{objects:[],freedObjects:[one,two]});
  const v3=parse(third);
  assert.equal(v3.model.resolve(one),null);
  assert.equal(v3.model.resolve(two),null);
  assert.equal(v3.model.xref.entries.get('0 65535').nextFreeObjectNumber,id+1);
  assert.throws(()=>append(v3.model,{objects:[{ref:one,value:'stale'}]}),/generation/u);
  const fourth=append(v3.model,{objects:[{ref:reference(id,1),value:'generation 1'}]});
  const v4=parse(fourth);
  assert.equal(v4.model.resolve(one),null);
  assert.equal(v4.model.resolve(reference(id,1)),'generation 1');
  assert.equal(v4.model.xref.entries.get((id+1)+' 1').nextFreeObjectNumber,0);
  const fifth=append(v4.model,{objects:[{ref:reference(id+1,1),value:'new head'}]});
  const v5=parse(fifth);
  assert.equal(v5.model.resolve(two),null);
  assert.equal(v5.model.resolve(reference(id+1,1)),'new head');
  assert.equal(v5.model.xref.entries.get('0 65535').nextFreeObjectNumber,0);
  const revisions=v5.model.xref.revisions;
  assert.equal(revisions.length,6);
  for(let i=0;i<5;i++) assert.equal(revisions[i].previousOffset,revisions[i+1].startOffset);
  const versions=[original,first,second,third,fourth,fifth];
  for (const [i,bytes] of versions.entries()) {
    if (i) assert.deepEqual(bytes.subarray(0,versions[i-1].length),versions[i-1]);
    write('generation-'+i+'.pdf',bytes);
  }
  const cycle=Buffer.from(first.toString('latin1').replace('/Prev '+syntax.ending.selectedOffset,
    '/Prev '+v1.model.xref.revisions[0].startOffset),'latin1');
  assert.throws(()=>parse(cycle),/Prev cycle/u);
  assert.deepEqual(text(parse(original)),['Harbor syntax reference']);
  const oracle=external(String.raw`import pikepdf,json,sys
ref=int(sys.argv[1])
values=[]
for i,path in enumerate(sys.argv[2:]):
 with pikepdf.open(path,attempt_recovery=False) as f:
    before=f.get_object(ref,0)
    after=f.get_object(ref,1)
    values.append([i,len(f.pages),str(before) if i==2 else before is not None,str(after) if i>=4 else after is not None])
    if i==1: assert b'endobj' in before.read_raw_bytes()
    if i==2: assert str(before)=='changed (endobj)'
    if i>=3: assert before is None
    if i>=4: assert str(after)=='generation 1'
print(json.dumps(values))`,String(id),...versions.map((_,i)=>join(output,'generation-'+i+'.pdf')));
  report('generations',{name,syntax,diagnosis,id,versions:versions.map(sha),independent:JSON.parse(oracle)});
});

test('PDF-K-055/058/059 declarations and recoverable errors are observable before writing',()=>{
  const evidence=[];
  for(const [file,code] of [['comparison-38-startxref-drift.pdf','pdf-xref.recovered'],
    ['comparison-38-page-tree-cycle.pdf','pdf-pages.recovered']]) {
    const raw=get(file),s=session(file),a=s.ast();
    const diagnostics=query(a,'diagnostics').items;
    assert.ok(diagnostics.some(item=>item.code===code));
    assert.deepEqual(compile(a),raw);
    assert.deepEqual(get(file),raw);
    const before=field(a,'text')[0];
    s.apply(replace(before.editTarget,'Harbor repaired'));
    const b=s.ast(),plan=query(b,'compilation');
    assert.equal(plan.repairs.xref.length+plan.repairs.pages.length,1);
    if(code.includes('pages')) assert.ok(plan.objects.some(o=>o.key==='2 0'));
    const bytes=compile(b);
    const reopened=parse(bytes);
    assert.deepEqual(text(reopened),['Harbor repaired']);
    assert.deepEqual(query(reopened,'diagnostics').items,[]);
    assert.deepEqual(bytes.subarray(0,raw.length),raw);
    write(file,bytes);
    evidence.push({file,code,diagnostics,repairs:plan.repairs,output:sha(bytes)});
  }
  const corrupt='comparison-35-pages-inner-count-mismatch.pdf';
  assert.throws(()=>parse(get(corrupt)),/Count at object 7 0/u);
  assert.equal(parse(get('pdf-35-canal-survey-page-tree.pdf')).pages.length,3);
  report('repairs',{evidence,corrupt});
});

test('PDF-K-004/055/141/142/143 labels, relative and absolute rotations, inherited indirect Kids and independent copies',()=>{
  const name='pdf-09-page-organization.pdf';
  const s=session(name);
  const original=s.ast();
  const entries=ast=>query(ast,'overview').pages;
  const labels=entries(original);
  const angles=ast=>ast.pages.map(p=>p.rotation);
  assert.deepEqual(labels.map(p=>p.label),['i','ii','DIVIDER','CAL-8','CAL-9','CAL-10']);
  for (const [label,target] of [['ii',2],['DIVIDER',3],['CAL-10',6]]) {
    assert.deepEqual(query(original,'text',{label}).candidatePages,[target]);
  }
  const rotate={operation:'batch',edits:[1,2,5].map(pageNumber=>({operation:'setPageGeometry',pageNumber,
    pageId:labels[pageNumber-1].pageId,rotationDelta:90}))};
  const desired=[90,90,0,90,90,0];
  s.apply(rotate);
  const turned=s.ast();
  assert.deepEqual(angles(turned),desired);
  s.undo();
  assert.equal(s.ast(),original);
  s.redo();
  assert.equal(s.ast(),turned);
  const clockwise=compile(turned);
  write('clockwise.pdf',clockwise);
  assert.deepEqual(angles(parse(clockwise)),desired);
  assert.throws(()=>s.apply({...rotate.edits[0],rotation:0}),/互斥|相对/u);
  s.apply({operation:'setPageGeometry',pageNumber:2,rotation:270});
  assert.deepEqual(angles(s.ast()),[90,270,0,90,90,0]);
  s.apply({operation:'setPageGeometry',pageNumber:2,rotationDelta:90});
  assert.deepEqual(angles(s.ast()),[90,0,0,90,90,0]);
  const intro=labels[0].pageId;
  s.apply({operation:'batch',edits:[
    {operation:'movePage',pageNumber:1,position:3},
    {operation:'setPageGeometry',pageNumber:1,pageId:intro,rotation:180},
  ]});
  const reorganized=s.ast();
  assert.deepEqual(query(reorganized,'text',{pageId:intro}).visited,[3]);
  assert.equal(angles(reorganized)[2],180);
  assert.equal(entries(reorganized)[2].label,'i');
  const moved=compile(reorganized);
  write('moved.pdf',moved);
  assert.deepEqual(entries(parse(moved)),entries(reorganized));
  assert.throws(()=>s.apply({operation:'setPageGeometry',pageNumber:1,pageId:intro,rotation:0}),/identity/u);
  const nested='pdf-35-canal-survey-page-tree.pdf';
  const doc=session(nested);
  const base=doc.ast();
  const facts=p=>[p.mediaBox,p.cropBox,p.rotation,p.userUnit,JSON.stringify(p.resources)];
  const geometry=facts(base.pages[0]);
  assert.equal(base.pages[0].inheritance.attributes.Resources.inherited,true);
  const prior=entries(base)[0].pageId;
  doc.apply({operation:'movePage',pageNumber:1,position:3});
  assert.deepEqual(facts(doc.ast().pages[2]),geometry);
  assert.equal(entries(doc.ast())[2].pageId,prior);
  doc.apply({operation:'duplicatePage',pageNumber:3,position:1});
  const copy=doc.ast();
  assert.notEqual(entries(copy)[0].pageId,prior);
  const duplicate=field(copy,'text')[0];
  const origin=query(copy,'text',{page:4}).items[0];
  assert.equal(duplicate.text,origin.text);
  assert.notEqual(duplicate.editTarget.nodeId,origin.editTarget.nodeId);
  doc.apply(replace(duplicate.editTarget,'REVISED CALIBRATION'));
  assert.equal(field(doc.ast(),'text')[0].text,'REVISED CALIBRATION');
  assert.equal(query(doc.ast(),'text',{page:4}).items[0].text,'FIELD CALIBRATION');
  doc.undo();
  assert.equal(doc.ast(),copy);
  doc.redo();
  const correct=doc.ast();
  assert.throws(()=>doc.apply({operation:'batch',edits:Array.from({length:4},()=>({operation:'deletePage',pageNumber:1}))}));
  assert.equal(doc.ast(),correct);
  const result=compile(correct);
  const reopened=parse(result);
  assert.equal(reopened.pages.length,4);
  assert.equal(field(reopened,'text')[0].text,'REVISED CALIBRATION');
  assert.equal(query(reopened,'text',{page:4}).items[0].text,'FIELD CALIBRATION');
  assert.deepEqual(facts(reopened.pages[3]),geometry);
  write('nested.pdf',result);
  const files=['clockwise.pdf','moved.pdf','nested.pdf'].map(p=>join(output,p));
  const verified=external(String.raw`import pypdf,pikepdf,pymupdf,sys,json,hashlib
report=[]
for path in sys.argv[1:]:
    with pikepdf.open(path,attempt_recovery=False) as doc:
        assert not doc.check_pdf_syntax()
    with pymupdf.open(path) as doc:
        report.append({'angles':[p.rotation for p in doc],'pages':len(doc),'labels':[p.get_label() for p in doc],
          'render':[hashlib.sha256(p.get_pixmap().samples).hexdigest() for p in doc]})
assert report[0]['angles']==[90,90,0,90,90,0]
assert report[1]['labels'][2]=='i'
assert report[2]['pages']==4
assert report[2]['render'][3]==report[3]['render'][0]
assert report[2]['render'][0]!=report[3]['render'][0]
d=pypdf.PdfReader(sys.argv[3],strict=True)
assert 'REVISED CALIBRATION' in d.pages[0].extract_text()
assert 'FIELD CALIBRATION' in d.pages[3].extract_text()
print(json.dumps(report))`,...files,join(fixtures,nested));
  report('organization',{name,labels,desired,nested,geometry,prior,copy:entries(copy)[0].pageId,verified:JSON.parse(verified)});
});

test('PDF-K-051/052/053/059 a shared lexical view preserves offsets for 45 and 36 objects, including indirect lengths',async()=>{
  const {parsePdfIndirectObjectAt,createPdfIndirectObjectReader}=await load('syntax/objectParser/pdfIndirectObjectParser');
  const entries=[];
  for(const name of ['pdf-36-lexical-objects-and-extensions.pdf','comparison-45-cal-poly-cerebellum-10-pdfvt1.pdf']) {
    const bytes=get(name),ast=parse(bytes),readAt=createPdfIndirectObjectReader(bytes);
    const options={resolveStreamLength:value=>ast.model.resolve(value),trackSource:true};
    const references=Array.from(ast.model.xref.entries.values()).filter(e=>e.kind==='in-use');
    let streams=0,total=0;
    for(const ref of references) {
      const current=readAt(ref.offset,options);
      assert.equal(current.objectNumber,ref.objectNumber);
      assert.equal(current.generationNumber,ref.generationNumber);
      if(current.value?.kind==='stream') streams++;
      if (references.length<100 || total%67===0 || current.value?.dict?.entries?.Length?.kind==='ref') {
        const standalone=parsePdfIndirectObjectAt(bytes,ref.offset,options);
        assert.deepEqual(current,standalone);
      }
      assert.equal(bytes.toString('latin1',current.endOffset-6,current.endOffset),'endobj');
      total++;
    }
    assert.ok(streams>0 && total>0);
    entries.push({name,sha:sha(bytes),total,streams});
  }
  report('lexical',entries);
});

test('PDF-K-006/053/054/056 incorrect stream Length, numeric ambiguity, inline EI, cross-stream BX and an unrelated valid edit',async()=>{
  const base=get('pdf-36-lexical-objects-and-extensions.pdf');
  const faults=[];
  for(const value of [12,93,96]) {
    const broken=Buffer.from(base.toString('latin1').replace('5 0 obj\n94','5 0 obj\n'+value),'latin1');
    assert.throws(()=>parse(broken),error=>{
      assert.match(error.message,/Length.*endstream/);
      assert.ok(error.offset>=broken.indexOf('stream\n'));
      faults.push({value,sha:sha(broken),offset:error.offset});
      return true;
    });
  }
  const {PdfObjectParser}=await load('syntax/objectParser/pdfObjectParser');
  for(const input of ['1e2','-7.9E-20','45e+09','<</Key[3.14E1]>>']) {
    assert.throws(()=>new PdfObjectParser(input).readValue(),/Scientific notation/);
  }
  const name='pdf-core-mokrew-k053-boundaries-20261214-f47c.pdf';
  const raw=get(name);
  const s=session(name),a=s.ast();
  const {readPdfAstContentStream}=await load('document/pdfDocumentAst');
  const snapshot=ast=>{
    const result=query(ast,'text',{lastPage:6});
    assert.equal(result.complete,false);
    assert.deepEqual(result.unreadable,[2,3,5]);
    assert.deepEqual(result.visited,[1,2,3,4,5,6]);
    assert.deepEqual(result.items.slice(0,2).map(i=>i.text),['AFTER IMAGE','KEEP']);
    const inline=readPdfAstContentStream(ast,reference(4)).nodes.find(i=>i.operator==='BI').inlineImage;
    assert.deepEqual([...inline.data],[32,69,73,32]);
    assert.ok(inline.spans.ei);
    const invalid=[6,8,13].map(objectNumber=>query(ast,'content-stream',{objectNumber}));
    assert.ok(invalid.every(part=>part.opaque && !part.complete && !part.nodes.some(n=>n.editTarget)));
    assert.deepEqual(invalid.map(r=>r.diagnostics[0].code),['pdf-content.syntax','pdf-content.incomplete-inline-image','pdf-content.decode']);
    assert.equal(invalid[0].diagnostics[0].sourceSpan.start,12);
    assert.ok(invalid[1].nodes.some(n=>n.operator==='Tj' && n.readOnly));
    assert.equal(query(ast,'content-stream',{objectNumber:11}).diagnostics.length,1);
    assert.deepEqual(query(ast,'content-stream',{objectNumber:11,page:4}).diagnostics,[]);
    assert.throws(()=>query(ast,'content-stream',{objectNumber:11,page:3}),/内容流/u);
    return {errors:result.errors,codes:invalid.map(r=>r.diagnostics),
      streams:[4,6,8,10,11,13].map(key=>sha(ast.model.resolve(reference(key)).data)),inline:inline.spans};
  };
  const first=snapshot(a);
  const target=query(a,'text',{page:6}).items[0].editTarget;
  const edit={operation:'replaceText',pageNumber:6,target,text:'READY'};
  const fake={...target,nodeId:'pdf:content:8:0:0:op:3',streamObjectNumber:8};
  assert.throws(()=>s.apply({...edit,pageNumber:3,target:fake}));
  assert.equal(s.ast(),a);
  const source=render(name,a);
  for(const page of [1,4,6]){
    const view=await source.createPreviewSnapshot(String,{pageOffset:page-1,pageLimit:1});
    assert.ok(view.pages[0].textItems.length>0);
  }
  s.apply(edit);
  const changed=s.ast();
  assert.deepEqual(snapshot(changed),first);
  s.undo();
  assert.deepEqual(compile(s.ast()),raw);
  s.redo();
  const bytes=compile(s.ast());
  write('boundaries.pdf',bytes);
  s.close();
  const reopened=parse(getFromOutput());
  function getFromOutput(){return readFileSync(join(output,'boundaries.pdf'))}
  assert.deepEqual(snapshot(reopened),first);
  assert.deepEqual(query(reopened,'text',{page:6}).items.map(t=>t.text),['READY']);
  external('import sys,pymupdf; d=pymupdf.open(sys.argv[1]); assert len(d)==6 and "READY" in d[5].get_text() and "CLEAN" not in d[5].get_text()',join(output,'boundaries.pdf'));
  report('syntax-boundaries',{name,source:sha(raw),changed:sha(bytes),first,faults});
});

test('PDF-K-004/038 removed, undone and reallocated addresses cannot reuse a revision-bound handle',()=>{
  const name='pdf-35-canal-survey-page-tree.pdf';
  const doc=session(name);
  const add=()=>doc.apply({operation:'duplicatePage',pageNumber:1,position:1});
  const first=add();
  const {handle}=query(doc.ast(),'page',{page:1});
  const {editTarget}=field(doc.ast(),'text')[0];
  const op=query(doc.ast(),'node',{nodeId:editTarget.nodeId}).node.handle;
  const current=()=>query(doc.ast(),'node',{handle});
  assert.equal(current().node.page,1);
  assert.ok(first.affectedPages.some(p=>p.pageId===handle.nodeId && !p.before && p.after===1));
  const removed=doc.apply({operation:'deletePage',pageNumber:1});
  assert.ok(removed.affectedPages.some(p=>p.pageId===handle.nodeId && p.before===1 && !p.after));
  assert.throws(current,/句柄已失效/u);
  doc.undo();
  assert.equal(current().node.page,1);
  doc.undo();
  const replacement=add();
  const reallocated=query(doc.ast(),'page',{page:1}).handle;
  assert.equal(handle.nodeId,reallocated.nodeId);
  assert.notEqual(handle.revision,reallocated.revision);
  assert.throws(current,/句柄已失效/u);
  assert.throws(()=>query(doc.ast(),'node',{handle:op}),/句柄已失效/u);
  assert.throws(()=>query(doc.ast(),'node',{handle:{...reallocated,documentId:'foreign'}}),/句柄已失效/u);
  const baseline=doc.ast();
  assert.throws(()=>doc.apply(replace(editTarget,'WRONG BRANCH')));
  assert.equal(doc.ast(),baseline);
  assert.equal(query(doc.ast(),'node',{handle:reallocated}).node.page,1);
  assert.equal(doc.redo(),false);
  report('handle-lifetime',{name,handle,op,reallocated,removed:removed.affectedPages,reused:replacement.affectedPages});
});

test('PDF-K-004/010/028/142/145 split, copy, import and replace have revision-scoped page and field addresses',()=>{
  const name='pdf-35-canal-survey-page-tree.pdf';
  const donor='pdf-56-native-transparency-compositing.pdf';
  const doc=session(name),base=doc.ast();
  const handle=(ast,page)=>query(ast,'page',{page}).handle;
  const source=handle(base,1);
  const boxes=[[12,8,177,238],[177,8,342,238]];
  const split={operation:'batch',edits:[{operation:'duplicatePage',pageNumber:1,position:2},
    ...boxes.map((cropBox,i)=>({operation:'setPageGeometry',pageNumber:i+1,cropBox}))]};
  const relations=[];
  const check=(request,kind,count)=>{
    const original=doc.ast();
    const preview=doc.stage(request);
    const links=preview.pageRelations.filter(edge=>edge.kind===kind);
    assert.equal(links.length,count);
    assert.equal(doc.ast(),original);
    const result=doc.apply(request);
    const after=doc.ast();
    const normalized=links=>links.map(({kind,from,to,previous,cropBox})=>[kind,from,to?.nodeId,to?.page,previous,cropBox]);
    assert.deepEqual(normalized(result.pageRelations),normalized(preview.pageRelations));
    for (const edge of result.pageRelations) {
      if(edge.to) assert.deepEqual(edge.to,{...handle(after,edge.to.page),page:edge.to.page});
      if(edge.from?.documentId===base.documentId) assert.deepEqual(edge.from,{...handle(original,edge.from.page),page:edge.from.page});
    }
    doc.undo();
    assert.equal(doc.ast(),original);
    doc.redo();
    assert.equal(doc.ast(),after);
    relations.push(result.pageRelations);
    return result.pageRelations.filter(edge=>edge.kind===kind);
  };
  const regions=check(split,'split',2);
  assert.deepEqual(regions.map(edge=>edge.cropBox),boxes);
  assert.deepEqual(regions.map(edge=>edge.from),[1,2].map(()=>({...source,page:1})));
  assert.notEqual(regions[0].to.nodeId,regions[1].to.nodeId);
  const imported={operation:'importPages',dataBase64:get(donor).toString('base64'),pageNumbers:[1]};
  const [added]=check({...imported,position:3},'import',1);
  assert.equal(added.from.documentId,'import:'+sha(get(donor)));
  assert.equal(added.from.nodeId,handle(parse(get(donor)),1).nodeId);
  const [copy]=check({operation:'duplicatePage',pageNumber:3,position:4},'copy',1);
  assert.equal(copy.from.nodeId,added.to.nodeId);
  assert.notEqual(copy.to.nodeId,copy.from.nodeId);
  const [replaced]=check({...imported,replacePage:4},'replace',1);
  assert.equal(replaced.from.documentId,added.from.documentId);
  assert.equal(replaced.previous.nodeId,copy.to.nodeId);
  assert.equal(replaced.to.nodeId,copy.to.nodeId);
  const [deleted]=check({operation:'deletePage',pageNumber:4},'delete',1);
  assert.equal(deleted.from.nodeId,replaced.to.nodeId);
  assert.equal(deleted.to,undefined);
  assert.throws(()=>query(doc.ast(),'node',{handle:replaced.to}),/失效/);
  const saved=compile(doc.ast()),final=doc.ast();
  doc.close();
  const reopened=parse(saved);
  assert.deepEqual(reopened.pages.map(p=>[p.meta.nodeId,p.cropBox]),final.pages.map(p=>[p.meta.nodeId,p.cropBox]));
  write('lineage.pdf',saved);
  const widget=session('pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf');
  const selected=widget.ast();
  const fieldRef=field(selected,'fields').find(f=>f.name==='contact.city').handle;
  const annotation=field(selected,'annotations')[0].handle;
  assert.notEqual(annotation.nodeId,fieldRef.nodeId);
  const expand=handle=>query(widget.ast(),'node',{handle}).node.handle;
  for (const h of [fieldRef,annotation]) assert.deepEqual(expand(h),h);
  widget.apply({operation:'setFormFieldValue',fieldName:'contact.city',value:'中'});
  for(const h of [fieldRef,annotation]) assert.throws(()=>expand(h),/失效/);
  widget.undo();
  assert.deepEqual(expand(fieldRef),fieldRef);
  widget.redo();
  const renewed=field(widget.ast(),'fields').find(f=>f.name==='contact.city').handle;
  assert.equal(renewed.nodeId,fieldRef.nodeId);
  assert.notEqual(renewed.revision,fieldRef.revision);
  widget.close();
  report('lineage',{name,donor,original:sha(get(name)),saved:sha(saved),relations,fieldRef,annotation,renewed});
});
