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

test('PDF-K-001/002/003/007/035/038/044 active identities, independent projections, abandoned branch',async()=>{
  const a=session(),b=session();
  const zero=a.ast();
  const baseline=sha(get(sample));
  assert.notEqual(a.ast().documentId,b.ast().documentId);
  assert.throws(()=>b.apply(change(zero,'CROSS')),/different document/iu);
  assert.equal(a.apply(change(zero,'RED')).changed,false);
  assert.equal(a.cursor,0);
  const draft=stage(zero,change(zero,'DRAFT'));
  assert.equal((await project(draft)).textItems[1].text,line('DRAFT'));
  assert.equal(a.ast(),zero);
  assert.equal(a.cursor,0);
  const first=a.apply(change(zero,'BLUE'));
  const blue=a.ast();
  assert.deepEqual(first.changedNodeIds,['pdf:object:7:0','pdf:content:7:0:0:op:19']);
  assert.throws(()=>a.apply(change(zero,'DRAFT')),/stale/iu);
  const view=await project(blue);
  const pristine=structuredClone(view);
  const words=query(blue,'text');
  const copy=structuredClone(words);
  words.items[1].glyphs[0].advance=-1;
  words.items[1].editTarget.nodeId='other';
  words.items[1].transform[4]=-20;
  view.textItems[1].text='discarded';
  assert.deepEqual(query(blue,'text'),copy);
  assert.deepEqual(await project(blue),pristine);
  assert.equal(query(blue,'compilation').objects[0].key,'7 0');
  assert.equal(query(blue,'paragraphs').items.at(-1).text,line('BLUE'));
  assert.equal(query(blue,'text',{order:'drawing'}).items[1].text,line('BLUE'));
  assert.equal(a.cursor,1);
  assert.equal(a.ast(),blue);
  a.apply(change(blue,'GREEN'));
  const dead=a.ast();
  a.undo();
  assert.equal(a.ast(),blue);
  a.redo();
  assert.equal(a.ast(),dead);
  a.undo();
  a.apply(change(blue,'GOLD'));
  const branch=a.ast();
  assert.ok(branch.revision>dead.revision);
  a.redo();
  assert.equal(a.ast(),branch);
  assert.throws(()=>a.apply(change(dead,'OLD')),/stale/iu);
  assert.deepEqual(await project(blue),pristine);
  assert.equal(sha(get(sample)),baseline);
  assert.equal(text(parse(compile(branch)))[1],line('GOLD'));
  report('branch',{sample,baseline,revisions:[zero,draft,blue,dead,branch].map(a=>[a.revision,text(a)[1]]),
    nodes:first.changedNodeIds,readOnlyAfterHistory:sha(Buffer.from(JSON.stringify(pristine)))});
});

test('PDF-K-024/025/029 whole-word case, normalized offsets, edit only the third occurrence',()=>{
  const name='pdf-01-operations-report.pdf';
  const editor=session(name),original=editor.ast();
  const matches=ast=>query(ast,'search',{query:'the',page:1,wholeWord:true}).items.map(i=>i.parts[0]);
  const hits=matches(original);
  assert.deepEqual(hits.map(h=>h.text),['the','The','the']);
  assert.equal(query(original,'search',{query:'the',caseSensitive:true,page:1,wholeWord:true}).items.length,2);
  assert.equal(new Set(hits.map(h=>h.editTarget.nodeId)).size,3);
  const {editTarget,start,end}=hits[2];
  editor.apply({operation:'replaceText',pageNumber:1,target:editTarget,replacements:[{start,end,text:'our'}]});
  const after=editor.ast();
  assert.equal(matches(after).length,2);
  assert.deepEqual(text(after),text(original).map(item=>item.replace('uses the PDF','uses our PDF')));
  editor.undo();
  assert.deepEqual(matches(editor.ast()),hits);
  editor.redo();
  const bytes=compile(editor.ast());
  write('third.pdf',bytes);
  assert.deepEqual(text(parse(bytes)),text(after));
  const multi=session('pdf-ui-native-caret-mixed-direction-20261211.pdf');
  const part=query(multi.ast(),'search',{query:'Á',normalize:'NFC'}).items[0].parts[0];
  assert.deepEqual([part.text,part.start,part.end],['A\u0301',7,9]);
  assert.throws(()=>multi.apply({operation:'replaceText',pageNumber:1,target:part.editTarget,
    replacements:[{start:7,end:8,text:'B'}]}),/whole glyphs/u);
  assert.equal(multi.cursor,0);
  const page=field(parse(get('pdf-60-native-cid-vertical-and-cff-fonts.pdf')),'text');
  const restricted=page.find(t=>t.reason==='unmapped');
  assert.ok(restricted.sourceCodes.length && !restricted.editTarget);
  assert.equal(page.find(t=>t.reason==='vertical').editTarget,undefined);
  report('matches',{name,hits,normalized:part,unmapped:restricted.reason,after:matches(after)});
});

test('PDF-K-008/023/081/121 TJ strings have independent targets, preserve neighbors and numeric adjustments',()=>{
  const name='pdf-26-native-removal-and-revisions.pdf';
  const s=session(name);
  const current=s.ast();
  const middle=field(current,'text').find(t=>t.text==='ARRAY SENSITIVE-26');
  const nodeId=middle.editTarget.nodeId;
  const node=ast=>query(ast,'node',{nodeId}).node;
  assert.equal(node(current).operator,'TJ');
  assert.deepEqual(node(current).editTargets.map(t=>t.textOperandIndex),[0,1,2]);
  const edits=[{start:0,end:0,text:'P-'},{start:6,end:15,text:'UPDATED'},{start:15,end:16,text:''}];
  s.apply({operation:'replaceText',pageNumber:1,target:node(current).editTargets[1],replacements:edits});
  const changed=s.ast();
  const expected=[['PUBLIC A',-260,'P-ARRAY UPDATED26',-260,'PUBLIC B']];
  assert.deepEqual(node(changed).operands,expected);
  s.undo();
  assert.deepEqual(node(s.ast()).operands,node(current).operands);
  s.redo();
  const bytes=compile(s.ast());
  write('tj-ranges.pdf',bytes);
  const reopened=parse(bytes);
  assert.deepEqual(node(reopened).operands,expected);
  assert.equal(query(reopened,'search',{query:'ARRAY UPDATED26'}).items.length,1);
  const cid=parse(get('pdf-core-mokrew-k092-cjk-cid-20261214-a7d6.pdf'));
  const first=field(cid,'text')[0];
  assert.equal(first.glyphs.length,10);
  for(const [i,g] of first.glyphs.entries()) assert.deepEqual([g.start,g.end,g.byteStart,g.byteEnd],[i,i+1,2*i,2*i+2]);
  report('operands',{name,before:node(current),reopened:node(reopened),cid:first.glyphs});
});

test('PDF-K-022/061 labels, native and displayed rectangles use the same physical area',()=>{
  const cases=[];
  const point=([a,b,c,d,e,f],x,y)=>[a*x+c*y+e,b*x+d*y+f];
  for (const name of [sample,'pdf-02-page-boxes-rotation-labels.pdf']) {
    const ast=parse(get(name));
    for(const [index,page] of ast.pages.entries()) {
      const [x0,y0,x1,y1]=page.cropBox;
      for(const rotation of [0,90,180,270]) {
        const p={...page,rotation},m=transform(p),back=invert(m);
        const {width,height}=size(p);
        const corners=[[x0,y0],[x1,y0],[x0,y1],[x1,y1],[(x0+x1)/2,(y0+y1)/2]];
        let error=0;
        for (const [x,y] of corners) {
          const [u,v]=point(m,x,y);
          assert.ok(u>=-.000001 && v>=-.000001 && u<=width+.000001 && v<=height+.000001);
          const [a,b]=point(back,u,v);
          error=Math.max(error,Math.abs(x-a),Math.abs(y-b));
        }
        assert.ok(error<1e-6);
        cases.push({name,page:index+1,crop:page.cropBox,unit:p.userUnit,rotation,width,height,error});
      }
      const result=query(ast,'text',{page:index+1});
      const first=result.items[0];
      if(!first) continue;
      const {rect,pageId,label}=first;
      const [x,y,r,t]=rect,back=invert(result.coverage[0].userToPage);
      const [a,b]=point(back,x,y),[c,d]=point(back,r,t);
      const native=[Math.min(a,c),Math.min(b,d),Math.max(a,c),Math.max(b,d)];
      const actual=query(ast,'text',{pageId,rect}).items;
      assert.ok(actual.length>0);
      assert.deepEqual(query(ast,'text',{label,rect:native,space:'user'}).items,actual);
      const [ux,uy]=point(back,first.x,first.y);
      const [vx,vy]=point(result.coverage[0].userToPage,ux,uy);
      assert.ok(Math.hypot(vx-first.x,vy-first.y)<1e-6);
    }
  }
  report('coordinates',{cases});
});

test('PDF-K-171/173/174/175/176/177/180 plans match written objects, immutable old and successive versions',async()=>{
  const bytes=get(sample);
  const s=session();
  const initial=s.ast();
  await project(initial);
  query(initial,'search',{query:'RED'});
  assert.equal(query(initial,'compilation').strategy,'original');
  assert.deepEqual(compile(initial),bytes);
  s.apply(change(initial,'BLUE'));
  const blue=s.ast();
  s.apply(change(blue,'GREEN'));
  const green=s.ast();
  const plan=query(blue,'compilation');
  assert.equal(plan.total,1);
  assert.equal(plan.objects[0].key,'7 0');
  assert.equal(plan.objects[0].reason,'content-operations');
  assert.deepEqual(plan.contentStreams,['7 0']);
  assert.equal(plan.previousXref,initial.model.xref.revisions[0].startOffset);
  const failed=()=>compile(blue,{mode:'full',filter(){throw new Error('stop before publication')}});
  assert.throws(failed,/stop before publication/u);
  const v1=compile(blue),v2=compile(green);
  assert.deepEqual(v1,compile(blue));
  assert.equal(text(parse(v1))[1],line('BLUE'));
  assert.equal(text(parse(v2))[1],line('GREEN'));
  assert.equal(text(s.ast())[1],line('GREEN'));
  assert.equal(sha(compile(initial)),sha(bytes));
  assert.ok(v1.subarray(0,bytes.length).equals(bytes));
  assert.deepEqual([...v1.subarray(bytes.length).toString('latin1').matchAll(/(\d+) (\d+) obj\b/gu)].map(m=>m[1]+' '+m[2]),['7 0']);
  const next=open(sample,v1),start=next.ast();
  const heading=field(start,'text')[0];
  next.apply(replace(heading.editTarget,'B. Portrait crop witness'));
  const second=compile(next.ast());
  const full=compile(next.ast(),{mode:'full'});
  assert.ok(second.subarray(0,v1.length).equals(v1));
  assert.deepEqual(text(parse(second)),['B. Portrait crop witness',line('BLUE')]);
  assert.deepEqual(text(parse(full)),text(parse(second)));
  const revisions=parse(second).model.xref.revisions;
  assert.equal(revisions.length,3);
  for (let i=0;i<2;i++) assert.equal(revisions[i].previousOffset,revisions[i+1].startOffset);
  assert.equal(parse(full).model.xref.revisions.length,1);
  const files=['original','first','second','full'].map((name,i)=>{
    const path=join(output,name+'.pdf');
    writeFileSync(path,[bytes,v1,second,full][i]);
    return path;
  });
  const checked=external(String.raw`import sys,json,pikepdf,pymupdf as f,pypdf,hashlib
records=[]
for i,file in enumerate(sys.argv[1:]):
    with pikepdf.open(file,attempt_recovery=False) as d,f.open(file) as doc:
        assert not d.check_pdf_syntax()
        extracted=pypdf.PdfReader(file,strict=True).pages[0].extract_text()
        assert ('UPPER RED TIDE LOWER' if i==0 else 'UPPER BLUE TIDE LOWER') in extracted
        assert ('A. Portrait crop witness' if i<2 else 'B. Portrait crop witness') in extracted
        page=d.pages[0]
        stream=b'\n'.join(s.read_bytes() for s in page.Contents)
        if i==0: orig=stream
        if i==1: assert stream==orig.replace(b'UPPER RED TIDE LOWER',b'UPPER BLUE TIDE LOWER')
        if i==2: assert stream==prev.replace(b'A. Portrait crop witness',b'B. Portrait crop witness')
        prev=stream
        hashes=[hashlib.sha256(p.get_pixmap().samples).hexdigest() for p in doc]
        if i: assert hashes[1:]==records[0]['render'][1:]
        if i==3: assert hashes==records[2]['render']
        records.append({'text':extracted,'objects':len(d.objects),'render':hashes,'versions':doc.version_count})
print(json.dumps(records))`,...files);
  // Each run below starts with just one on-disk revision, without sharing the
  // interpreter, object streams, font cache or session history with its caller.
  const run=String.raw`
    import {readFileSync,writeFileSync} from 'node:fs';
    import {join} from 'node:path';
    import {pathToFileURL} from 'node:url';
    const [root,file,to,index,value]=process.argv.slice(1);
    const load=name=>import(pathToFileURL(join(root,name+'.js')));
    const {createPdf2DocumentSession:open}=await load('editing/pdfDocumentSession');
    const {readPdfAgentAst:read}=await load('document/pdfAgentAst');
    const {parsePdfDocumentAst:parse}=await load('document/pdfDocumentAst');
    const bytes=readFileSync(file);
    const editor=to==='diagnose'?null:open(file,bytes);
    try {
      const ast=editor?.ast() ?? parse(bytes);
      const items=read(ast,{scope:'text',page:1}).items;
      const result={pid:process.pid,rows:items.map(i=>i.text),length:bytes.length,objects:ast.objectNodes.size,
        revisions:ast.model.xref.revisions.length,errors:read(ast,{scope:'diagnostics'}).items.filter(i=>i.severity==='error')};
      if(value){
        editor.apply({operation:'replaceText',pageNumber:1,target:items[Number(index)].editTarget,text:value});
        if(!editor.undo()||!editor.redo()) throw new Error('Failed to round trip the active edit');
        writeFileSync(to,editor.serialize());
      }
      console.log(JSON.stringify(result));
    } finally { editor?.close() }
  `;
  const round=(file,to,...params)=>JSON.parse(execFileSync(process.execPath,['--input-type=module','-e',run,modules,
    join(output,file+'.pdf'),to==='diagnose'?to:join(output,to+'.pdf'),...params],{encoding:'utf8'}));
  const processes=[round('original','cycle-one','1',line('BLUE')),round('cycle-one','cycle-two','0','B. Portrait crop witness'),
    round('cycle-two','diagnose')];
  assert.equal(new Set(processes.map(p=>p.pid)).size,3);
  assert.deepEqual(processes.map(p=>p.revisions),[1,2,3]);
  assert.deepEqual(processes[2].rows,text(parse(second)));
  assert.deepEqual(readFileSync(join(output,'cycle-one.pdf')),v1);
  assert.deepEqual(readFileSync(join(output,'cycle-two.pdf')),second);
  write('interrupted-second.pdf',second.subarray(0,second.length-23));
  const broken=round('interrupted-second','diagnose');
  assert.equal(broken.revisions,2);
  assert.deepEqual(broken.rows,processes[1].rows);
  assert.ok(broken.errors.some(row=>row.code==='pdf-xref.incomplete-revision' && row.offset===v1.length));
  report('revisions',{sample,plan,processes,broken,versions:[bytes,v1,second,full].map(b=>[b.length,sha(b)]),independent:JSON.parse(checked)});
});

test('PDF-K-023 object and node expansion separates null, missing values, pending bytes and bounded continuations',()=>{
  const notes=[];
  function readAll(ast,objectNumber,path,limit=73) {
    const value=ast.objectNodes.get(objectNumber+' 0');
    const nodeId=value.meta.nodeId;
    let offset=0,joined=[];
    for (;;) {
      const a=query(ast,'object',{objectNumber,path,limit,offset});
      const b=query(ast,'node',{nodeId,path,limit,offset});
      assert.deepEqual(a.section,b.section);
      assert.equal(a.section.truncated,Boolean(a.nextOffset));
      assert.equal(a.complete,!a.section.truncated);
      assert.ok(a.section.items.length<=limit);
      if (a.section.kind==='string') joined.push(a.section.items);
      else joined.push(...a.section.items);
      if (!a.nextOffset) {
        const res=a.section.kind==='string'?joined.join(''):joined;
        assert.equal(res.length,a.section.total);
        notes.push({nodeId,path,limit,kind:a.section.kind,total:a.section.total});
        return res;
      }
      assert.equal(a.nextOffset,offset+limit);
      offset=a.nextOffset;
    }
  }
  const signed=parse(get('pdf-32-embedded-rfc3161-timestamp.pdf'));
  const long=readAll(signed,21,['Contents']);
  assert.ok(long.length>9000);
  assert.equal(long,signed.objectNodes.get('21 0').value.entries.Contents);
  const form=parse(get('pdf-14-form-tree-and-validation.pdf'));
  const dict=readAll(form,15,[],3);
  assert.equal(dict.length,16);
  assert.deepEqual(dict.map(i=>i.key),Object.keys(form.objectNodes.get('15 0').value.entries));
  const raw=parse(get(sample));
  const bytes=readAll(raw,7,['data'],17);
  assert.deepEqual(Buffer.from(bytes),raw.objectNodes.get('7 0').value.data);
  const slides=parse(get('pdf-11-native-presentation.pdf'));
  assert.deepEqual(readAll(slides,20,['D',2]),[null]);
  for(const path of [['bad'],['D',90],['D','length'],['__proto__'],Array(17).fill(0)]) {
    assert.throws(()=>query(slides,'object',{objectNumber:20,path}),/路径/u);
  }
  assert.throws(()=>query(raw,'object',{objectNumber:7,generationNumber:1}),/不存在/u);
  const next=stage(raw,change(raw,'BLUE'));
  assert.throws(()=>query(next,'object',{objectNumber:7,path:['data']}),/尚未编译/u);
  assert.throws(()=>query(next,'object',{objectNumber:7,path:['dictionary','Length']}),/不存在/u);
  const nodes=query(next,'content-stream',{objectNumber:7,limit:100}).nodes;
  const chunks=[];
  for (let i=0;i<nodes.length;i+=4) chunks.push(...query(next,'content-stream',{objectNumber:7,offset:i,limit:4}).nodes);
  assert.deepEqual(chunks,nodes);
  report('expanded',{notes,operationCount:nodes.length});
});

test('PDF-K-024/029/033/130 an inspected OCR or restricted glyph node cannot grant an editable text target',()=>{
  const rows=[];
  for(const [filename,page,reason] of [['pdf-27-rotated-text-and-native-ocr-redaction.pdf',2,'ocr'],
    ['pdf-60-native-cid-vertical-and-cff-fonts.pdf',1,'unmapped'],
    ['pdf-60-native-cid-vertical-and-cff-fonts.pdf',1,'vertical']]) {
    const editor=session(filename),before=editor.ast();
    const found=query(before,'text',{page}).items.find(r=>r.reason===reason);
    assert.ok(found);
    assert.ok(found.readOnly && !found.editTarget && found.astSelection.nodeId);
    const {nodeId}=found.astSelection;
    const node=query(before,'node',{nodeId}).node;
    assert.ok(node.readOnly && !node.editTarget && !node.editTargets);
    const forged={documentId:before.documentId,revision:before.revision,nodeId,textOperandIndex:found.astSelection.textOperandIndex??0};
    const attack={operation:'replaceText',pageNumber:page,target:forged,text:'FAKE'};
    for (const operation of [attack,{...attack,operation:undefined,kind:'pdf.replaceText'},
      {operation:'batch',edits:[{operation:'appendText',text:'MUST ROLL BACK',pageNumber:1,x:45,y:260},attack]}]) {
      if(operation.kind) delete operation.operation;
      assert.throws(()=>editor.apply(operation),/不支持直接替换|唯一的可编辑原生文字/u);
      assert.equal(editor.ast(),before);
      assert.equal(editor.cursor,0);
    }
    assert.deepEqual(compile(before),get(filename));
    rows.push({filename,page,reason,nodeId,formsRejected:3,unchanged:sha(get(filename))});
  }
  report('native-safety',{rows});
});

test('PDF-K-006/023/176/190 preserve private dictionary and opaque streams, reject incompatible outputs',()=>{
  const name='pdf-36-lexical-objects-and-extensions.pdf';
  const editor=session(name),ast=editor.ast();
  const raw=get(name);
  const inspect=tree=>[tree.model.catalog.entries.Extensions,tree.model.catalog.entries.HarborProbe,
    tree.model.objects.get('8 0').value,tree.model.objects.get('9 0').value,tree.model.objects.get('7 3').value];
  const opaque=query(ast,'content-stream',{objectNumber:9});
  assert.ok(opaque.opaque && !opaque.complete);
  assert.equal(opaque.diagnostics[0].code,'pdf-content.decode');
  assert.match(opaque.diagnostics[0].message,/HarborPrivate/u);
  const original=inspect(ast);
  const intent=replace(field(ast,'text')[0].editTarget,'Harbor syntax renewed');
  editor.apply(intent);
  assert.deepEqual(inspect(editor.ast()),original);
  assert.deepEqual(query(editor.ast(),'compilation').objects.map(i=>i.key),['4 0']);
  const next=compile(editor.ast());
  assert.deepEqual(next.subarray(0,raw.length),raw);
  const restored=parse(next);
  assert.deepEqual(inspect(restored),original);
  assert.deepEqual(text(restored),['Harbor syntax renewed']);
  write('extensions.pdf',next);
  const full=compile(editor.ast(),{mode:'full'});
  write('extensions-rewritten.pdf',full);
  assert.deepEqual(text(parse(full)),['Harbor syntax renewed']);
  const externalProof=JSON.parse(external(String.raw`import json,sys,pikepdf,hashlib
with pikepdf.Pdf.open(sys.argv[1],attempt_recovery=False) as src, pikepdf.Pdf.open(sys.argv[2],attempt_recovery=False) as dst:
    assert not dst.get_warnings()
    assert len(dst.pages)==1
    for doc in [src,dst]:
        assert doc.Root.Extensions.HRBR.ExtensionLevel==9
        probe=doc.Root.HarborProbe
        assert probe.Array[4].objgen==doc.pages[0].Resources.objgen
        assert probe.Opaque.Filter==pikepdf.Name('/HarborPrivate')
    a,b=src.Root.HarborProbe,dst.Root.HarborProbe
    assert set(a.keys())==set(b.keys())
    assert bytes(a.Unicode16)==bytes(b.Unicode16)
    assert a.Opaque.read_raw_bytes()==b.Opaque.read_raw_bytes()
    assert src.pages[0].Resources.objgen!=dst.pages[0].Resources.objgen
    print(json.dumps(dict(font=str(b.Array[4].Font.F1.BaseFont),before=a.Array[4].objgen,after=b.Array[4].objgen,opaque=hashlib.sha256(b.Opaque.read_raw_bytes()).hexdigest())))`,
    join(fixtures,name),join(output,'extensions-rewritten.pdf')));
  assert.equal(externalProof.opaque,sha(original[3].data));
  const dangling=parse(Buffer.from(raw.toString('latin1').replace('/HarborProbe 8 0 R','/HarborProbe 8 7 R'),'latin1'));
  const blocked=query(dangling,'compilation',{mode:'full'});
  assert.equal(blocked.canCompile,false);
  assert.equal(blocked.blockers[0].code,'unresolved-reference');
  assert.match(blocked.blockers[0].message,/8 7/u);
  assert.throws(()=>compile(dangling,{mode:'full'}),/8 7/u);
  const {model}=ast;
  assert.ok(model.objects.get('9 0').value.data.length);
  const signed=get('pdf-32-embedded-rfc3161-timestamp.pdf');
  const frozen=parse(signed);
  const plan=query(frozen,'compilation',{mode:'full'});
  assert.ok(plan.signing && !plan.canCompile);
  assert.equal(plan.blockers[0].code,'signature');
  assert.throws(()=>compile(frozen,{mode:'full'}),/signature/u);
  assert.deepEqual(compile(frozen),signed);
  report('preservation',{name,rewrite:sha(full),externalProof,unresolved:blocked.blockers,source:sha(raw),output:sha(next),privateStream:sha(original[3].data),
    diagnostics:opaque.diagnostics,signature:sha(signed),blockers:plan.blockers});
});

test('PDF-K-022/027/061/070 repeated labels and independent physical placements have stable bounds',()=>{
  const long=parse(get('pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf'));
  const hits=query(long,'text',{label:'A'});
  assert.deepEqual(hits.candidatePages,[1,2]);
  assert.deepEqual(hits.items.map(i=>i.text),['Parcel 0001','Parcel 0002']);
  const objectCases=[];
  for (const [name,type] of [['pdf-57-canal-shared-image-occurrences.pdf','image'],
    ['pdf-84-shared-form-instance-resources.pdf','form']]) {
    const ast=parse(get(name));
    const all=query(ast,'objects',{page:1}).items.filter(i=>i.type===type);
    assert.equal(new Set(all.map(row=>row.occurrenceId)).size,all.length);
    if(type==='image'){
      assert.equal(all.length,2);
      for(const target of all){
        const again=query(ast,'objects',{page:1,rect:target.rect}).items.filter(i=>i.type===type);
        assert.deepEqual(again,[target]);
      }
    }else{
      // The page has /Contents [4 0 R 5 0 R 4 0 R]. Each call of Panel
      // includes a 16 by 16 Badge at (+73,+8), clipped by its own parent.
      assert.equal(all.length,4);
      for(const [i,x] of [[0,32],[2,178]]){
        const pair=all.slice(i,i+2);
        const [panel,badge]=pair;
        assert.deepEqual(pair.map(t=>[t.item.source.formName,t.item.source.streamIndex,t.rect]),[
          ['Panel',i,[x,162,x+94,230]],['Badge',i,[x+73,170,x+89,186]],
        ]);
        assert.deepEqual(badge.item.source.formPath.calls.map(c=>[c.nodeId,c.streamIndex]),[[panel.item.source.nodeId,i]]);
        const within=rect=>query(ast,'objects',{page:1,rect}).items.filter(t=>t.type===type);
        assert.deepEqual(within(panel.rect),pair);
        assert.deepEqual(within(badge.rect),pair);
        assert.deepEqual(within([x+2,164,x+10,172]),[panel]);
      }
    }
    assert.deepEqual(query(ast,'objects',{page:1,rect:[0,0,1,1]}).items,[]);
    objectCases.push({name,type,hits:all.map(i=>[i.occurrenceId,i.rect])});
  }
  report('regions',{candidates:hits.candidatePages,objectCases});
});

test('PDF-K-025/030/056/101/102/103/105 fragmented across streams, isolated damaged and empty pages, two columns',async()=>{
  const name='pdf-core-mokrew-k102-fragments-20261214-a62c.pdf';
  const s=session(name),ast=s.ast();
  const full=query(ast,'search',{query:'CANAL 42'});
  assert.deepEqual(full.items.map(i=>[i.page,i.parts.length]),[[1,1],[2,8],[3,3],[4,2]]);
  assert.deepEqual(full.unreadable,[5]);
  assert.deepEqual(full.emptyPages,[7]);
  assert.ok(!full.complete);
  for(const hit of full.items) {
    const group=query(ast,'paragraphs',{page:hit.page}).items;
    assert.equal(group.length,1);
    assert.equal(group[0].text,'CANAL 42');
    assert.equal(group[0].parts.map(p=>p.text).join(''),'CANAL 42');
    assert.deepEqual(group[0].parts.map(p=>p.selection.nodeId),hit.parts.map(p=>p.editTarget.nodeId));
    for(const part of hit.parts) assert.equal(query(ast,'node',{nodeId:part.editTarget.nodeId}).node.operands[0],part.text);
  }
  const chunks=[];
  let offset=0;
  do {
    const segment=query(ast,'search',{query:'CANAL 42',offset,limit:1});
    chunks.push(...segment.items);
    offset=segment.nextOffset;
  } while(offset);
  assert.deepEqual(chunks,full.items);
  const byColumn=query(ast,'text',{page:6});
  assert.deepEqual(byColumn.items.map(i=>i.text),['L1','L2','L3','R1','R2','R3']);
  const drawing=query(ast,'text',{page:6,order:'drawing'}).items.map(i=>i.text);
  assert.deepEqual(drawing,['L1','R1','L2','R2','L3','R3']);
  assert.deepEqual(query(ast,'text',{page:4,order:'drawing'}).items.map(i=>i.text),['42','CANAL ']);
  assert.ok(query(ast,'search',{page:1,query:'NOT PRESENT'}).complete);
  const aborted=AbortSignal.abort();
  assert.throws(()=>read(ast,{scope:'text'},{signal:aborted}),{name:'AbortError'});
  const previous=full.items[2].parts[2];
  s.apply({operation:'replaceText',pageNumber:3,target:previous.editTarget,text:'43'});
  assert.deepEqual(query(s.ast(),'search',{query:'CANAL 43'}).items.map(i=>i.page),[3]);
  s.undo();
  assert.equal(s.ast(),ast);
  s.redo();
  const saved=compile(s.ast());
  assert.deepEqual(query(parse(saved),'search',{query:'CANAL 42'}).items.map(i=>i.page),[1,2,4]);
  write('fragments.pdf',saved);
  const hashPages=external(String.raw`import hashlib,json,pymupdf,subprocess,sys
with pymupdf.open(sys.argv[1]) as doc:
    mu=[hashlib.sha256(doc[i].get_pixmap().samples).hexdigest() for i in range(4)]
    pop=[hashlib.sha256(subprocess.check_output(['pdftoppm','-singlefile','-r','72','-f',str(i+1),sys.argv[1]])).hexdigest() for i in range(4)]
    assert len(set(mu))==len(set(pop))==1
    print(json.dumps([mu,pop]))`,join(fixtures,name));
  report('fragments',{name,hits:full.items.map(i=>[i.page,i.parts.map(p=>p.selection.nodeId)]),
    errors:full.errors,empty:full.emptyPages,reading:byColumn.items.map(i=>i.text),drawing,hashes:JSON.parse(hashPages),saved:sha(saved)});
});

test('PDF-K-007 immutable file bytes, image and font programs, page geometry and object-reference indexes',async()=>{
  const audit=[];
  for (const [name,object] of [
    ['pdf-57-canal-shared-image-occurrences.pdf','7 0'],
    ['pdf-core-mokrew-k092-cjk-cid-20261214-a7d6.pdf','7 0'],
    [sample,'7 0']]) {
    const input=get(name),baseline=sha(input);
    const a=parse(input);
    const before=await project(a);
    const prior=field(a,'text');
    const stream=a.objectNodes.get(object).value;
    const digest=sha(stream.data);
    input.fill(0);
    a.model.originalBytes.fill(0);
    stream.data.fill(0);
    a.model.objects.get(object).value.data.subarray(1).fill(0);
    assert.throws(()=>a.model.objects.clear(),TypeError);
    assert.throws(()=>a.model.objectReferences.incoming.delete(object),TypeError);
    assert.throws(()=>a.model.xref.entries.set(object,{}),TypeError);
    assert.throws(()=>{a.pages[0].cropBox[0]=-700},TypeError);
    assert.throws(()=>{a.model.catalog.entries.Pages=null},TypeError);
    assert.equal(sha(a.baseModel.originalBytes),baseline);
    assert.equal(sha(stream.data),digest);
    assert.equal(sha(compile(a)),baseline);
    assert.deepEqual(await project(a),before);
    assert.deepEqual(field(a,'text'),prior);
    audit.push({name,baseline,digest});
  }
  report('immutability',{audit});
});

test('PDF-K-005/009/138 shared resource invalidation follows all page dependents, an instance change affects only its page',async()=>{
  const {applyPdfDocumentAstMutation:mutate}=await load('document/pdfDocumentAst');
  const {pdfAffectedPages:impact}=await load('document/pdfChangeImpact');
  const {deflateSync}=await import('node:zlib');
  const name='pdf-57-canal-shared-image-occurrences.pdf';
  const s=session(name),a=s.ast(),source=a.objectNodes.get('7 0');
  const {ref,value}=source;
  const payload=deflateSync(Buffer.alloc(100*60*3,171));
  const shared=mutate(a,{objects:[{ref,value:{...value,data:payload}}]});
  const changed=impact(a,shared,[{kind:'replace-object',objectNumber:7,generationNumber:0}]);
  assert.deepEqual(changed.map(p=>p.after),[1,2]);
  payload.fill(0);
  const all=compile(shared);
  const many=field(a,'objects').map(o=>o.item);
  assert.deepEqual(many.map(i=>i.pageNumber),[1,1,2]);
  const target=many[1];
  const intent={operation:'setImagePlacement',pageNumber:1,imageName:target.name,target:target.editTarget,
    ...target.editablePlacement,x:target.editablePlacement.x+10};
  const result=s.apply(intent);
  assert.deepEqual(result.affectedPages.map(p=>p.after),[1]);
  const stream=result.changes.find(i=>i.kind==='replace-object');
  assert.deepEqual(stream.before.incoming,[{ref:'3 0',path:['Contents','0']}]);
  assert.deepEqual(stream.after.incoming,stream.before.incoming);
  const placed=s.ast();
  const x=tree=>field(tree,'objects').map(i=>i.item.editablePlacement.x);
  assert.deepEqual(x(placed),[50,260,many[2].editablePlacement.x]);
  const single=compile(placed);
  assert.deepEqual(x(parse(single)),x(placed));
  s.undo();
  assert.equal(s.ast(),a);
  s.redo();
  assert.equal(s.ast(),placed);
  const remove=s.apply({...intent,operation:'deleteImage',target:field(placed,'objects')[1].item.editTarget});
  assert.deepEqual(remove.affectedPages.map(p=>p.after),[1]);
  assert.ok(remove.changes.some(c=>c.kind==='remove-operation' && c.before && !c.after));
  assert.ok(!remove.changes.some(c=>c.kind==='remove-object'));
  assert.deepEqual(x(s.ast()),[50,many[2].editablePlacement.x]);
  const removed=compile(s.ast());
  assert.deepEqual(x(parse(removed)),x(s.ast()));
  const files=[get(name),all,single,removed].map((bytes,i)=>{
    const name='shared-'+i+'.pdf';
    write(name,bytes);
    return join(output,name);
  });
  const verification=external(String.raw`import hashlib,pymupdf as f,sys,json
pages=[]
for path in sys.argv[1:]:
 with f.open(path) as doc:
    pages.append([hashlib.sha256(page.get_pixmap().samples).hexdigest() for page in doc])
assert all(a!=b for a,b in zip(pages[0],pages[1]))
assert pages[0][1]==pages[2][1]==pages[3][1]
assert len({row[0] for row in pages})==4
print(json.dumps(pages))`,...files);
  const {raster}=await import('./pdf-core-raster.mjs');
  const hashes=async ast=>Promise.all([1,2].map(async page=>sha(await raster(name,ast,page,1))));
  const projections=[];
  for(const [current,bytes] of [[a,get(name)],[shared,all],[placed,single],[s.ast(),removed]]){
    const warm=await hashes(current),cold=await hashes(parse(bytes));
    assert.deepEqual(warm,cold);
    projections.push(warm);
  }
  assert.notEqual(projections[0][1],projections[1][1]);
  for(const i of [2,3])assert.equal(projections[i][1],projections[0][1]);
  assert.equal(new Set(projections.map(row=>row[0])).size,4);
  const copy=s.apply({operation:'duplicatePage',pageNumber:1,position:3});
  const created=copy.changes.filter(c=>c.kind==='insert-object');
  assert.equal(created.length,2);
  assert.ok(created.every(c=>!c.before && c.after.incoming.length));
  assert.ok(copy.changes.some(c=>c.kind==='insert-operation' && !c.before && c.after));
  assert.ok(copy.changes.filter(c=>c.kind==='replace-object').every(c=>c.before && c.after));
  const copied=copy.pageRelations.find(c=>c.kind==='copy').to;
  const move=s.apply({operation:'movePage',pageNumber:3,position:1});
  assert.ok(move.pageRelations.some(c=>c.kind==='move' && c.from.nodeId===copied.nodeId && c.to.page===1));
  const drop=s.apply({operation:'deletePage',pageNumber:1});
  assert.ok(drop.pageRelations.some(c=>c.kind==='delete' && c.from.nodeId===copied.nodeId));
  assert.ok(drop.affectedPages.some(c=>c.pageId===copied.nodeId && c.after===undefined));
  const final=s.serialize();
  write('shared-final.pdf',final);
  s.close();
  assert.deepEqual(await hashes(parse(final)),projections[3]);
  report('impact',{name,changed,partial:result.affectedPages,removed:remove.affectedPages,pages:JSON.parse(verification),
    projections,changes:[result,remove,copy,move,drop].map(({changes,pageRelations,affectedPages})=>({changes,pageRelations,affectedPages}))});
});

test('PDF-K-128 fixed four-hit range plan rejects overlap, a stale node and a stale enclosing transaction',()=>{
  const s=session(),seed='RED TIDE, RED TIDE, RED TIDE';
  s.apply({operation:'appendText',pageNumber:1,text:seed,x:28,y:73});
  const base=s.ast();
  const matches=ast=>query(ast,'search',{query:'RED TIDE',page:1}).items.map(r=>r.parts[0]);
  const hits=matches(base);
  assert.equal(hits.length,4);
  assert.deepEqual(hits.map(p=>[p.start,p.end]),[[6,14],[0,8],[10,18],[20,28]]);
  const selected=[hits[1],hits[3]];
  const edits=selected.map(({start,end})=>({start,end,text:'ACCEPTED'}));
  const batch=(parts,target=selected[0].editTarget)=>({operation:'batch',edits:[
    {operation:'replaceText',pageNumber:1,target,flow:'inline',replacements:parts}]});
  const overlap=batch([edits[0],{start:6,end:9,text:'ERROR'}]);
  assert.throws(()=>s.apply(overlap));
  assert.equal(s.ast(),base);
  const stale=batch(edits);
  s.apply(change(base,'GOLD'));
  const changed=s.ast();
  assert.throws(()=>s.apply(stale),/stale|revision/iu);
  assert.throws(()=>s.apply({operation:'batch',edits:[change(changed,'BLUE'),...stale.edits]}));
  assert.equal(s.ast(),changed);
  assert.equal(s.cursor,2);
  assert.equal(text(changed)[1],line('GOLD'));
  s.undo();
  assert.equal(s.ast(),base);
  s.apply(stale);
  const expected=[text(base)[0],line('RED'),'ACCEPTED, RED TIDE, ACCEPTED'];
  assert.deepEqual(text(s.ast()),expected);
  assert.equal(matches(s.ast()).length,2);
  s.undo();
  assert.equal(matches(s.ast()).length,4);
  s.redo();
  const bytes=compile(s.ast());
  s.close();
  assert.deepEqual(text(parse(bytes)),expected);
  write('four-hits.pdf',bytes);
  report('four-hits',{hits,edits,expected,overlap:'rejected',stale:'rejected',hash:sha(bytes)});
});
