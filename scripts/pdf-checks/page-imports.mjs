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
import { compile, engine, fixtures, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:stage}=await engine('editing/pdfDocumentSession');
const target='pdf-49-canal-map-background-and-image-watermark.pdf';
const tagged='pdf-67-native-accessible-reading.pdf';
const repeated='pdf-53-harbor-tagged-page-duplication.pdf';
const manifest='pdf-84-tagged-and-ruled-table-conversion.pdf';
const inspect=(src,...args)=>JSON.parse(execFileSync(verifier,
  ['-c','import sys,pikepdf,json,pymupdf\n'+src,...args],{encoding:'utf8'}));
const bytes=(name,pages=[1])=>({operation:'importPages',dataBase64:sample(name).toString('base64'),pageNumbers:pages});
function apply(s,edit){
  const a=s.ast(),expected=stage(a,edit);
  assert.equal(s.ast(),a);
  s.apply(edit);
  const b=s.ast();
  assert.deepEqual(b.pages.map(p=>p.pageRef),expected.pages.map(p=>p.pageRef));
  assert.notEqual(b,a);
  s.undo();assert.equal(s.ast(),a);
  s.redo();assert.equal(s.ast(),b);
  return b;
}
function persist(s,name) {
  const file=join(out,name+'.pdf');
  const buffer=compile(s.ast());
  writeFileSync(file,buffer);s.close();
  const ast=parse(readFileSync(file));
  assert.deepEqual(ast.model.objectReferences.unresolved,[]);
  return {file,ast,digest:sha(buffer)};
}

test('PDF-K-145/149 import twice, remap table IDs, parent keys, OBJR and AcroForm without the source',()=>{
  const s=open(target,sample(target));
  for(let i=0;i<2;i++)apply(s,bytes(tagged));
  const {file,ast,digest}=persist(s,'double-tagged');
  assert.equal(ast.pages.length,5);
  const fields=read(ast,{scope:'fields'}).items;
  assert.deepEqual(fields.map(x=>x.name),['manifestRef','manifestRef (2)']);
  const proof=inspect(`with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 root=d.Root.StructTreeRoot
 ids=root.IDTree.Names
 names={str(ids[i]):ids[i+1] for i in range(0,len(ids),2)}
 assert len(names)==4
 nums=root.ParentTree.Nums
 tree=dict(zip(list(nums)[::2],list(nums)[1::2]))
 assert len(tree)==4 and root.ParentTreeNextKey==4
 assert str(root.RoleMap.Lead)=='/H1'
 summary=[]
 for i,p in enumerate(list(d.pages)[3:]):
  w=p.Annots[0]
  assert w.objgen==d.Root.AcroForm.Fields[i].objgen and str(w.V)=='RUN-67'
  assert w.P.objgen==p.objgen
  form=tree[w.StructParent]
  assert form.Pg.objgen==p.objgen and form.K.Obj.objgen==w.objgen and form.K.Pg.objgen==p.objgen
  parents=tree[p.StructParents]
  assert len(parents)==9 and all(v.Pg.objgen==p.objgen for v in parents)
  assert all(v.K==i for i,v in enumerate(parents))
  header=[str(h.ID) for h in list(parents)[5:7]]
  for j,name in enumerate(header):
   assert names[name].objgen==parents[5+j].objgen
   assert str(parents[7+j].A.Headers[0])==name
  summary.append([p.objgen,w.objgen,str(w.T),header])
with pymupdf.open(sys.argv[2]) as src,pymupdf.open(sys.argv[1]) as out:
 for p in list(out)[3:]:
  assert p.get_pixmap().samples==src[0].get_pixmap().samples
  assert p.get_text()==src[0].get_text()
print(json.dumps(summary))`,file,join(fixtures,tagged));
  save('tagged-forms',{tagged,target,proof,digest});
});

test('PDF-K-149 duplicate and remove the original, import a colliding namespace, audit all reachable page bindings',()=>{
  const s=open(repeated,sample(repeated));
  const removed=s.ast().pages[0].pageRef.objectNumber;
  apply(s,{operation:'duplicatePage',pageNumber:1,position:3});
  apply(s,{operation:'deletePage',pageNumber:1});
  apply(s,bytes(repeated));
  const {file,ast,digest}=persist(s,'copy-delete-import');
  const marks=ast.pages.map(p=>p.dict.entries.StructParents);
  assert.deepEqual(marks,[6,7,8]);
  const proof=inspect(`with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
 root=d.Root.StructTreeRoot
 nums=list(root.ParentTree.Nums)
 parents=dict(zip(nums[::2],nums[1::2]))
 pages={p.objgen for p in d.pages}
 assert (int(sys.argv[3]),0) not in pages
 assert set(parents)=={6,7,8}
 visited=set()
 def check(node,owner):
  if isinstance(node,pikepdf.Array):
   for child in node:check(child,owner)
   return
  if not isinstance(node,pikepdf.Dictionary):return
  if '/Pg' in node:assert node.Pg.objgen in pages,node.Pg.objgen
  if str(node.get('/Type'))!='/StructElem':return
  assert node.P.objgen==owner.objgen
  assert node.objgen not in visited
  visited.add(node.objgen)
  check(node.K,node)
 check(root.K,root)
 for p in d.pages:
  rows=parents[p.StructParents]
  for k,node in enumerate(rows):
   if node is None:continue
   assert node.objgen in visited and node.Pg.objgen==p.objgen
   val=node.K[0] if isinstance(node.K,pikepdf.Array) else node.K
   if isinstance(val,pikepdf.Dictionary):
    assert val.Pg.objgen==p.objgen
    val=val.MCID
   assert val==k
with pymupdf.open(sys.argv[2]) as src,pymupdf.open(sys.argv[1]) as out:
 for p,index in zip(out,[1,0,0]):
  assert p.get_text()==src[index].get_text()
  assert p.get_pixmap().samples==src[index].get_pixmap().samples
print(json.dumps(sorted(visited)))`,file,join(fixtures,repeated),String(removed));
  save('tagged-copy',{repeated,digest,marks,proof});
});

test('PDF-K-145 freeze the chosen active or saved tree across preview, commit, source close and target reopen',()=>setup(async ctx=>{
  const dest=await ctx.open(target),source=await ctx.open(manifest);
  const status=id=>ctx.send('document.status',{id});
  const revision=async id=>(await status(id)).revision;
  const title=async(id,page=1)=>(await ctx.query(id,'text',{page})).items[0];
  const prior=await status(source.id);
  const original=await title(source.id);
  assert.equal(original.text,'Harbor manifest');
  await ctx.tool('document_edit',{id:source.id,revision:prior.revision,edit:{operation:'replaceText',
    target:original.editTarget,text:'Harbor bulletin',pageNumber:1}});
  const current=await status(source.id);
  const version=(await ctx.query(source.id,'text',{page:1})).revision;
  const capture=(kind,params)=>({operation:'importPages',pageNumbers:[1],source:{id:source.id,kind,...params}});
  const command=async edit=>({id:dest.id,revision:await revision(dest.id),edit});
  const preview=async edit=>(await ctx.tool('document_edit',{...await command(edit),previewOnly:true})).content;
  const initial=await status(dest.id);
  await assert.rejects(preview(capture('active',{revision:prior.revision})),/版本/);
  await assert.rejects(preview(capture('saved',{version:'stale'})),/版本/);
  await assert.rejects(preview({...bytes(tagged),...capture('active',{revision:current.revision})}),/来源/);
  await assert.rejects(ctx.send('document.preview',{id:source.id,view:'pdf-import-source'}),/仅供导入/);
  assert.deepEqual(await status(dest.id),initial);
  const live=capture('active',{revision:current.revision});
  const disk=capture('saved',{version:current.version});
  const first=await preview(live);
  const relation=first.pageRelations.find(row=>row.kind==='import');
  assert.equal(relation.from.revision,version);
  assert.equal(relation.from.documentId,(await ctx.query(source.id,'text',{page:1})).documentId);
  assert.deepEqual(await status(dest.id),initial);
  await ctx.tool('document_edit',await command(live));
  assert.equal((await title(dest.id,4)).text,'Harbor bulletin');
  await assert.rejects(ctx.tool('document_edit',{id:dest.id,revision:initial.revision,edit:disk}),/版本/u);
  const second=await preview(disk);
  await ctx.send('document.pdfEdit',await command(disk));
  assert.equal((await title(dest.id,5)).text,'Harbor manifest');
  assert.deepEqual(readFileSync(source.path),sample(manifest));
  await ctx.send('document.discard',{id:source.id});
  for (const direction of ['undo','undo','redo','redo'])await ctx.send('document.command',{id:dest.id,direction});
  assert.equal((await title(dest.id,4)).text,'Harbor bulletin');
  assert.equal((await title(dest.id,5)).text,'Harbor manifest');
  await ctx.send('document.save',{id:dest.id});
  await ctx.send('document.discard',{id:dest.id});
  const reopened=await ctx.send('document.open',{path:dest.path,editor:true});
  assert.equal((await title(reopened.id,4)).text,'Harbor bulletin');
  assert.equal((await title(reopened.id,5)).text,'Harbor manifest');
  const actual=readFileSync(dest.path);
  writeFileSync(join(out,'active-saved.pdf'),actual);
  const proof=inspect(`with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
 assert len(d.pages)==5
 assert d.pages[3].StructParents!=d.pages[4].StructParents
with pymupdf.open(sys.argv[1]) as d:
 titles=[next(line for line in p.get_text().splitlines() if line.startswith('Harbor ')) for p in list(d)[3:]]
 assert 'Harbor manifest' not in d[3].get_text() and 'Harbor bulletin' not in d[4].get_text()
 assert titles==['Harbor bulletin','Harbor manifest']
 print(json.dumps(titles))`,dest.path);
  save('sources',{manifest,target,first,second,proof,sha:sha(actual)});
}));

const form17='pdf-17-field-data-and-flatten.pdf';
const art='pdf-06-vector-color-and-fonts.pdf';
const anchors=[{operation:'addLinkAnnotation',pageNumber:1,x:12,y:12,width:70,height:18,target:{kind:'page',pageNumber:2}},{operation:'addOutlineItem',title:'Settlement',pageNumber:2,parentOutlineId:null},{operation:'addNamedDestination',name:'detail',pageNumber:2,fit:'XYZ',parameters:[45,510,1]},{operation:'setPageLabelRange',pageNumber:2,style:'D',start:15,prefix:'Inv-'}];
const {pdfReplacementImpact}=await engine('editing/pdfPageImport');
test('PDF-K-146 keep page identity, named target, outline, incoming link and fields with explicit annotation policy',()=>{
  const review=[];
  for(const replacementPolicy of ['retain','fields']){
    const s=open(form17,sample(form17));
    apply(s,{operation:'batch',edits:anchors});
    const before=s.ast(),old=before.pages[1].pageRef;
    const replace={...bytes(art),replacePage:2};
    assert.throws(()=>s.apply(replace),e=>/策略/u.test(e.message)&&e.impact.widgets.length===3);
    assert.throws(()=>s.apply({...bytes('pdf-47-viewport-physical-scale.pdf',[3]),replacePage:2,replacementPolicy}),/尺寸/u);
    assert.equal(s.ast(),before);
    const impact=pdfReplacementImpact(before.model,2,replacementPolicy).impact;
    assert.deepEqual(impact.anchors.map(a=>a.kind),['named','outline','link']);
    assert.equal(impact.label,'Inv-15');
    assert.deepEqual(impact.fields,['intake.manifestRef','intake.route','labels']);
    assert.deepEqual(impact.linked,['47 0']);
    assert.deepEqual(impact.removed,replacementPolicy==='retain'?[]:['49 0']);
    const next=apply(s,{...replace,replacementPolicy});
    assert.deepEqual(next.pages[1].pageRef,old);
    const {file,ast,digest}=persist(s,'policy-'+replacementPolicy);
    assert.equal(read(ast,{scope:'annotations',page:2}).items.length,replacementPolicy==='retain'?5:4);
    assert.deepEqual(read(ast,{scope:'fields'}).items.map(f=>[f.name,f.value]),read(before,{scope:'fields'}).items.map(f=>[f.name,f.value]));
    const proof=inspect(`with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
 page=d.pages[1]
 assert page.objgen==(13,0)
 assert d.Root.Outlines.First.Dest[0].objgen==page.objgen
 names=d.Root.Names.Dests.Names
 assert str(names[0])=='detail'
 dest=names[1]
 if isinstance(dest,pikepdf.Dictionary):dest=dest.D
 assert dest[0].objgen==page.objgen and list(dest)[2:]==[45,510,1]
 link=d.pages[0].Annots[-1]
 assert link.get('/Dest',link.get('/A',{}).get('/D'))[0].objgen==page.objgen
 ids=[a.objgen[0] for a in page.Annots]
 assert ids==([11,14,47,49,51] if sys.argv[2]=='retain' else [11,14,47,51])
 assert d.get_object((53,0)).K.Obj.objgen==(47,0)
 assert all(a.P.objgen==page.objgen for a in page.Annots)
with pymupdf.open(sys.argv[1]) as d,pymupdf.open(sys.argv[3]) as src:
 assert d[1].get_label()=='Inv-15'
 assert d[1].get_pixmap(annots=False).samples==src[0].get_pixmap(annots=False).samples
print(json.dumps(ids))`,file,replacementPolicy,join(fixtures,art));
    review.push({impact,digest,proof});save('page-replacements',review);
  }
});

test('PDF-K-145/147 retain both article beads or reject omitted page dependencies without touching the target',()=>{
  const catalog='pdf-46-harbor-tagged-catalog.pdf';
  const s=open(target,sample(target)),start=s.ast();
  assert.throws(()=>s.apply(bytes(catalog)),/未选中/u);
  assert.equal(s.ast(),start);
  apply(s,bytes(catalog,[1,2]));
  const {file,digest}=persist(s,'article');
  const result=inspect(`with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 assert len(d.Root.Threads)==1
 t=d.Root.Threads[0]
 a,b=d.pages[3].B[0],d.pages[4].B[0]
 assert t.F.objgen==a.objgen and a.T.objgen==t.objgen and a.N.objgen==b.objgen and b.N.objgen==a.objgen
 assert a.P.objgen==d.pages[3].objgen and b.P.objgen==d.pages[4].objgen
 print(json.dumps([t.objgen,a.objgen,b.objgen]))`,file);
  save('article',{catalog,result,digest});
});
