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
import {buildId} from '../document-check.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { compile, engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const name='arch07-R417-6664a25f.pdf';
const bytes=sample(name);
const report={name,original:sha(bytes),build:buildId(),tests:[]};
const list=ast=>read(ast,{scope:'annotations',page:1,lastPage:1}).items.map(v=>v.annotation);
const remove=a=>({kind:'pdf.deleteAnnotation',pageNumber:1,annotationId:a.id});
const editor=open(name,bytes);
const text=read(editor.ast(),{scope:'text',page:1,glyphDetails:true}).items[1];
assert.equal(text.text.slice(0,7),'CONTROL');
const x=text.x,y=text.y,h=text.height;
const r=x+text.advances.slice(0,6).reduce((total,a)=>total+a[2],0);
const quadPoints=[x,y+h,r,y+h,x,y,r,y];
const markup={kind:'pdf.addTextMarkupAnnotation',pageNumber:1,markupType:'Highlight',quadPoints,text:'CONTRO'};
editor.apply(markup);
const [highlight]=list(editor.ast());
editor.apply({kind:'pdf.addPopupAnnotation',pageNumber:1,parentAnnotationId:highlight.id,
  x:245,y:450,width:136,height:56,open:false});
function pair(ast){
  const items=list(ast);
  const mark=items.find(row=>row.subtype==='Highlight'),popup=items.find(row=>row.subtype==='Popup');
  assert.equal(items.length,2);
  assert.equal(mark.popupRef,popup.ref);
  assert.equal(popup.parentRef,mark.ref);
  assert.equal(mark.contents,'CONTRO');
  assert.equal(mark.quadPoints.length,8);
  assert.ok(mark.quadPoints.every((f,n)=>Math.abs(f-quadPoints[n])<1e-4));
  return {mark,popup};
}
const active=editor.ast();
report.created=pair(active);
const source=compile(active);
writeFileSync(join(out,'pair.pdf'),source);
assert.deepEqual(pair(parse(source)),report.created);
const cases=['indirect','shared','foreign','locked','reply','unrelated','unpaired','duplicate','sibling'];
execFileSync(verifier,['-c',String.raw`
import sys,pikepdf as pdf
from pathlib import Path
root=Path(sys.argv[1])
for case in sys.argv[2:]:
    with pdf.Pdf.open(root/'pair.pdf') as doc:
        p=doc.pages[0]
        m,w=p.Annots
        assert m.Popup.objgen==w.objgen and w.Parent.objgen==m.objgen
        if case=='indirect': p.Annots=doc.make_indirect(p.Annots)
        if case=='duplicate': p.Annots.append(m)
        if case=='locked': w.F=128
        if case=='reply':
            p.Annots.append(doc.make_indirect(pdf.Dictionary(Type=pdf.Name.Annot,Subtype=pdf.Name.Text,Rect=[0,0,12,12],IRT=m)))
        if case=='shared':
            doc.add_blank_page().Annots=pdf.Array([w])
        if case=='foreign': w.P=doc.add_blank_page().obj
        if case=='unrelated': m.Other=w
        if case=='unpaired': del w.Parent
        if case=='sibling':
            p.Annots.append(doc.make_indirect(pdf.Dictionary(Type=pdf.Name.Annot,Subtype=pdf.Name.Text,Rect=[0,0,12,12],Contents='Independent')))
        doc.save(root/(case+'.pdf'))
`,out,...cases]);
for(const key of ['pair',...cases,'popup-only']){
  const input=key==='popup-only'?source:readFileSync(join(out,key+'.pdf'));
  const current=open(name,input),before=current.ast();
  const prior=list(before);
  const entry={key,input:sha(input),before:prior.map(item=>item.id)};
  const target=prior.find(item=>item.subtype===(key==='popup-only'?'Popup':'Highlight'));
  if(['pair','indirect','popup-only','sibling'].includes(key)){
    current.apply(remove(target));
    const deleted=current.ast();
    const check=ast=>{
      const items=list(ast);
      if(key==='popup-only'){
        assert.deepEqual(items.map(i=>i.subtype),['Highlight']);
        assert.equal(items[0].popupRef,undefined);
      }else if(key==='sibling')assert.deepEqual(items.map(i=>i.contents),['Independent']);
      else assert.deepEqual(items,[]);
    };
    check(deleted);
    current.undo();assert.equal(current.ast(),before);
    assert.deepEqual(list(current.ast()),prior);
    current.redo();assert.equal(current.ast(),deleted);
    entry.outputs=[];
    for(const mode of ['incremental','full']){
      const data=compile(deleted,{mode}),file=key+'-'+mode+'.pdf';
      writeFileSync(join(out,file),data);
      const reopened=parse(readFileSync(join(out,file)));
      check(reopened);
      assert.deepEqual(read(reopened,{scope:'text',page:1}).items.map(t=>t.text),['ALPHA 417','CONTROL  /  Native page text']);
      entry.outputs.push({mode,file,sha:sha(data),annotations:list(reopened).map(t=>t.subtype)});
    }
  }else{
    assert.throws(()=>current.apply(remove(target)),e=>{
      assert.match(e.message,/outside its page|锁定/u);
      entry.denial=e.message;
      return true;
    });
    assert.equal(current.ast(),before);
    assert.equal(sha(compile(before)),entry.input);
    assert.deepEqual(list(before),prior);
  }
  report.tests.push(entry);
  save('relationships',report);
  console.log(key,entry.denial?'blocked':'verified');
}
assert.equal(sha(bytes),sha(sample(name)));
