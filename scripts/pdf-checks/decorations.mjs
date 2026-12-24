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
import { out, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
const file='pdf-48-canal-issue-copy-page-decoration.pdf';
test('PDF-K-150 identical native body and two watermark groups, fixed Bates and a flowing printed folio independent of page labels',()=>setup(async({open,send,tool,query})=>{
  let {id,path}=await open(file);
  const initial=sha(sample(file));
  const state=()=>send('document.status',{id});
  const snapshot=async count=>{
    const pages=[];
    const labels=(await query(id,'overview')).pages;
    for(let page=1;page<=count;page++){
      const info=await query(id,'page',{page});
      const tags=info.decorations??[];
      const text=(await query(id,'text',{page,order:'drawing',limit:100})).items;
      const marks=Object.fromEntries(tags.map(t=>[t.decoration.id,t.text]));
      assert.equal(Object.keys(marks).length,tags.length);
      pages.push({label:labels[page-1].label,marks,draft:text.filter(t=>t.text==='DRAFT').length,
        body:text.filter(t=>t.text==='DRAFT'&&t.fontSize===13).length});
    }
    return pages;
  };
  const transact=async(edit,count,beforeCount,label)=>{
    const prior=await snapshot(beforeCount);
    const start=readFileSync(path);
    await tool('document_edit',{id,revision:(await state()).revision,edit});
    const staged=await snapshot(count);
    await send('document.command',{id,direction:'undo'});
    assert.deepEqual(await snapshot(beforeCount),prior);
    await send('document.command',{id,direction:'redo'});
    assert.deepEqual(await snapshot(count),staged);
    assert.deepEqual(readFileSync(path),start);
    await send('document.save',{id});
    await send('document.discard',{id});
    const fresh=await send('document.open',{path,editor:true});
    assert.notEqual(fresh.id,id);id=fresh.id;
    await send('document.mode',{id,edit:true});
    assert.deepEqual(await snapshot(count),staged);
    writeFileSync(join(out,label+'.pdf'),readFileSync(path));
    return staged;
  };
  const stamp=(pageNumber,group,text)=>({operation:'appendText',pageNumber,x:32,y:group==='audit'?80:112,
    fontSize:20,rotationDegrees:22,opacity:.55,text,decoration:{role:'watermark',id:group}});
  const edits=[{operation:'setPageLabelRange',pageNumber:1,style:'D',prefix:'Sheet-',start:31}];
  for(const pageNumber of [1,2,3]){
    const line=(text,y,decoration)=>({operation:'appendText',pageNumber,x:36,y,text,fontSize:11,decoration});
    edits.push({operation:'appendText',pageNumber,x:42,y:160,fontSize:13,text:'DRAFT'},stamp(pageNumber,'audit','DRAFT'),
      stamp(pageNumber,'notes','DRAFT'),line('Header',190,{role:'header',id:'top'}),
      line('Footer',16,{role:'footer',id:'bottom'}),
      line('Case-00'+pageNumber,56,{role:'bates',id:'serial'}),
      line('Page '+(pageNumber+8),30,{role:'page-number',id:'folio',policy:'sequence',prefix:'Page ',start:9}));
  }
  const first=await transact({operation:'batch',edits},3,3,'initial');
  assert.deepEqual(first.map(p=>p.draft),[3,3,3]);
  const marked=await transact({operation:'batch',edits:[1,3].map(page=>stamp(page,'audit','REVIEW'))},3,3,'odd');
  assert.deepEqual(marked.map(p=>p.draft),[2,3,2]);
  assert.deepEqual(marked.map(p=>p.body),[1,1,1]);
  assert.deepEqual(marked.map(p=>p.marks.audit),['REVIEW','DRAFT','REVIEW']);
  assert.ok(marked.every(p=>p.marks.notes==='DRAFT'&&p.marks.top==='Header'&&p.marks.bottom==='Footer'));
  const inserted=await transact({operation:'insertBlankPage',position:2,width:480,height:500},4,3,'inserted');
  assert.deepEqual(inserted.map(p=>p.marks.folio),['Page 9','Page 10','Page 11','Page 12']);
  assert.deepEqual(inserted.map(p=>p.label),['Sheet-31','Sheet-32','Sheet-33','Sheet-34']);
  assert.deepEqual(inserted.map(p=>p.marks.serial),['Case-001',undefined,'Case-002','Case-003']);
  assert.deepEqual(inserted.map(p=>p.marks.audit),['REVIEW',undefined,'DRAFT','REVIEW']);
  const independent=JSON.parse(execFileSync(verifier,['-c',`import pypdf,sys,pikepdf,json
d=pypdf.PdfReader(sys.argv[1])
assert d.page_labels==['Sheet-31','Sheet-32','Sheet-33','Sheet-34']
with pikepdf.open(sys.argv[1],attempt_recovery=False) as doc:
    assert not doc.check_pdf_syntax()
    for i,p in enumerate(doc.pages):
        t=d.pages[i].extract_text()
        assert t.count('DRAFT')==[2,0,3,2][i] and t.count('REVIEW')==[1,0,0,1][i] and ('Page '+str(i+9)) in t
        ops=pikepdf.parse_content_stream(p)
        assert len([1 for a,o in ops if str(o)=='BDC' and str(a[0])=='/Artifact' and '/MokrewGroup' in a[1]])==[6,1,6,6][i]
print(json.dumps(d.page_labels))`,path]));
  assert.equal(sha(sample(file)),initial);
  save('decorations',{file,first,marked,inserted,independent,source:sha(sample(file)),output:sha(readFileSync(path))});
}));
