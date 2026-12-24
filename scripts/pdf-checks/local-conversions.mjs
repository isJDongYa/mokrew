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
import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { verifier, out, sample, save, setup, sha } from './support/runtime.mjs';
import {ready} from './support/views.mjs';

const check=(file,code)=>JSON.parse(execFileSync(verifier,['-c',
  'import json,sys\npath=sys.argv[1]\n'+code,file],{encoding:'utf8'}));
const exportFile=(ctx,content,filename)=>{
  const file=join(out,filename);
  writeFileSync(file,ctx.runtime.resources.bytes(content.resource),{flag:'wx'});
  return {file,digest:sha(readFileSync(file))};
};
const tables='pdf-84-tagged-and-ruled-table-conversion.pdf';
const joining='pdf-core-mokrew-k135-oblique-objects-20261214-25de.pdf';
const boundary='pdf-core-mokrew-k115-table-boundaries-20261214-63a9.pdf';

test('PDF-K-LOCAL-009 unsaved document headings remain editable in the actual Word package',()=>setup(async ctx=>{
  await ready(ctx,88,async({call,apply,q,status,path,name,source,saveAs,restored})=>{
    const first=async()=>(await q('text',{page:1})).items[0];
    const row=await first();
    const text='Harbor inspection';
    assert.equal(row.text,'Harbor operations');
    const verify=async()=>assert.equal((await first()).text,text);
    await apply({operation:'replaceText',pageNumber:1,target:row.editTarget,text});
    await verify();
    const before=await status();
    const {pdfOutput,content}=await call('preview',{view:'pdf-docx-conversion',pdfSource:'active',pages:[1,2]});
    assert.ok(before.dirty);
    assert.deepEqual(await status(),before);
    assert.equal(sha(readFileSync(path)),source);
    assert.equal(pdfOutput.origin.documentRevision,before.revision);
    const {digest,file}=exportFile(ctx,content,'KV-local-009.docx');
    const independent=check(file,`from docx import Document
d=Document(path)
paragraph=d.paragraphs[0]
run=paragraph.runs[0]
assert run.bold and run.font.size.pt==17 and paragraph.style.style_id=='Heading1'
assert paragraph.text=='Harbor inspection'
assert d.paragraphs[2].style.style_id=='Heading2'
assert not d.inline_shapes
print(json.dumps(dict(heading=paragraph.text,style=paragraph.style.style_id,pt=run.font.size.pt,count=len(d.paragraphs))))`);
    await restored(async()=>assert.equal((await first()).text,row.text),verify);
    const reopened=await saveAs('KV-local-009');await verify();
    save('KV-local-009',{name,source,pdfOutput,digest,report:content.report,independent,reopened});
  });
}));

test('PDF-K-LOCAL-010 preserve cell types and identify unresolved source geometry in the export diagnostic',()=>setup(async ctx=>{
  const {id}=await ctx.open(boundary);
  const ambiguous=(await ctx.query(id,'tables',{page:3})).tableWarnings.find(n=>n.code==='crosses-cell-boundary');
  const rect=ambiguous.parts[0].rect;
  assert.deepEqual(rect,[185,567,221,577]);
  const initial=await ctx.send('document.status',{id});
  const message=await ctx.send('document.preview',{id,view:'pdf-xlsx-conversion',pages:[2,3]}).then(()=>assert.fail('ambiguous conversion'),e=>e.message);
  assert.match(message,/第 3 页.*185, 567, 221, 577.*冲突/);
  assert.deepEqual(await ctx.send('document.status',{id}),initial);
  await ready(ctx,tables,async({call,status,source,name,path})=>{
    const before=await status();
    const {content,pdfOutput}=await call('preview',{view:'pdf-xlsx-conversion',pages:[1],pdfCellMode:'display'});
    const {file,digest}=exportFile(ctx,content,'KV-local-010.xlsx');
    assert.deepEqual(content.warnings,[]);
    const independent=check(file,`from openpyxl import load_workbook
b=load_workbook(path)
a,s=b.worksheets
assert sorted(map(str,a.merged_cells.ranges))==['A1:C1','A3:A4']
assert (a['B4'].value,a['B4'].data_type)==(37.5,'n') and (a['B3'].value,a['B3'].data_type)==(24,'n')
assert (a['C3'].value,a['C3'].data_type)==('0042','s') and (a['C4'].value,a['C4'].data_type)==('=2+3','s')
assert (s['B2'].value,s['B2'].data_type)==(5.25,'n')
print(json.dumps(dict(sheets=b.sheetnames,merges=sorted(map(str,a.merged_cells.ranges)),cells=[[c.coordinate,c.value,c.data_type] for c in (a['B4'],a['C3'],a['C4'],s['B2'])])))`);
    assert.deepEqual(await status(),before);
    assert.equal(sha(readFileSync(path)),source);
    save('KV-local-010',{name,source,digest,independent,pdfOutput,boundary,negative:sha(sample(boundary)),rect,message});
  });
}));

test('PDF-K-LOCAL-011 convert the mixed-size deck and disclose exactly which transformed objects became pictures',()=>setup(async ctx=>{
  await ready(ctx,82,async({call,status,source,name,path,apply,q,restored,saveAs})=>{
    const count=async()=>(await q('overview')).pageCount;
    assert.equal(await count(),2);
    const donor=sample(joining);
    await apply({operation:'importPages',dataBase64:donor.toString('base64'),pageNumbers:[1]});
    const verify=async()=>assert.equal(await count(),3);
    await verify();
    const before=await status();
    const {content,pdfOutput}=await call('preview',{view:'pdf-pptx-conversion',pages:[1,2,3],pdfLayout:'editable'});
    const {report}=content;
    assert.deepEqual([report.text,report.paths,report.rasterized.length],[3,5,3]);
    assert.deepEqual(report.rasterized.map(r=>r.reason),['affine-image','dashed-stroke','clip']);
    assert.ok(report.rasterized.every(r=>r.page===3&&r.bounds.width>0&&r.bounds.height>0));
    assert.deepEqual(report.omitted,[]);
    const {file,digest}=exportFile(ctx,content,'KV-local-011.pptx');
    const independent=check(file,`from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE as Kind
d=Presentation(path)
assert len(d.slides)==3
seen=[]
for slide in d.slides:
 rows=[]
 for s in slide.shapes:
  rows.append(dict(id=str(s.shape_id),text=getattr(s,'text',''),picture=s.shape_type==Kind.PICTURE,
    box=[s.left,s.top,s.width,s.height]))
 seen.append(rows)
assert [s[-1]['text'] for s in seen[:2]]==['Harbor north portrait','Harbor south landscape']
assert all(len(s)==3 and not any(x['picture'] for x in s) for s in seen[:2])
assert sum(x['picture'] for x in seen[2])==3
print(json.dumps(seen))`);
    for(const [index,slide] of independent.entries()){
      assert.deepEqual(slide.map(s=>s.id),report.objects.filter(r=>r.page===index+1).map(r=>r.shapeId));
    }
    assert.deepEqual(independent[2].filter(s=>s.picture).map(s=>s.box),report.rasterized.map(({bounds:b})=>[b.x,b.y,b.width,b.height]));
    assert.deepEqual(await status(),before);
    assert.equal(sha(readFileSync(path)),source);
    await restored(async()=>assert.equal(await count(),2),verify);
    const reopened=await saveAs('KV-local-011');await verify();
    save('KV-local-011',{name,source,joining,donorHash:sha(donor),digest,independent,pdfOutput,report,reopened});
  });
}));
