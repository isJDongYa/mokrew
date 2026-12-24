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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const examples=[
  ['pdf-11-native-presentation.pdf','text',1,6,2,0],
  ['pdf-84-tagged-and-ruled-table-conversion.pdf','lines',1,21,8,0],
  ['pdf-20-scanned-registration-and-ocr.pdf','mixed',3,2,0,1],
  ['pdf-core-mokrew-k135-oblique-objects-20261214-25de.pdf','layers',1,1,1,0],
];
test('PDF-K-205 z-order, native shapes and images, clipped and affine fallback regions',()=>setup(async({open,send,runtime})=>{
  const records=[];
  for(const [name,dest,page,text,paths,pictures] of examples){
    const {id,path}=await open(name);
    const request={id,view:'pdf-pptx-conversion',pages:[page],pdfLayout:'editable'};
    const {content,pdfOutput}=await send('document.preview',request);
    const {report,slides}=content;
    assert.deepEqual([report.mode,report.text,report.paths,report.pictures],['editable',text,paths,pictures]);
    assert.deepEqual(report.omitted,[]);
    const sequence=report.objects.map(o=>o.index);
    assert.deepEqual(sequence,[...sequence].sort((a,b)=>a-b));
    assert.deepEqual(slides[0].model.elements.map(r=>r.id),report.objects.map(o=>o.shapeId));
    assert.equal(pdfOutput.origin.kind,'active');
    for(const {resource} of slides[0].media)assert.ok(runtime.resources.bytes(resource).length>80);
    if(dest==='layers'){
      assert.deepEqual(report.rasterized.map(r=>r.reason),['affine-image','dashed-stroke','clip']);
      assert.ok(report.rasterized.every(({bounds:b})=>b.width<content.dimensions.width/2&&b.height<content.dimensions.height/2));
    }else assert.equal(report.rasterized.length,0);
    if(dest==='text')await assert.rejects(send('document.preview',{...request,pdfLayout:'unsupported'}),/可编辑对象/);
    const file=join(out,dest+'.pptx');
    writeFileSync(file,runtime.resources.bytes(content.resource),{flag:'wx'});
    assert.deepEqual(readFileSync(path),sample(name));
    records.push({name,page,source:sha(sample(name)),dest,digest:sha(readFileSync(file)),report});
  }
  const oracle=execFileSync(verifier,['-c',`
import sys,json,io
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE as Kind
from pathlib import Path
from PIL import Image
folder=Path(sys.argv[1])
def shapes(name):
    return list(Presentation(folder/(name+'.pptx')).slides[0].shapes)
s=shapes('text')
assert len(s)==8 and [x.shape_type for x in s]==[Kind.AUTO_SHAPE]*2+[Kind.TEXT_BOX]*6
assert s[2].text=='Quay lift briefing' and str(s[2].text_frame.paragraphs[0].runs[0].font.color.rgb)=='FFFFFF'
assert [s[1].left,s[1].top,s[1].width,s[1].height]==[28*12700,33*12700,454*12700,185*12700]
t=shapes('lines')
assert sum(x.shape_type==Kind.LINE for x in t)==8
assert t[0].text=='Inspection ledger' and t[1].text=='Harbor manifest'
i=shapes('mixed')
assert i[0].shape_type==Kind.PICTURE and i[1].text=='Native manifest CARNATION'
assert [i[0].left,i[0].top,i[0].width,i[0].height]==[44*12700,102*12700,524*12700,620*12700]
z=shapes('layers')
assert z[0].text=='NEIGHBOR' and sum(x.shape_type==Kind.PICTURE for x in z)==3
assert all(x.top>z[0].top+z[0].height for x in z[1:4])
assert Image.open(io.BytesIO(z[1].image.blob)).convert('RGBA').getchannel('A').getextrema()==(0,255)
print(json.dumps(dict(text=[x.text for x in s],names=[x.name for x in z],image=i[0].image.size)))
`,out],{encoding:'utf8'});
  save('slides',{records,independent:JSON.parse(oracle)});
}));
