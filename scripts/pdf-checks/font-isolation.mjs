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
import { engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { raster } from './support/raster.mjs';
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const file='pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf';
const query=(ast,page=1)=>read(ast,{scope:'text',page,fontDiagnostics:true,glyphDetails:true}).items;
const program=row=>row.fontDiagnostics.program;
test('PDF-K-083 TrueType CID, OpenType CFF, raw CFF, Type 1 and Type 3 use the actual owning resource',async()=>{
  const results=[];
  for(const [name,text,slot,format] of [
    ['pdf-60-native-cid-vertical-and-cff-fonts.pdf','Ω字🚀�','FontFile2','TrueType'],
    ['pdf-60-native-cid-vertical-and-cff-fonts.pdf','AB','FontFile3','CFF'],
    ['pdf-60-native-cid-vertical-and-cff-fonts.pdf','BA','FontFile3','CFF'],
    ['pdf-63-legacy-type1-outline-font.pdf','TYPE ONE','FontFile','Type1'],
    ['pdf-62-native-font-substitution-and-skew.pdf','AB',null,'Type3']
  ]) {
    const a=parse(sample(name));
    const row=query(a).find(r=>r.text===text);
    if(slot) {
      assert.equal(program(row).slot,slot);
      assert.equal(program(row).format,format);
      assert.equal(row.fontDiagnostics.match,'embedded');
      const [objectNumber,generationNumber]=program(row).sourceRef;
      assert.equal(read(a,{scope:'object',objectNumber,generationNumber}).value.kind,'stream');
    } else assert.equal(row.fontDiagnostics.match,'type3');
    results.push({name,text,diagnostics:row.fontDiagnostics});
  }
  save('formats',results);
});
test('PDF-K-083 two same-name subsets in one file, separate files with identical object IDs and sibling direct fonts, localized damage',async()=>{
  const originals=sample(file);
  execFileSync(verifier,['-c',`
import pikepdf as p,sys,io
from pathlib import Path
out=Path(sys.argv[1])
payload=sys.stdin.buffer.read()
doc=p.open(io.BytesIO(payload))
for i,page in enumerate(doc.pages):
 child=p.new()
 child.pages.append(page)
 child.save(out/(str(i)+'.pdf'))
forms=[]
for page in doc.pages:
 form=doc.make_stream(page.Contents[0].read_bytes())
 form.BBox=page.MediaBox
 form.Type=p.Name.XObject
 form.Subtype=p.Name.Form
 font=page.Resources.Font.LocalCN
 form.Resources=p.Dictionary(Font=p.Dictionary(LocalCN=p.Dictionary(font)))
 forms.append(form)
doc.pages[0].Resources=p.Dictionary(XObject=p.Dictionary(A=forms[0],B=forms[1]))
doc.pages[0].Contents=doc.make_stream(b'q /A Do Q q 1 0 0 1 0 -44 cm /B Do Q')
doc.save(out/'forms.pdf')
doc=p.open(io.BytesIO(payload))
doc.pages[0].Resources.Font.LocalCN.DescendantFonts[0].FontDescriptor.FontFile2.write(b'bad font program')
doc.save(out/'broken.pdf')
`,out],{input:originals});
  const get=name=>readFileSync(join(out,name+'.pdf'));
  const [a,b]=['0','1'].map(n=>parse(get(n)));
  const one=parse(originals);
  const first=query(a)[0],second=query(b)[0];
  assert.equal(first.fontDiagnostics.requested,second.fontDiagnostics.requested);
  assert.equal(first.fontDiagnostics.fontResource,second.fontDiagnostics.fontResource);
  assert.deepEqual(first.sourceCodes.map(c=>c.hex),second.sourceCodes.map(c=>c.hex));
  assert.notEqual(first.fontDiagnostics.sha256,second.fontDiagnostics.sha256);
  assert.deepEqual([first.text,second.text],['北京','王明']);
  const control=async(ast,page=1)=>sha(await raster('same.pdf',ast,page,2));
  const pixels=[await control(a),await control(b)];
  assert.notEqual(pixels[0],pixels[1]);
  for(const i of [1,0,1,0]){
    const ast=i?b:a;
    assert.deepEqual(query(ast)[0],i?second:first);
    assert.equal(await control(one,i+1),pixels[i]);
    assert.equal(await control(ast),pixels[i]);
  }
  const forms=query(parse(get('forms')));
  assert.deepEqual(forms.map(r=>r.text),['北京','王明']);
  const session=open(file,get('broken'));
  const row=query(session.ast())[0],other=query(session.ast(),2)[0];
  assert.equal(row.text,'北京');
  assert.ok(program(row).issue);
  assert.equal(row.reason,'unreadable-font-program');
  assert.ok(!row.editTarget);
  assert.ok(row.astSelection.nodeId);
  assert.equal(other.text,'王明');
  assert.ok(other.editTarget);
  assert.equal(other.fontDiagnostics.sha256,second.fontDiagnostics.sha256);
  assert.equal(await control(session.ast(),2),pixels[1]);
  save('same-name',{source:sha(originals),first,second,pixels,forms:forms.map(r=>r.fontDiagnostics),damage:row,other});
  session.close();
});
