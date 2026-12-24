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

const tables='pdf-84-tagged-and-ruled-table-conversion.pdf';
const parsed='pdf-88-tagged-and-inferred-word-conversion.pdf';
const margins='pdf-core-mokrew-k108-flow-20261214-6c4f.pdf';
const damage='pdf-core-mokrew-k102-fragments-20261214-a62c.pdf';
const ledger='pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf';
const scan='pdf-20-scanned-registration-and-ocr.pdf';

test('PDF-K-203 convert tables, styles, repeated margins, scans, fixed layout and missing pages to real Word documents',()=>setup(async({open,send,runtime})=>{
  const records=[];
  const sources=new Map();
  for(const [name,dest,pages,mode] of [[tables,'tables',[1]],[parsed,'headings',[1,2]],[margins,'headers',[1,2,3]],
    [damage,'partial',[1,5,6]],[ledger,'multiline',[4]],[scan,'scans',[1,2,3]],[parsed,'fixed',[1,2],'fixed']]){
    if(!sources.has(name))sources.set(name,await open(name));
    const {id,path}=sources.get(name);
    const request={id,view:'pdf-docx-conversion',pages,pdfLayout:mode};
    const {content,pdfOutput}=await send('document.preview',request);
    const {report,media}=content;
    assert.equal(report.mode,mode??'flow');
    assert.equal(pdfOutput.origin.kind,'active');
    assert.deepEqual(pdfOutput.pages,pages);
    const file=join(out,dest+'.docx');
    writeFileSync(file,runtime.resources.bytes(content.resource),{flag:'wx'});
    assert.deepEqual(readFileSync(path),sample(name));
    if(name===tables){
      assert.deepEqual([report.tables,report.cells,report.paragraphs],[2,18,3]);
      assert.ok(report.omitted.some(r=>r.kind==='vector-paints'));
      await assert.rejects(send('document.preview',{...request,pdfLayout:'unknown'}),/流式/);
    }
    if(name===margins)assert.deepEqual(report.stories.map(item=>item.kind),['header','page-number']);
    if(dest==='partial')assert.deepEqual(report.missingText.map(item=>item.page),[5]);
    if(dest==='headings')assert.deepEqual([report.headings,report.paragraphs,report.inferred],[2,7,[2]]);
    if(dest==='scans'){
      assert.deepEqual(report.rasterized.map(item=>item.page),[1,2]);
      assert.equal(report.pictures,3);
      assert.equal(report.missingText.length,2);
    }
    if(dest==='fixed')assert.deepEqual([report.rasterized.length,report.paragraphs,report.pictures],[2,0,2]);
    for(const {resource} of media)assert.ok(runtime.resources.bytes(resource).length>100);
    records.push({name,pages,source:sha(sample(name)),dest,digest:sha(readFileSync(file)),report});
  }
  const checked=execFileSync(verifier,['-c',String.raw`
import sys,json
from docx import Document
from pathlib import Path
root=Path(sys.argv[1])
doc=lambda name: Document(root/(name+'.docx'))
w=doc('tables')
assert len(w.tables)==2
a,b=w.tables
assert a.cell(0,0)._tc is a.cell(0,2)._tc and a.cell(2,0)._tc is a.cell(3,0)._tc
assert a.cell(2,2).text=='0042' and a.cell(3,2).text=='=2+3' and b.cell(1,1).text=='5.25'
assert not any('Harbor manifest' in p.text for p in w.paragraphs)
m=doc('multiline').tables[0]
assert m.cell(1,1).text=='' and m.cell(1,2).text=='Lower deck\nKeep dry'
h=doc('headers')
assert h.sections[0].header.paragraphs[0].text=='Quay log'
assert sum(p.text=='Quay log' for p in h.paragraphs)==1
fields=h.sections[0].footer._element.xpath('.//w:fldSimple/@w:instr')
assert [e.strip().split()[0] for e in fields]==['PAGE','NUMPAGES']
d=doc('headings')
assert d.paragraphs[0].runs[0].bold and d.paragraphs[0].runs[0].font.size.pt==17
assert d.paragraphs[0].style.style_id=='Heading1' and d.paragraphs[2].style.style_id=='Heading2'
assert len(doc('fixed').inline_shapes)==2 and len(doc('scans').inline_shapes)==3
texts=[p.text for p in doc('partial').paragraphs]
assert 'CANAL 42' in texts and any('R3' in text for text in texts)
print(json.dumps(dict(mergedCell=a.cell(0,0).text,header=h.sections[0].header.paragraphs[0].text,fields=fields,partial=texts)))
`,out],{encoding:'utf8'});
  save('word',{records,independent:JSON.parse(checked)});
}));
