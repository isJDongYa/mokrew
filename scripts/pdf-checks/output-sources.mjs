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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';

test('PDF-K-201/202/203/204/205/207 render, extract, compare and convert a dirty AST and its saved counterpart',()=>setup(async({runtime,send,query,open})=>{
  const fixture='pdf-84-tagged-and-ruled-table-conversion.pdf';
  const {id,path}=await open(fixture);
  const before=await query(id,'text',{page:1});
  const title=before.items.find(i=>i.text==='Harbor manifest');
  assert.ok(title?.editTarget);
  const status=()=>send('document.status',{id});
  const pdf=(request)=>send('document.preview',{id,...request});
  const owner=runtime.tree.startById('mokrew.documents');
  const source=await owner.engine(owner.get(id));
  const readImage=async()=>Buffer.from((await source.render(id,1,new AbortController().signal)).bytes);
  const baseline=await readImage();
  await send('document.pdfEdit',{id,revision:(await status()).revision,edit:{operation:'replaceText',pageNumber:1,
    target:title.editTarget,text:'Harbor bulletin'}});
  const note=(await query(id,'text',{page:1})).items.find(i=>i.text==='Author note outside the tables.');
  assert.ok(note?.editTarget);
  await send('document.pdfEdit',{id,revision:(await status()).revision,edit:{operation:'replaceText',pageNumber:1,
    target:note.editTarget,text:'New note outside the tables.'}});
  const active=await query(id,'text',{page:1});
  const image=await readImage();
  assert.notEqual(sha(image),sha(baseline));
  const dirty=await status();
  assert.ok(dirty.dirty && dirty.cursor===2);
  const history=structuredClone(owner.history(owner.get(id)));
  const records={};
  await assert.rejects(pdf({pdfSource:'recent',view:'text'}),/活动版|已保存版/u);
  for(const origin of ['active','saved']) {
    const expected=origin==='active'?'Harbor bulletin':'Harbor manifest';
    const forbidden=origin==='saved'?'Harbor bulletin':'Harbor manifest';
    const report={receipts:[],files:{}};
    const check=async request=>{
      const {pdfOutput,content}=await pdf({...request,pdfSource:origin});
      const {kind,ast}=pdfOutput.origin;
      assert.equal(kind,origin);
      if(origin==='active') {
        assert.equal(ast.documentId,active.documentId);
        assert.equal(ast.revision,active.revision);
        assert.equal(pdfOutput.origin.documentRevision,dirty.revision);
      } else assert.equal(ast.revision,0);
      assert.deepEqual(pdfOutput.pages,[1]);
      report.receipts.push(pdfOutput);
      return content;
    };
    const output=(ext,bytes)=>{
      assert.ok(bytes.length>100);
      report.files[ext]=sha(bytes);
      writeFileSync(join(out,origin+'.'+ext),bytes);
    };
    const contains=v=>{
      const data=JSON.stringify(v);
      assert.ok(data.includes(expected),data.slice(0,260));
      assert.ok(!data.includes(forbidden));
    };
    const text=await check({view:'text',pageNumbers:[1]});
    contains(text.pages);
    const structured=await check({view:'text',textFormat:'structured',pageNumbers:[1]});
    contains(structured.pages[0].cells);
    assert.equal(structured.documentId,report.receipts.at(-1).origin.ast.documentId);
    assert.equal(structured.revision,report.receipts.at(-1).origin.ast.revision);
    const printed=await check({page:1,print:true,printComments:false,printForms:false});
    contains(printed.pages[0].textItems);
    assert.equal(report.receipts.at(-1).layers,'Print');
    for(const prop of ['comments','forms']) assert.equal(report.receipts.at(-1)[prop],'exclude');
    const extracted=await check({view:'page-copy',pageNumbers:[1]});
    output('pdf',Buffer.from(extracted.base64,'base64'));
    const compared=await check({view:'compare-pdf',referenceId:id,referencePdfSource:'saved',leftPage:1,rightPage:1});
    assert.equal(report.receipts.at(-1).reference.origin.kind,'saved');
    assert.equal(compared.changedPixels>0,origin==='active');
    assert.equal(!!compared.changes.length,origin==='active');
    if (origin==='active') assert.match(JSON.stringify(compared.changes),/bulletin/u);
    report.changedPixels=compared.changedPixels;
    for(const ext of ['docx','xlsx','pptx']) {
      const office=await check({view:'pdf-'+ext+'-conversion',pages:[1]});
      output(ext,runtime.resources.bytes(office.resource));
      if(ext==='pptx') {
        assert.equal(office.report.mode,'layers');
        assert.ok(office.report.text>0);
        assert.ok(office.slides[0].editableLabels>0);
        output('preview.png',runtime.resources.bytes(office.slides[0].resource));
        const flat=await check({view:'pdf-pptx-conversion',pages:[1],pdfLayout:'image'});
        assert.equal(flat.report.mode,'image');
        assert.equal(flat.slides[0].editableLabels,0);
        output('image.pptx',runtime.resources.bytes(flat.resource));
        const page=runtime.resources.bytes(flat.slides[0].resource);
        assert.equal(sha(page),sha(origin==='active'?image:baseline));
        output('png',page);
      }
    }
    records[origin]=report;
  }
  const oracle=execFileSync(verifier,['-c',String.raw`import sys,zipfile,json,xml.etree.ElementTree as ET
from pathlib import Path
from openpyxl import load_workbook
import pypdf,io
from PIL import Image,ImageChops
backgrounds=[]
out=Path(sys.argv[1])
proof={}
for origin,expected in [('saved','Harbor manifest'),('active','Harbor bulletin')]:
    file=lambda ext:out/(origin+'.'+ext)
    pdf=pypdf.PdfReader(file('pdf'),strict=True)
    assert len(pdf.pages)==1 and expected in pdf.pages[0].extract_text()
    book=load_workbook(file('xlsx'))
    assert book.worksheets[0]['A1'].value==expected
    assert book.worksheets[0]['C3'].value=='0042'
    assert book.worksheets[0]['C4'].data_type=='s'
    with zipfile.ZipFile(file('docx')) as z:
        doc=''.join(ET.fromstring(z.read('word/document.xml')).itertext())
        assert expected in doc,doc[:150]
    with zipfile.ZipFile(file('pptx')) as z:
        slide=ET.fromstring(z.read('ppt/slides/slide1.xml'))
        labels=[t.text for t in slide.iter() if t.tag.endswith('}t')]
        assert ('New note outside the tables.' in labels)==(origin=='active'),labels
        assert ('Author note outside the tables.' in labels)==(origin=='saved'),labels
        assert all(label in labels for label in ['Vessel','Depth','Tide','Tern']),labels
        assert len(slide.findall('.//{*}pic'))==1
        # The title under the grid drawing stays in the background. Only
        # foreground labels can be lifted safely into editable text boxes.
        background=Image.open(io.BytesIO(z.read('ppt/media/image1.png'))).convert('RGBA')
        full=Image.open(file('png')).convert('RGBA')
        assert background.size==full.size
        bounds=ImageChops.difference(background,full).getbbox(alpha_only=False)
        assert bounds and bounds[1]>full.height/2
        backgrounds.append(background)
    with zipfile.ZipFile(file('image.pptx')) as z:
        assert any(z.read(p)==file('png').read_bytes() for p in z.namelist() if p.startswith('ppt/media/'))
    proof[origin]=[expected,len(book.worksheets),len(pdf.pages)]
bounds=ImageChops.difference(*backgrounds).getbbox(alpha_only=False)
assert bounds and bounds[3]<backgrounds[0].height/4
proof['changedTitle']=bounds
print(json.dumps(proof))`,out],{encoding:'utf8'});
  assert.deepEqual(readFileSync(path),sample(fixture));
  const after=await status();
  assert.deepEqual(owner.history(owner.get(id)),history);
  for(const key of ['id','path','revision','dirty','cursor','version']) assert.equal(after[key],dirty[key]);
  assert.equal((await query(id,'text',{page:1})).snapshot,active.snapshot);
  save('output-sources',{fixture,source:sha(sample(fixture)),records,proof:JSON.parse(oracle)});
}));
