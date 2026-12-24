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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const { fixtures, output } = documentCheck('pdf', 'docx-conversion');
const [{create:pdfDriver},{create:docxDriver},{createBlankDocx},{convertPdfToDocx}]=await Promise.all([
  installed('growth.document.pdf/dist/format.js'),installed('growth.document.docx/dist/format.js'),
  installed('growth.document.docx/dist/blank.js'),installed('growth.documents/dist/pdfDocxConversion.js'),
]);
const fixture='pdf-88-tagged-and-inferred-word-conversion.pdf',filename='pdf-88-native-text-flow.docx';
const signal=new AbortController().signal;
const opened=(id,name,bytes)=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
const expected=['Harbor operations','Gate 2 stays closed until the second watch arrives.','Departure','Proceed at slack tide.',
  'Maritime clearance granted.','The untagged second page has two physical lines in one paragraph.',
  'This line starts a new paragraph.'];
const oracle=`
from json import dumps
from sys import argv
from docx import Document
from pypdf import PdfReader
source=PdfReader(argv[1])
text=source.pages[0].extract_text()
assert text.index('Proceed at slack tide.')<text.index('Harbor operations')
assert 'REPEATED HEADER ARTIFACT' in text and 'all clear token' in text
root=source.trailer['/Root']['/StructTreeRoot']
items=[item.get_object() for item in root['/K']['/K']]
assert [str(item['/S']) for item in items]==['/H1','/P','/H2','/P','/P']
assert str(items[4]['/ActualText'])=='Maritime clearance granted.'
read=[]
for path in argv[2:]:
    book=Document(path)
    read.append({'text':[item.text for item in book.paragraphs],
                 'styles':[item.style.style_id for item in book.paragraphs],
                 'outline':[int(item.style.element.xpath('w:pPr/w:outlineLvl')[0].val) for item in book.paragraphs if item.style.style_id.startswith('Heading')]})
print(dumps(read))
`;

test('PDF-E213 saves authored and geometry-derived paragraphs into a real DOCX and renders its reopened Word model',async()=>{
  mkdirSync(output,{recursive:true});
  const pdf=pdfDriver({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const word=docxDriver();
  const original=readFileSync(join(fixtures,fixture));
  await pdf.open(opened('pdf',fixture,original));
  const before=Buffer.from((await pdf.render('pdf',1,signal)).bytes);
  pdf.apply('pdf',{kind:'pdf.setCatalogMetadata',language:'en-GB'});
  const source=join(output,'pdf-88-native-reopened-source.pdf');
  writeFileSync(source,await pdf.serialize('pdf',false));
  await pdf.open(opened('pdf-reopened',fixture,readFileSync(source)));
  const after=Buffer.from((await pdf.render('pdf-reopened',1,signal)).bytes);
  assert.deepEqual(after,before);
  writeFileSync(join(output,'pdf-88-source-render.png'),after);
  const converted=await convertPdfToDocx(pdf,'pdf-reopened',word,createBlankDocx(),filename,[1,2],signal);
  assert.deepEqual(converted.word.blocks.map(paragraph=>paragraph.text),expected);
  assert.deepEqual(converted.word.outline.map(item=>[item.level,item.text]),[[0,expected[0]],[1,expected[2]]]);
  assert.equal(converted.estimatedPages,1);
  const target=join(output,filename);
  writeFileSync(target,converted.bytes);
  await word.open(opened('docx',filename,readFileSync(target)));
  const actual=(await word.project('docx',{},signal)).word;
  assert.deepEqual(actual.blocks.map(paragraph=>paragraph.text),expected);
  word.apply('docx',{kind:'word.setParagraph',paragraphId:actual.blocks[3].id,runs:[{text:'Remain at the berth.'}]});
  const edited=join(output,'pdf-88-native-text-flow-after-edit.docx');
  writeFileSync(edited,await word.serialize('docx',false));
  await word.open(opened('docx-reopened',filename,readFileSync(edited)));
  const projected=(await word.project('docx-reopened',{},signal)).word;
  assert.equal(projected.blocks[3].text,'Remain at the berth.');
  const checked=spawnSync(process.env.MOKREW_PDF_COMPARE_PYTHON??'python3',['-c',oracle,source,target,edited],
    {encoding:'utf8',timeout:15_000});
  assert.equal(checked.status,0,checked.stderr||checked.error?.message);
  writeFileSync(join(output,'independent-python-docx-and-pypdf.json'),checked.stdout);
  const [external,nativeEdit]=JSON.parse(checked.stdout);
  assert.deepEqual(external.text,expected);
  assert.deepEqual(external.styles.filter(value=>value.startsWith('Heading')),['Heading1','Heading2']);
  assert.deepEqual(external.outline,[0,1]);
  assert.equal(nativeEdit.text[3],'Remain at the berth.');
  assert.deepEqual(nativeEdit.styles,external.styles);
  await pdf.release();
  await word.release();
});
