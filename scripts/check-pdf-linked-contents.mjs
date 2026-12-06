import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-linked-contents');
const packages=resolve(process.env.MOKREW_OFFICE_NATIVE_PACKAGES??'dist/tree/node_modules/@mokrew');
const {create:pdfDriver}=await import(pathToFileURL(join(packages,'growth.document.pdf/dist/format.js')).href);
const pdfRuntime=join(packages,'growth.document.pdf/dist/engine/pdfRuntime');
const {createPdf2DocumentSession}=await import(pathToFileURL(join(pdfRuntime,'editing/pdfDocumentSession.js')).href);
const {readPdfAstContentStream}=await import(pathToFileURL(join(pdfRuntime,'document/pdfDocumentAst.js')).href);
const fixture='pdf-91-linked-contents-pages.pdf';
const signal=new AbortController().signal;
const opened=(id,bytes)=>({id,name:fixture,bytes,history:[],cursor:0,cleanCursor:0});
const oracle=`
from collections import Counter
from json import dumps
from sys import argv
from pypdf import PdfReader
source=PdfReader(argv[1])
saved=PdfReader(argv[2])
assert len(source.pages)==4 and len(saved.pages)==6
before=[p.extract_text() for p in source.pages]
after=[p.extract_text() for p in saved.pages]
assert after[2:]==before
assert all(text.startswith('巡检目录') for text in after[:2])
assert '港口巡检' in after[0] and 'External navigation omitted' not in ''.join(after[:2])
destinations=[]
for page in saved.pages[:2]:
    font=next(iter(page['/Resources']['/Font'].values())).get_object()
    assert font['/Subtype']=='/Type3' and font['/ToUnicode'].get_object().get_data().find(b'beginbfchar')>=0
    links=[]
    for link in page['/Annots']:
        native=link.get_object()
        assert native['/Subtype']=='/Link' and native['/Rect'][2]>native['/Rect'][0]
        value=native['/Dest']
        if isinstance(value,str):
            assert value=='Calibration target'
            links.append(saved.get_destination_page_number(saved.named_destinations[value])+1)
        else:
            assert value[1]=='/Fit'
            links.append(next(index+1 for index,p in enumerate(saved.pages) if p.indirect_reference==value[0]))
    destinations.append(links)
print(dumps({'pageText':after,'destinations':destinations,'counts':dict(Counter(destinations[0]+destinations[1]))},ensure_ascii=False))
`;

test('PDF-E130 creates Unicode PDF contents with two real pages and durable indirect links',async()=>{
  mkdirSync(output,{recursive:true});
  const pdf=pdfDriver({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const original=readFileSync(join(fixtures,fixture));
  await pdf.open(opened('source',original));
  await pdf.editable('source');
  const page=(id,page)=>pdf.project(id,{view:'workbench',page,pageOffset:page-1,pageLimit:1},signal);
  const render=async(id,selected)=>Buffer.from((await pdf.render(id,selected,signal)).bytes);
  const originalTarget=await render('source',4);
  const plan=await pdf.project('source',{view:'contents-plan',title:'巡检目录',position:1},signal);
  assert.deepEqual([plan.count,plan.rows],[2,35]);
  const editor=createPdf2DocumentSession(fixture,original);
  const changed=editor.apply(plan.command);
  const ast=editor.ast();
  const [contents]=ast.pages;
  const streamRef=contents.dict.entries.Contents;
  const operations=readPdfAstContentStream(ast,streamRef).nodes;
  assert.ok(operations.some(node=>node.operator==='Tj'&&changed.changedNodeIds.includes(node.nodeId)));
  assert.equal(ast.model.resolve(streamRef).data.length,0);
  const font=ast.model.resolve(Object.values(contents.resources.entries.Font.entries)[0]);
  const glyphRef=Object.values(font.entries.CharProcs.entries)[0];
  const glyph=readPdfAstContentStream(ast,glyphRef).nodes;
  assert.equal(glyph[0].operator,'d1');
  assert.ok(glyph.every(node=>changed.changedNodeIds.includes(node.nodeId)));
  assert.equal(ast.model.resolve(glyphRef).data.length,0);
  pdf.apply('source',plan.command);
  assert.equal((await page('source',1)).pageCount,6);
  const beforeSave=await Promise.all([1,2].map(index=>render('source',index)));
  assert.equal(pdf.undo('source'),true);
  assert.equal((await page('source',1)).pageCount,4);
  assert.equal(pdf.redo('source'),true);
  const saved=join(output,'pdf-91-linked-contents-native-reopened.pdf');
  writeFileSync(saved,await pdf.serialize('source',false));
  await pdf.open(opened('reopened',readFileSync(saved)));
  const [first,second]=await Promise.all([page('reopened',1),page('reopened',2)]);
  assert.equal(first.pages[0].textItems[0].text,'巡检目录');
  assert.equal(first.pages[0].textItems[1].text,'港口巡检');
  assert.equal(second.pages[0].textItems[0].text,'巡检目录');
  assert.equal(first.pages[0].annotations.length,27);
  assert.equal(second.pages[0].annotations.length,8);
  assert.equal(second.pages[0].annotations.at(-1).destination.name,'Calibration target');
  assert.equal(second.pages[0].annotations.at(-1).destination.pageNumber,6);
  assert.deepEqual(await render('reopened',6),originalTarget);
  for (const selected of [1,2]) {
    const bytes=await render('reopened',selected);
    assert.deepEqual(bytes,beforeSave[selected-1]);
    writeFileSync(join(output,'page-'+selected+'-render.png'),bytes);
    const image=new Image();
    image.src=bytes;
    const canvas=createCanvas(image.width,image.height);
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    const pixels=context.getImageData(0,0,image.width,image.height).data;
    let ink=0;
    for(let i=0;i<pixels.length;i+=4) if(pixels[i+3]>128&&pixels[i+2]>pixels[i]+25&&pixels[i]<70) ink++;
    assert.ok(ink>1_000,'rendered many genuinely blue link glyph pixels');
  }
  const independent=spawnSync(process.env.MOKREW_PDF_COMPARE_PYTHON??'python3',['-c',oracle,join(fixtures,fixture),saved],
    {encoding:'utf8',timeout:15_000});
  assert.equal(independent.status,0,independent.stderr||independent.error?.message);
  writeFileSync(join(output,'independent-pypdf-contents.json'),independent.stdout);
  const inspected=JSON.parse(independent.stdout);
  assert.deepEqual(inspected.destinations.map(links=>links.length),[27,8]);
  assert.deepEqual(inspected.destinations[0].slice(0,5),[3,4,5,6,3]);
  assert.equal(inspected.destinations[1].at(-1),6);
  await pdf.release();
});
