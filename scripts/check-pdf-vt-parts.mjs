import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-vt-parts');
const compiled = resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const mod = name => import(pathToFileURL(join(compiled, 'dist/engine/pdfRuntime', name)).href);
const { createPdf2DocumentSession } = await mod('editing/pdfDocumentSession.js');
const { readPdfDocumentBuffer, readPdfDocumentModel } = await mod('pdfEngine.js');
mkdirSync(output, { recursive:true });
const original = 'comparison-45-cal-poly-cerebellum-10-pdfvt1.pdf';
const authored = 'pdf-45-harbor-variable-print-parts.pdf';
const python = `
from json import dumps
from logging import getLogger, ERROR
from sys import argv
from pypdf import PdfReader
getLogger('pypdf').setLevel(ERROR)
reader = PdfReader(argv[1], strict=True)
ref = lambda o: f'{o.idnum}:{o.generation}'
indices = {ref(page.indirect_reference):i for i,page in enumerate(reader.pages,1)}
root = reader.root_object['/DPartRoot']
leaves,records = [],[]
def flatten(group):
    return [part for block in group for part in (block if isinstance(block,list) else [block])]
def walk(pointer, depth):
    node = pointer.get_object()
    if '/Start' in node:
        start = node.raw_get('/Start')
        end = node.raw_get('/End') if '/End' in node else start
        leaves.append([ref(pointer),indices[ref(start)],indices[ref(end)]])
        if depth == root['/RecordLevel']:
            records.append(leaves[-1])
        return indices[ref(start)],indices[ref(end)]
    children = [walk(child,depth+1) for child in flatten(node['/DParts'])]
    if depth == root['/RecordLevel']:
        records.append([ref(pointer),children[0][0],children[-1][1]])
    return children[0][0],children[-1][1]
walk(root.raw_get('/DPartRootNode'),0)
links = [[i,ref(page.indirect_reference),ref(page.raw_get('/DPart'))] for i,page in enumerate(reader.pages,1)]
headers = []
if len(reader.pages) == 130:
    for index, greeting in [(0, 'SEE YOU SOON AT'), (13, 'WELCOME BACK TO')]:
        text = ' '.join(reader.pages[index].extract_text().split())
        headers.append(greeting in text and 'CEREBELLUM' in text)
print(dumps({'leaves':leaves,'records':records,'links':links,'headers':headers}))
`;
function comparison(file, base) {
  const command=process.env.MOKREW_PDF_COMPARE_PYTHON ?? 'python3';
  const result=spawnSync(command,['-c',python,file],{ encoding:'utf8', timeout:30_000 });
  assert.equal(result.status,0,result.stderr || result.error?.message);
  writeFileSync(join(output,base+'-pypdf.json'),result.stdout);
  return JSON.parse(result.stdout);
}
function verifyParts(state, independent) {
  const tree = state.documentParts;
  assert.deepEqual(tree.issues,[]);
  assert.ok(tree.pageLinks.every(page=>page.verified));
  assert.deepEqual(tree.pageLinks.map(page=>[page.pageNumber,page.pageRef,page.partRef]),independent.links);
  assert.deepEqual(tree.nodes.filter(part=>typeof part.pageStart==='number').map(part=>[part.ref,part.pageStart,part.pageEnd]),independent.leaves);
  assert.deepEqual(tree.nodes.filter(part=>part.depth===tree.recordLevel).map(part=>[part.ref,part.pageCoverage.first,part.pageCoverage.last]),independent.records);
}
function raster(file, name, page) {
  const path=join(output,name+'.png');
  const result=spawnSync('pdftoppm',['-r','40','-f',String(page),'-l',String(page),'-singlefile','-png',file,path.slice(0,-4)]);
  assert.equal(result.status,0,String(result.stderr));
  return readFileSync(path);
}

test('PDF-V037 matches all 130 page backlinks and 10 computed record ranges in the untouched Cal Poly PDF/VT-1 original', async () => {
  const file=join(fixtures,original);
  const bytes=readFileSync(file);
  assert.equal(createHash('sha256').update(bytes).digest('hex'),'9eec72f4f87be26a3efa11d8d701daec859c91bcc1b802043b04d6742a305405');
  const independentlyRead=comparison(file,'public-original');
  assert.equal(independentlyRead.links.length,130);
  assert.equal(independentlyRead.records.length,10);
  assert.deepEqual(independentlyRead.headers,[true,true]);
  for (const page of [1,14,130]) {
    const model=await readPdfDocumentBuffer(file,bytes,{pageLimit:1,pageOffset:page-1,textGeometry:true});
    assert.ok(model.profileDeclarations.some(profile=>profile.label==='PDF/VT-1'));
    assert.equal(model.pages[0].pageNumber,page);
    assert.ok(model.pages[0].renderOps.length>100);
    if (page === 1 || page === 14) {
      const greeting = page === 1 ? 'SEE YOU SOON AT CEREBELLUM' : 'WELCOME BACK TO CEREBELLUM';
      assert.ok(model.pages[0].text.replace(/\s+/g,' ').includes(greeting));
      const headline = model.pages[0].textItems.find(item=>item.text==='CEREBELLUM');
      assert.equal(headline.advances.length,10);
      assert.equal(headline.glyphOutlineStatus,'rendered');
    }
    verifyParts(model,independentlyRead);
    assert.ok(raster(file,'official-cal-poly-page-'+page,page).length>4000);
  }
});

test('PDF-V037 moves the authored test1 record boundary through native AST and independently reopens physical page links', async () => {
  const source=join(fixtures,authored);
  const bytes=readFileSync(source);
  const session=createPdf2DocumentSession(source,bytes);
  verifyParts(await readPdfDocumentModel(source,session.ast().model,{pageLimit:1}),comparison(source,'authored-before'));
  session.apply({kind:'pdf.setDocumentPartRanges',ranges:[
    {id:'dpart:10:0',start:1,end:2},{id:'dpart:11:0',start:3,end:3},
  ]});
  const saved=session.save();
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const outputFile=join(output,'pdf-45-vt-native-reopened.pdf');
  writeFileSync(outputFile,saved);
  session.close();
  const reopened=createPdf2DocumentSession(outputFile,readFileSync(outputFile));
  const result=await readPdfDocumentModel(outputFile,reopened.ast().model,{pageLimit:1});
  const independentlyRead=comparison(outputFile,'authored-after');
  assert.deepEqual(independentlyRead.records,[['10:0',1,2],['11:0',3,3]]);
  verifyParts(result,independentlyRead);
  for (const page of [1,2,3]) assert.deepEqual(raster(source,'authored-before-p'+page,page),raster(outputFile,'authored-after-p'+page,page));
  reopened.close();
});
