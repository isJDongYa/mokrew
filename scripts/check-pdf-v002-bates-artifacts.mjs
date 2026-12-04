import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const [mode, fixtureDirectory, proofDirectory] = process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode) && fixtureDirectory);
const sourceDir = resolve(fixtureDirectory);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = file => import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pdf/dist',file)));
const runtime = file => load('engine/pdfRuntime/'+file);
const {create}=await load('format.js');
const {writePdfWithFullCrossReference}=await runtime('document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await runtime('document/pdfDocumentModel.js');
const {parsePdfContentStreamAst}=await runtime('content/pdfContentStream.js');
const {decodePdfEmbeddedStreamData}=await runtime('filters/pdfEmbeddedStreamData.js');
const d=entries=>({kind:'dict',entries});
const n=value=>({kind:'name',value});
const r=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const s=commands=>({kind:'stream',data:Buffer.from(commands,'ascii'),dict:d({})});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const page=(index,content)=>d({Type:n('Page'),Parent:r(2),MediaBox:[0,0,360,170],Contents:r(content),StructParents:index,
  Resources:d({Font:d({F1:r(7)})})});
const attr=(numbers, array)=>`<< /Type /Pagination /Subtype /BatesN /Contents ${array ? '['+numbers.map(x=>'('+x+')').join(' ')+']' : '('+numbers[0]+')'} >>`;
const numbersByPage=[['RIVER-000107'],['RIVER-000108','REVIEW-000002']];
const body=(sequence,numbers,index)=>'/Artifact BMC 0.94 0.97 0.98 rg 0 0 360 170 re f EMC\n'
  +`/P << /MCID 0 >> BDC .09 .22 .33 rg BT /F1 20 Tf 20 109 Td (Dispatch record ${index}) Tj ET EMC\n`
  +`/Artifact ${sequence} BDC .18 .31 .38 rg `+numbers.map((x,i)=>`BT /F1 11 Tf ${20+i*168} 21 Td (${x}) Tj ET`).join(' ')+' EMC\n';
const values=[
  d({Type:n('Catalog'),Pages:r(2),Lang:'en-US',MarkInfo:d({Marked:true}),StructTreeRoot:r(8),
    Extensions:d({ADBE:d({BaseVersion:n('1.7'),ExtensionLevel:3})})}),
  d({Type:n('Pages'),Kids:[r(3),r(4)],Count:2}),page(0,5),page(1,6),
  s(body(attr(numbersByPage[0],false),numbersByPage[0],1)),s(body(attr(numbersByPage[1],true),numbersByPage[1],2)),
  d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding')}),
  d({Type:n('StructTreeRoot'),K:r(9),ParentTree:r(12),ParentTreeNextKey:2}),
  d({Type:n('StructElem'),S:n('Document'),P:r(8),K:[r(10),r(11)]}),
  d({Type:n('StructElem'),S:n('P'),P:r(9),Pg:r(3),K:0}),d({Type:n('StructElem'),S:n('P'),P:r(9),Pg:r(4),K:0}),
  d({Nums:[0,[r(10)],1,[r(11)]]}),d({Title:'Dispatch records with Bates numbering'}),
];
const authored=writePdfWithFullCrossReference(values.map((value,index)=>({ref:r(index+1),value})),{Root:r(1),Info:r(13)},'1.7');
const filename='pdf17-ext3-dispatch-bates-artifacts.pdf';
const source=join(sourceDir,filename);
if (mode==='generate') {
  mkdirSync(sourceDir,{recursive:true});
  writeFileSync(source,authored);
} else {
  await verify();
}

async function verify() {
  assert.ok(proofDirectory,'verify requires a proof directory');
  const proofDir=resolve(proofDirectory);
  mkdirSync(proofDir,{recursive:true});
  const reopened=join(proofDir,filename.replace('.pdf','-native-reopened.pdf'));
  const bytes=readFileSync(source);
  assert.deepEqual(bytes,authored);
  const format=create({context:async()=>({createCanvas,DOMMatrix,Image})},{readFileSync,existsSync},{spawn});
  const open=(id,data)=>format.open({id,name:filename,bytes:data,history:[],cursor:0,cleanCursor:0});
  await open('source',bytes);
  format.apply('source',{kind:'pdf.setMetadata',values:{Title:'Reviewed dispatch records'}});
  assert.equal(format.undo('source'),true);
  assert.equal(format.redo('source'),true);
  const written=Buffer.from(await format.serialize('source',false));
  assert.deepEqual(written.subarray(0,bytes.length),bytes);
  writeFileSync(reopened,written);
  assert.equal(parsePdfDocumentModel(written).resolve(r(13)).entries.Title,'Reviewed dispatch records');
  const qpdf=process.env.MOKREW_QPDF ?? join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
  const poppler=process.env.MOKREW_PDFTOPPM ?? 'pdftoppm';
  for(const path of [source,reopened]) {
    const model=parsePdfDocumentModel(readFileSync(path));
    assert.equal(model.header.version,'1.7');
    assert.equal(model.catalog.entries.Extensions.entries.ADBE.entries.ExtensionLevel,3);
    for (const [index,page] of model.getPages().entries()) {
      const ast=parsePdfContentStreamAst(decodePdfEmbeddedStreamData(model.objects,model.resolve(page.dict.entries.Contents)));
      const artifact=ast.nodes.find(node=>node.operator==='BDC' && node.operands[0]?.value==='Artifact');
      assert.deepEqual(artifact.operands[1].entries,{Type:n('Pagination'),Subtype:n('BatesN'),Contents:index?numbersByPage[index]:numbersByPage[index][0]});
      assert.equal(model.resolve(r(10+index)).entries.A,undefined);
      const extracted=execFileSync(qpdf,['--show-object='+String(5+index),'--filtered-stream-data',path],{encoding:'utf8'});
      for (const number of numbersByPage[index]) assert.match(extracted,new RegExp(number,'u'));
    }
    execFileSync(qpdf,['--check',path]);
  }
  await open('reopened',written);
  const renders=[];
  for (const page of [1,2]) {
    const render=id=>format.render(id,page,new AbortController().signal);
    const a=Buffer.from((await render('source')).bytes), b=Buffer.from((await render('reopened')).bytes);
    const independent=path=>execFileSync(poppler,['-f',String(page),'-l',String(page),'-singlefile','-r','72','-png',path]);
    const image=independent(source);
    assert.deepEqual(a,b);
    assert.deepEqual(image,independent(reopened));
    writeFileSync(join(proofDir,`bates-${page}-echo.png`),a);
    writeFileSync(join(proofDir,`bates-${page}-poppler.png`),image);
    renders.push({page,echo:hash(a),poppler:hash(image),bates:numbersByPage[page-1]});
  }
  const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  const result={source,reopened,sourceSha256:hash(bytes),reopenedSha256:hash(written),
    version:'1.7',extensionLevel:3,pages:renders.length,status:'verified',renders,
    clause:'Adobe Supplement §10.7.1, Table 10.17 and Bates Numbering Page Artifact, pp. 100-101',
    path:'Page content stream /Artifact BDC property list (no /A attribute)',
  };
  writeFileSync(join(proofDir,'roundtrip.json'),JSON.stringify({summary:{treeLock},results:[result]},null,2)+'\n');
  console.log('Verified the Adobe Bates number artifact property lists before and after native save.');
}
