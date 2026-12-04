import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [mode,inputArg,outputArg]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode)&&inputArg&&(mode==='generate'||outputArg));
const input=resolve(inputArg), output=mode==='generate' ? input : resolve(outputArg);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pdf=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=file=>import(pathToFileURL(join(pdf,file)).href);
const {createPdfFile}=await load('document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load('pdfEngine.js');
const {parsePdfType1}=await load('font/pdfType1.js');
const {renderPdfPageToCanvas}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')).href);
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const version='1.7';
const filename='pdf17-multiple-master-type1-snapshots.pdf';
const masters=[{weight:100,advance:580,stem:64,inkRight:500},{weight:900,advance:780,stem:168,inkRight:690}];

function instance(weight) {
  const [min,max]=masters;
  const ratio=(weight-min.weight)/(max.weight-min.weight);
  const blend=key=>Math.round(min[key]+ratio*(max[key]-min[key]));
  return {weight,advance:blend('advance'),stem:blend('stem'),inkRight:blend('inkRight'),fontName:`EchoHarborMM_${weight}_`};
}

function encrypt(bytes,key) {
  return Buffer.from(bytes.map(byte=>{
    const cipher=byte^(key>>8);
    key=((cipher+key)*52845+22719)&0xffff;
    return cipher;
  }));
}

function number(value) {
  if (value>=-107 && value<=107) return [value+139];
  if (value>=108 && value<=1131) return [247+((value-108)>>8),(value-108)&255];
  if (value<=-108 && value>=-1131) return [251+((-value-108)>>8),(-value-108)&255];
  throw new RangeError(`Unexpected test-charstring operand ${value}`);
}

function glyph(advance,points=[]) {
  const code=[...number(0),...number(advance),13];
  let x=0,y=0;
  for(const [index,[nextX,nextY]] of points.entries()) {
    code.push(...number(nextX-x),...number(nextY-y),index===0?21:5);
    x=nextX;y=nextY;
  }
  if (points.length) code.push(9);
  code.push(14);
  return encrypt(Buffer.from([0,0,0,0,...code]),4330);
}

function glyphH({advance,stem,inkRight}) {
  const l=80, r=inkRight, lo=350-Math.floor(stem/2), hi=lo+stem;
  return glyph(advance,[[l,0],[l,700],[l+stem,700],[l+stem,hi],[r-stem,hi],[r-stem,700],
    [r,700],[r,0],[r-stem,0],[r-stem,lo],[l+stem,lo],[l+stem,0]]);
}

function type1(face) {
  const clear=Buffer.from(`%!PS-AdobeFont-1.0: ${face.fontName} 1.0\n11 dict begin\n`+
    `/FontName /${face.fontName} def\n/FontInfo 4 dict dup begin /version (1.0) def /FullName (Echo Harbor ${face.weight}) def\n`+
    `/FamilyName (Echo Harbor) def /Weight (Instance ${face.weight}) def end readonly def\n`+
    '/PaintType 0 def\n/FontType 1 def\n/FontMatrix [0.001 0 0 0.001 0 0] readonly def\n'+
    `/FontBBox [0 0 ${face.inkRight} 700] readonly def\n/Encoding StandardEncoding def\ncurrentdict end\ncurrentfile eexec\n`);
  const declarations=Buffer.from('0000dup /Private 12 dict dup begin\n'+
    '/RD {string currentfile exch readstring pop} executeonly def\n/ND {noaccess def} executeonly def\n'+
    '/NP {noaccess put} executeonly def\n/BlueValues [] def\n/MinFeature {16 16} def\n/password 5839 def\n'+
    '/lenIV 4 def\n/Subrs 0 array def\n2 index /CharStrings 3 dict dup begin\n');
  const records=Object.entries({'.notdef':glyph(face.advance),space:glyph(250),H:glyphH(face)}).flatMap(([id,program])=>[
    Buffer.from(`/${id} ${program.length} RD `),program,Buffer.from(' ND\n'),
  ]);
  const closure=Buffer.from('end readonly put\nend readonly put\ndup /FontName get exch definefont pop\nmark currentfile closefile\n');
  const encrypted=encrypt(Buffer.concat([declarations,...records,closure]),55665);
  const trailer=Buffer.from('\n'+('0'.repeat(64)+'\n').repeat(8)+'cleartomark\n');
  return {bytes:Buffer.concat([clear,encrypted,trailer]),lengths:[clear.length,encrypted.length,trailer.length]};
}

mkdirSync(output,{recursive:true});
const objects=[];
const add=value=>{const rid=ref(objects.length+1);objects.push({ref:rid,value});return rid;};
const set=(id,value)=>{objects[id.objectNumber-1].value=value;};
const catalog=add(null), pages=add(null), page=add(null);
const unicode=add(stream('/CIDInit /ProcSet findresource begin\n12 dict begin begincmap\n'+
  '/CIDSystemInfo << /Registry (Echo) /Ordering (Harbor) /Supplement 0 >> def\n/CMapName /EchoHarbor-Unicode def\n'+
  '/CMapType 2 def\n1 begincodespacerange <00> <FF> endcodespacerange\n'+
  '1 beginbfchar <48> <0048> endbfchar\nendcmap CMapName currentdict /CMap defineresource pop end end\n'));
const fontEntries={};
const instances=[];
for(const [alias,weight] of [['Light',300],['Heavy',700]]) {
  const face=instance(weight), {bytes,lengths}=type1(face);
  const collateral=join(input,face.fontName+'.pfa');
  if (mode==='generate') writeFileSync(collateral,bytes);
  else assert.deepEqual(readFileSync(collateral),bytes);
  const embedded=add(stream(bytes,{Length1:lengths[0],Length2:lengths[1],Length3:lengths[2]}));
  const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name(face.fontName),Flags:32,FontBBox:[0,0,face.inkRight,700],
    ItalicAngle:0,Ascent:700,Descent:0,CapHeight:700,StemV:face.stem,FontFile:embedded}));
  fontEntries[alias]=add(dict({Type:name('Font'),Subtype:name('MMType1'),Name:name(alias),BaseFont:name(face.fontName),
    FirstChar:72,LastChar:72,Widths:[face.advance],FontDescriptor:descriptor,Encoding:name('WinAnsiEncoding'),ToUnicode:unicode}));
  const parsed=parsePdfType1(bytes,lengths[0],lengths[1]);
  assert.equal(parsed.glyphPath(parsed.glyphIndexForGlyphName('H')).filter(op=>op.type==='lineTo').length,11);
  instances.push({...face,embedded,sha256:hash(bytes)});
}
const art=add(stream('0 g BT /Light 60 Tf 40 113 Td (HH) Tj ET\n0 g BT /Heavy 60 Tf 40 30 Td (HH) Tj ET\n'));
set(catalog,dict({Type:name('Catalog'),Pages:pages}));
set(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
set(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,200,170],Resources:dict({Font:dict(fontEntries)}),Contents:art}));
const bytes=Buffer.from(createPdfFile(objects,catalog,add(dict({Title:'Two snapshots of Echo Harbor Multiple Master'})),version));
const file=join(input,filename);
const manifest=join(input,'multiple-master-source.json');
const provenance={filename,version,sha256:hash(bytes),masters,instances:instances.map(({embedded,...item})=>item),
  standard:'Adobe PDF Reference 1.7 §5.5.1 p. 417',
  source:'Original synthetic weight masters with two interpolated Type 1 snapshots, each embedded via an MMType1 font dictionary.'};
if (mode==='generate') {
  writeFileSync(file,bytes);
  writeFileSync(manifest,JSON.stringify(provenance,null,2)+'\n');
  process.exit(0);
}
assert.deepEqual(readFileSync(file),bytes,'The test1 fixture must match the authored masters');
assert.deepEqual(JSON.parse(readFileSync(manifest,'utf8')),provenance);
const session=createPdf2DocumentSession(file,bytes);
session.apply({kind:'pdf.setMetadata',values:{Title:'Verified Echo Harbor weight instances'}});
const saved=Buffer.from(session.save());
session.close();
const reopened=join(output,'multiple-master-native-reopened.pdf');
writeFileSync(reopened,saved);
assert.deepEqual(saved.subarray(0,bytes.length),bytes);
const reopenedModel=parsePdfDocumentModel(saved);
assert.equal(reopenedModel.resolve(reopenedModel.trailer.entries.Info).entries.Title,'Verified Echo Harbor weight instances');
const qpdf=join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const runtime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};

async function renderEcho(path,raw) {
  const source=createPdfPreviewDocumentSource(path,raw,{});
  const preview=await source.createPreviewSnapshot(value=>value,{pageOffset:0,pageLimit:1});
  const p=preview.pages[0];
  assert.deepEqual(p.textItems.map(item=>[item.text,item.fontSource,item.glyphOutlineStatus]),[
    ['HH','embedded','rendered'],['HH','embedded','rendered'],
  ]);
  const model=parsePdfDocumentModel(raw);
  for(const instance of instances) assert.equal(hash(model.resolve(instance.embedded).data),instance.sha256);
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:p,renderResources:preview.renderResources,scale:1,browserRuntime:runtime});
  const context=canvas.getContext('2d');
  context.globalCompositeOperation='destination-over';
  context.fillStyle='white';
  context.fillRect(0,0,canvas.width,canvas.height);
  return canvas;
}
const points=[[47,120,0],[52,120,255],[67,132,0],[60,145,255],
  [47,38,0],[52,38,0],[60,38,255],[69,49,0]];
function checkPixels(canvas) {
  const context=canvas.getContext('2d');
  const sampled=[];
  for(const [x,y,wanted] of points) {
    const actual=[...context.getImageData(x,canvas.height-y,1,1).data];
    const painted=Math.max(...actual.slice(0,3))<128;
    assert.equal(painted,wanted===0,JSON.stringify({x,y,wanted,actual}));
    sampled.push(actual);
  }
  return sampled;
}
const result={};
for(const [label,path,raw] of [['before',file,bytes],['reopened',reopened,saved]]) {
  execFileSync(qpdf,['--check',path]);
  const native=await renderEcho(path,raw);
  const poppler=execFileSync('pdftoppm',['-r','72','-singlefile','-png',path]);
  const image=await loadImage(poppler);
  const independent=createCanvas(image.width,image.height);
  independent.getContext('2d').drawImage(image,0,0);
  const pixels={native:checkPixels(native),poppler:checkPixels(independent)};
  writeFileSync(join(output,label+'-echo.png'),native.toBuffer('image/png'));
  writeFileSync(join(output,label+'-poppler.png'),poppler);
  result[label]=pixels;
}
assert.deepEqual(result.before,result.reopened);
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
  summary:{treeLock:hash(readFileSync(join(tree,'tree-lock.json'))),fixtures:1,verified:1},
  results:[{status:'verified',source:file,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:1,version,
    operation:'native-title-edit-and-multiple-master-font-snapshot-preservation',
    renderers:['mokrew embedded Type1','Poppler embedded Type1']}],
},null,2)+'\n');
writeFileSync(join(output,'report.json'),JSON.stringify({file,reopened,masters,instances,points,result},null,2)+'\n');
console.log('Distinct self-authored MMType1 snapshots match mokrew and Poppler before and after native reopen.');
