import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [mode,inputArg,outputArg]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode)&&inputArg);
const input=resolve(inputArg);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const runtime=join(packages,'growth.document.pdf/dist/engine/pdfRuntime');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {createPdfFile}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(packages,'document/dist/canvas'),'pdfCanvasDevice.js');
const {decodePdfStream}=await load(runtime,'content/pdfStreamContexts.js');
const qpdf=process.env.MOKREW_QPDF??join(packages,'sand.process/qpdf/bin/qpdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const date='D:20261203115500Z';
const filename='pdf17-external-storage-press-appearances.pdf';
const version='1.7';
const width=342,height=190;
const columns=52;
const shift=36;
const colors={paper:[241,246,246],mark:[41,85,151],tick:[255,255,255],warm:[209,95,49],cool:[32,143,167],choke:[31,42,48]};
const fill=(color,rect)=>color.map(channel=>(channel/255).toFixed(6)).join(' ')+' rg '+rect.join(' ')+' re f\n';
const printerMark=fill(colors.mark,[0,0,128,28])+fill(colors.tick,[12,4,3,20])+fill(colors.tick,[112,4,3,20]);
const trapNetwork=fill(colors.warm,[0,0,69,28])+fill(colors.cool,[69,0,69,28])+fill(colors.choke,[66,0,6,28]);
const objects=[
  {subtype:'PrinterMark',art:printerMark,x:38,y:132,w:128,h:28,file:'color-bar.pco',extra:{MarkStyle:'Ink density calibration bar'}},
  {subtype:'TrapNet',art:trapNetwork,x:38,y:52,w:138,h:28,file:'two-ink-trap.pco',extra:{PCM:name('DeviceRGB'),TrapStyles:'Six-point overlap at the two-ink boundary'}},
];

function pngUp(bytes) {
  const padded=Buffer.alloc(Math.ceil(bytes.length/columns)*columns,0x20);
  bytes.copy(padded);
  const packed=Buffer.alloc(padded.length+padded.length/columns);
  for(let row=0;row<padded.length/columns;row++) {
    const output=row*(columns+1);
    packed[output]=2;
    for(let column=0;column<columns;column++) {
      const position=row*columns+column;
      packed[output+1+column]=(padded[position]-(padded[position-columns]??0))&255;
    }
  }
  return {packed:deflateSync(packed),padded};
}

function generate() {
  const authored=[];
  function add(value) {
    const ref={kind:'ref',objectNumber:authored.length+1,generationNumber:0};
    authored.push({ref,value});
    return ref;
  }
  const set=(ref,value)=>{authored[ref.objectNumber-1].value=value;};
  const catalog=add(null),pages=add(null),artPage=add(null),proofPage=add(null);
  const background=fill(colors.paper,[0,0,width,height]);
  const refs=objects.map(({subtype,art,x,y,w,h,file,extra})=>{
    const {padded,packed}=pngUp(Buffer.from(art));
    const embedded=add(stream(packed,{Type:name('EmbeddedFile'),Subtype:name('application/octet-stream'),Params:dict({Size:packed.length})}));
    const fs=add(dict({Type:name('Filespec'),F:file,EF:dict({F:embedded})}));
    // The standard requires readers to ignore these inline bytes when /F supplies the stream.
    const inlineDecoy=fill([231,27,154],[0,0,w,h]);
    const form=add(stream(inlineDecoy,{Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[0,0,w,h],
      Resources:dict({}),F:fs,FFilter:name('FlateDecode'),FDecodeParms:dict({Predictor:12,Colors:1,BitsPerComponent:8,Columns:columns}),DL:padded.length,...extra}));
    const annot=add(dict({Type:name('Annot'),Subtype:name(subtype),Rect:[x,y,x+w,y+h],P:artPage,F:4,AP:dict({N:form}),
      ...(subtype==='TrapNet'?{LastModified:date}:{MN:name('ColorBar')}),
    }));
    return {form:form.objectNumber,file:fs.objectNumber,embedded:embedded.objectNumber,annot:annot.objectNumber,subtype};
  });
  const base={Type:name('Page'),Parent:pages,MediaBox:[0,0,width,height],Resources:dict({})};
  set(artPage,dict({...base,Contents:add(stream(background)),Annots:refs.map(({annot})=>authored[annot-1].ref),LastModified:date}));
  const proof=objects.reduce((art,{x,y,art:paint})=>art+`q 1 0 0 1 ${x} ${y} cm\n${paint}Q\n`,background);
  set(proofPage,dict({...base,Contents:add(stream(proof))}));
  set(pages,dict({Type:name('Pages'),Kids:[artPage,proofPage],Count:2}));
  set(catalog,dict({Type:name('Catalog'),Pages:pages}));
  const bytes=Buffer.from(createPdfFile(authored,catalog,add(dict({Title:'External-stream press placement proof'})),version));
  mkdirSync(input,{recursive:true});
  writeFileSync(join(input,filename),bytes);
  writeFileSync(join(input,'press-stream-storage-source.json'),JSON.stringify({
    filename,version,sha256:hash(bytes),refs,
    standards:['Adobe PDF Reference 1.7 §3.2.7 and §10.10.2, §10.10.5', 'ISO 32000-2 Table 5 as corrected by ISO approved issue 10'],
  },null,2)+'\n');
}

const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
})[id]};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
function requirePixel(canvas,x,y,expected) {
  const got=[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data];
  assert.ok([...expected,255].every((channel,index)=>Math.abs(channel-got[index])<=1),JSON.stringify({x,y,got,expected}));
}

async function echo(path,bytes,pageNumber) {
  const source=createPdfPreviewDocumentSource(path,bytes,{environmentBonds,layers:{usage:'Print'}});
  const snapshot=await source.createPreviewSnapshot(()=>'',{pageOffset:pageNumber-1,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:snapshot.pages[0],renderResources:snapshot.renderResources,browserRuntime,scale:1});
  return canvas;
}

function inspect(model,rows,offset) {
  assert.equal(model.header.version,version);
  for (const [index,{form,file,embedded,annot,subtype}] of rows.entries()) {
    const at=number=>model.objects.get(`${number} 0`).value;
    const {x,y,w,h,art}=objects[index];
    const appearance=at(form);
    assert.equal(appearance.dict.entries.F.objectNumber,file);
    assert.equal(appearance.dict.entries.FFilter.value,'FlateDecode');
    assert.equal(appearance.dict.entries.FDecodeParms.entries.Predictor,12);
    assert.equal(appearance.dict.entries.FDecodeParms.entries.Columns,columns);
    assert.equal(at(file).entries.EF.entries.F.objectNumber,embedded);
    assert.equal(at(embedded).dict.entries.Type.value,'EmbeddedFile');
    assert.equal(at(annot).entries.Subtype.value,subtype);
    assert.equal(at(annot).entries.AP.entries.N.objectNumber,form);
    assert.deepEqual(at(annot).entries.Rect,[x+offset,y,x+w+offset,y+h]);
    assert.equal(decodePdfStream(appearance,model.objects).toString('latin1').trim(),art.trim());
    assert.notEqual(appearance.data.toString('latin1').trim(),art.trim());
  }
}

async function verify() {
  const output=resolve(outputArg);
  mkdirSync(output,{recursive:true});
  const manifest=JSON.parse(readFileSync(join(input,'press-stream-storage-source.json'),'utf8'));
  const source=join(input,manifest.filename), bytes=readFileSync(source);
  assert.equal(hash(bytes),manifest.sha256);
  const original=parsePdfDocumentModel(bytes);
  inspect(original,manifest.refs,0);
  execFileSync(qpdf,['--check',source]);
  const before=await echo(source,bytes,1);
  const session=createPdf2DocumentSession(source,bytes,{environmentBonds});
  let saved;
  try {
    for(const [i,{annot}] of manifest.refs.entries()) {
      const {x,y}=objects[i];
      assert.equal(session.apply({kind:'pdf.moveAnnotation',pageNumber:1,annotationId:`annot:${annot}:0`,x:x+shift,y}).changed,true);
    }
    assert.equal(session.undo(),true);
    assert.equal(session.redo(),true);
    saved=Buffer.from(session.save());
  } finally { session.close(); }
  const reopened=join(output,'pdf17-external-storage-press-appearances-native-reopened.pdf');
  writeFileSync(reopened,saved);
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  execFileSync(qpdf,['--check',reopened]);
  const after=parsePdfDocumentModel(saved);
  inspect(after,manifest.refs,shift);
  for(const {form,file,embedded} of manifest.refs) for(const ref of [form,file,embedded]) {
    assert.deepEqual(after.objects.get(`${ref} 0`).value,original.objects.get(`${ref} 0`).value);
  }
  const reopenedArt=await echo(reopened,saved,1);
  const referencePng=execFileSync('pdftoppm',['-f','2','-l','2','-singlefile','-r','72','-png',source]);
  const reopenedReferencePng=execFileSync('pdftoppm',['-f','2','-l','2','-singlefile','-r','72','-png',reopened]);
  assert.deepEqual(referencePng,reopenedReferencePng);
  const image=await loadImage(referencePng);
  const reference=createCanvas(image.width,image.height);
  reference.getContext('2d').drawImage(image,0,0);
  const points=[[42,143,colors.mark],[52,142,colors.tick],[121,142,colors.mark],[151,142,colors.tick],
    [42,61,colors.warm],[107,65,colors.choke],[152,64,colors.cool]];
  for (const [x,y,color] of points) {
    requirePixel(before,x,y,color);
    requirePixel(reference,x,y,color);
    requirePixel(reopenedArt,x+shift,y,color);
  }
  requirePixel(reopenedArt,42,143,colors.paper);
  requirePixel(reopenedArt,42,61,colors.paper);
  writeFileSync(join(output,'external-forms-before-echo.png'),before.toBuffer('image/png'));
  writeFileSync(join(output,'external-forms-reopened-echo.png'),reopenedArt.toBuffer('image/png'));
  writeFileSync(join(output,'inline-proof-poppler.png'),referencePng);
  const lock=join(tree,'tree-lock.json');
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,fixtures:1,verified:1},
    results:[{status:'verified',source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:2,
      operation:'native-printer-mark-and-trapnet-move',renderers:['mokrew print projection','Poppler inline proof']}],
  },null,2)+'\n');
  console.log('External stored printer mark and trap network render as authored after native annotation moves and reopen.');
}

if(mode==='generate') generate();
else await verify();
