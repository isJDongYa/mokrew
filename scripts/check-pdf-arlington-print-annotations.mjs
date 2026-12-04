import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [action, sourceArgument, proofArgument]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(action) && sourceArgument);
const fixtures=resolve(sourceArgument);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,path)=>import(pathToFileURL(join(base,path)).href);
const {createPdfFile}=await load(native,'document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load(native,'document/pdfDocumentModel.js');
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await load(native,'pdfEngine.js');
const {createPdf2DocumentSession}=await load(native,'editing/pdfDocumentSession.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const hash=value=>createHash('sha256').update(value).digest('hex');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(source,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(source)});
const paint=(rgb,x,y,w,h)=>rgb.map(channel=>channel/255).join(' ')+' rg '+[x,y,w,h].join(' ')+' re f';
const cyan=[28,158,173], navy=[37,69,112], violet=[103,63,150], copper=[198,83,43], slate=[240,243,246];
const date='D:20261203100100Z';
const metadata='2026-12-03T10:01:00Z';
const annotationsFile='pdf20-registered-print-overlays.pdf';
const trappingFile='pdf17-trapping-press-note.pdf';

function author(version,title) {
  const objects=[];
  function add(value) {
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value}); return ref;
  }
  function set(ref,value) {objects[ref.objectNumber-1].value=value;}
  const root=add(null), tree=add(null), pages=[];
  const page=()=>{const ref=add(null); pages.push(ref); return ref;};
  const form=(text,fields={})=>add(stream(text,{Type:name('XObject'),Subtype:name('Form'),FormType:1,Resources:dict({}),...fields}));
  const xmp=title=>add(stream('<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>'+
    '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'+
    '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/">'+
    '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">'+title+'</rdf:li></rdf:Alt></dc:title>'+
    '<xmp:ModifyDate>'+metadata+'</xmp:ModifyDate></rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>',
    {Type:name('Metadata'),Subtype:name('XML')}));
  const attachment=(filename,data,mime,fields={})=>{
    const binary=Buffer.from(data);
    const content=add(stream(binary,{Type:name('EmbeddedFile'),Subtype:name(mime),Params:dict({Size:binary.length,ModDate:date})}));
    return add(dict({Type:name('Filespec'),F:filename,UF:filename,EF:dict({F:content,UF:content}),...fields}));
  };
  const body=(pageRef,fields,source)=>set(pageRef,dict({Type:name('Page'),Parent:tree,Resources:dict({}),
    Contents:add(stream(source)),...fields}));
  const finish=entries=>{
    set(tree,dict({Type:name('Pages'),Kids:pages,Count:pages.length}));
    set(root,dict({Type:name('Catalog'),Pages:tree,Lang:'en-GB',...entries}));
    return createPdfFile(objects,root,add(dict({Title:title,ModDate:date})),version);
  };
  return {add,set,page,form,xmp,attachment,body,finish};
}
function pressTagging(a, page, owned) {
  const root=a.add(null);
  const ns=a.add(dict({Type:name('Namespace'),NS:'http://iso.org/pdf2/ssn'}));
  const document=a.add(null);
  const mappings=[];
  const children=owned.map(({ref,label},index)=>{
    const owner=a.add(dict({Type:name('StructElem'),S:name('Artifact'),NS:ns,P:document,Pg:page,
      A:dict({O:name('Artifact'),Type:name('Pagination'),Subtype:name(label)}),
      K:dict({Type:name('OBJR'),Pg:page,Obj:ref})}));
    mappings.push(index,owner);
    return owner;
  });
  a.set(document,dict({Type:name('StructElem'),S:name('Document'),NS:ns,P:root,K:children}));
  a.set(root,dict({Type:name('StructTreeRoot'),K:document,Namespaces:[ns],
    ParentTree:a.add(dict({Nums:mappings})),ParentTreeNextKey:owned.length}));
  return root;
}

function makeOverlays() {
  const a=author('2.0','Press overlay verification register');
  const page=a.page(), rotated=a.page();
  const layer=(label)=>a.add(dict({Type:name('OCG'),Name:label}));
  const watermarkLayer=layer('Review watermarks'), marks=layer('Plate calibration marks');
  const markArt=layer('Process blue test bars');
  const layers=dict({OCGs:[watermarkLayer,marks,markArt],
    D:dict({Name:'Prepress overlays',BaseState:name('ON'),Order:[watermarkLayer,marks,markArt]})});
  const waterData=a.attachment('watermark-register.csv','page,horizontal,vertical\n1,0.55,0.60\n2,0.55,0.60\n',
    'text/csv',{AFRelationship:name('Data'),Desc:'Watermark placement register'});
  const markData=a.attachment('plate-bands.csv','band,alternate-r,alternate-g,alternate-b\n1,37,69,112\n',
    'text/csv',{AFRelationship:name('Data'),Desc:'Calibration bar color record'});
  const transfer=a.add(dict({FunctionType:2,Domain:[0,1],C0:[1,1,1],C1:navy.map(v=>v/255),N:1}));
  const processBlue=[name('Separation'),name('PressBlue'),name('DeviceRGB'),transfer];
  const colors=dict({PressBlue:processBlue});
  const bar='/PressBlue cs 1 scn 0 0 110 30 re f\n1 g 7 7 2 16 re f 102 7 2 16 re f';
  const companion=author('2.0','Process blue calibrated replacement');
  const companionPage=companion.page();
  const companionColor=companion.add(dict({FunctionType:2,Domain:[0,1],C0:[1,1,1],C1:navy.map(v=>v/255),N:1}));
  companion.body(companionPage,{MediaBox:[0,0,110,30],Resources:dict({ColorSpace:dict({
    PressBlue:[name('Separation'),name('PressBlue'),name('DeviceRGB'),companionColor],
  })})},bar);
  const companionBytes=companion.finish({});
  const counterpart=a.attachment('process-blue-plate.pdf',companionBytes,'application/pdf',{Desc:'Full-resolution process mark'});
  const referenceIds=parsePdfDocumentModel(companionBytes).trailer.entries.ID.map(data=>({kind:'hex-bytes',data:Buffer.from(data,'latin1')}));
  const process=a.add(stream(deflateSync(Buffer.from(bar)),{Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[0,0,110,30],
    Matrix:[1,0,0,1,.5,.5],Resources:dict({ColorSpace:colors}),Colorants:colors,MarkStyle:'Process blue calibration band',
    Group:dict({Type:name('Group'),S:name('Transparency'),CS:name('DeviceRGB'),I:true,K:false}),
    Ref:dict({F:counterpart,Page:0,ID:referenceIds}),Metadata:a.xmp('Process blue press band'),
    PieceInfo:dict({MokrewPress:dict({LastModified:date,Private:dict({Plate:'PressBlue',Revision:2})})}),LastModified:date,
    OC:markArt,AF:[markData],Filter:[name('FlateDecode')],DecodeParms:[dict({Predictor:1})],DL:Buffer.byteLength(bar)}));
  const markPressed=a.form(paint(copper,0,0,110,30),{BBox:[0,0,110,30],MarkStyle:'Alternate physical proof plate'});
  const markAlternate=a.form(paint(violet,0,0,110,30),{BBox:[0,0,110,30],MarkStyle:'Alternate process proof band'});
  const mark=a.add(dict({Type:name('Annot'),Subtype:name('PrinterMark'),P:page,Rect:[54,246,164,276],F:68,
    Contents:'Process blue press calibration',NM:'process-calibration',MN:name('ColorBar'),M:date,AS:name('Selected'),
    AP:dict({N:dict({Selected:process,Alternative:markAlternate}),R:dict({Selected:markPressed})}),
    OC:marks,AF:[markData],CA:.52,ca:.4,BM:name('Normal'),Lang:'en-GB',StructParent:0}));
  const markFace=a.form(paint(cyan,0,0,68,22)+'\n1 g 5 4 2 14 re f 57 4 2 14 re f',{BBox:[0,0,68,22]});
  const markRollover=a.form(paint(copper,0,0,68,22),{BBox:[0,0,68,22]});
  const fixed=a.add(dict({Type:name('FixedPrint'),Matrix:[1,0,0,1,14,13],H:.55,V:.60}));
  const makeWatermark=(p,structure)=>a.add(dict({Type:name('Annot'),Subtype:name('Watermark'),P:p,Rect:[44,66,112,88],
    F:4,Contents:'Prepress inspection stamp',NM:'inspection-stamp',M:date,AS:name('Proof'),
    AP:dict({N:dict({Proof:markFace}),R:dict({Proof:markRollover})}),Border:[0,0,0],C:[.11,.62,.68],
    CA:.71,ca:.42,BM:name('Normal'),Lang:'en-GB',OC:watermarkLayer,AF:[waterData],FixedPrint:fixed,
    ...(structure===undefined?{}:{StructParent:structure})}));
  const first=makeWatermark(page,1), second=makeWatermark(rotated);
  const structure=pressTagging(a,page,[{ref:mark,label:'Header'},{ref:first,label:'Watermark'}]);
  const background=paint(slate,10,20,400,300)+'\n'+paint([219,228,235],32,105,345,16);
  const pageEnd=background+'\n32 44 8 8 re W n\n1 0 0 1 80 55 cm\n.7 .1 .3 rg';
  a.body(page,{MediaBox:[10,20,410,320],CropBox:[30,40,390,300],Annots:[mark,first],Tabs:name('S')},pageEnd);
  a.body(rotated,{MediaBox:[10,20,410,320],CropBox:[30,40,390,300],Rotate:90,Annots:[second],Tabs:name('S')},pageEnd);
  const bytes=a.finish({OCProperties:layers,MarkInfo:dict({Marked:true}),StructTreeRoot:structure});
  return {bytes,record:{file:annotationsFile,version:'2.0',marks:mark.objectNumber,watermark:first.objectNumber,
    otherWatermark:second.objectNumber,pressForm:process.objectNumber,csv:markData.objectNumber}};
}

function makeTrapping() {
  const a=author('1.7','Trapping pass for two-ink packaging');
  const page=a.page();
  const boundary=[
    '0 .72 .94 .06 k 0 0 110 28 re f','1 .26 0 .02 k 111 0 110 28 re f',
    '.72 .62 .85 .19 k 109 0 4 28 re f',
  ].join('\n');
  const alternate='0 .8 .9 0 k 0 0 220 28 re f';
  const trapLayer=a.add(dict({Type:name('OCG'),Name:'Approved trapping overlay'}));
  const compression=source=>({...stream(deflateSync(Buffer.from(source)),{Type:name('XObject'),Subtype:name('Form'),
    FormType:1,BBox:[0,0,221,28],Matrix:[1,0,0,1,0,0],Resources:dict({}),
    Filter:[name('FlateDecode')],DecodeParms:[dict({Predictor:1})],DL:Buffer.byteLength(source)})});
  const art=compression(boundary);
  Object.assign(art.dict.entries,{PCM:name('DeviceCMYK'),Group:dict({Type:name('Group'),S:name('Transparency'),CS:name('DeviceCMYK'),I:true,K:false}),
    Metadata:a.xmp('Two-ink registration traps'),PieceInfo:dict({MokrewPress:dict({LastModified:date,Private:dict({Job:'PalletLabel'})})}),
    LastModified:date,OC:trapLayer,Name:name('ApprovedTraps'),TrapStyles:'Choke at the cyan and orange boundary'});
  const normal=a.add(art);
  const pressed=compression(alternate);
  pressed.dict.entries.PCM=name('DeviceCMYK');
  const down=a.add(pressed);
  const trap=a.add(dict({Type:name('Annot'),Subtype:name('TrapNet'),P:page,Rect:[48,76,269,104],F:68,AS:name('Press'),
    AP:dict({N:dict({Press:normal}),D:dict({Press:down})}),LastModified:date,
    NM:'approved-trapping',Contents:'Approved process-color choke',M:date,Border:[0,0,0],C:[.65,.2,.45],OC:trapLayer}));
  a.body(page,{MediaBox:[0,0,320,180],LastModified:date,Annots:[trap]},
    paint([248,248,246],0,0,320,180)+'\n'+paint([70,86,97],30,137,260,2));
  const bytes=a.finish({OCProperties:dict({OCGs:[trapLayer],D:dict({Name:'Prepress',BaseState:name('ON'),Order:[trapLayer]})})});
  return {bytes,record:{file:trappingFile,version:'1.7',trap:trap.objectNumber,trapForm:normal.objectNumber}};
}
function generate() {
  mkdirSync(fixtures,{recursive:true});
  const manifest=[makeOverlays(),makeTrapping()].map(({bytes,record})=>{
    writeFileSync(join(fixtures,record.file),bytes);
    return {...record,sha256:hash(bytes)};
  });
  writeFileSync(join(fixtures,'manifest.json'),JSON.stringify(manifest,null,2)+'\n');
}

const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
})[id]};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const id=object=>'annot:'+object+':0';
const annotation=(model,object)=>model.resolve({kind:'ref',objectNumber:object,generationNumber:0}).entries;
function pixel(canvas,x,y) {
  return [...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
}
function close(actual,expected,tolerance=4) {
  assert.ok(actual.every((channel,i)=>Math.abs(channel-expected[i])<=tolerance),JSON.stringify({actual,expected,tolerance}));
}
async function raster(path,bytes,page,layers) {
  const source=createPdfPreviewDocumentSource(path,bytes,{environmentBonds,layers});
  const preview=await source.createPreviewSnapshot(value=>value,{pageOffset:page-1,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime});
  return canvas;
}
async function referenceRaster(path,page) {
  const image=await loadImage(execFileSync('pdftoppm',['-cropbox','-f',String(page),'-l',String(page),'-singlefile','-r','72','-png',path],
    {stdio:['ignore','pipe','pipe']}));
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return canvas;
}

async function verify() {
  const output=resolve(proofArgument);
  mkdirSync(output,{recursive:true});
  const results=[];
  const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
  for (const row of manifest) {
    const source=join(fixtures,row.file), bytes=readFileSync(source);
    assert.equal(hash(bytes),row.sha256);
    const model=parsePdfDocumentModel(bytes);
    assert.equal(model.header.version,row.version);
    const modern=row.version==='2.0';
    const pages=model.getPages();
    const before=await raster(source,bytes,1);
    const independent=await referenceRaster(source,1);
    const outputFile=join(output,row.file.replace('.pdf','-reopened.pdf'));
    const session=createPdf2DocumentSession(source,bytes,{environmentBonds});
    let saved;
    try {
      if (modern) {
        const selected=await raster(source,bytes,1,{annotationAppearance:{id:id(row.marks),phase:'R'}});
        close(pixel(selected,75,219),navy);
        close(pixel(before,224,181),cyan);
        close(pixel(before,75,219),navy);
        close(pixel(independent,75,219),navy);
        const rotated=await raster(source,bytes,2);
        close(pixel(rotated,169,241),cyan);
        const markLayer=model.resolve(model.catalog.entries.OCProperties).entries.OCGs[2];
        const hidden=await raster(source,bytes,1,{visibility:{['ocg:'+markLayer.objectNumber+':0']:false}});
        close(pixel(hidden,75,219),slate);
        close(pixel(hidden,224,181),cyan);
        const snapshot=await readPdfDocumentBuffer(source,bytes,{environmentBonds});
        const watermark=snapshot.pages[0].annotations.find(item=>item.id===id(row.watermark));
        assert.deepEqual(watermark.rect.map(Math.round),[244,213,312,235]);
        assert.equal(session.apply({kind:'pdf.moveAnnotation',pageNumber:1,annotationId:id(row.watermark),x:270,y:173}).changed,true);
        assert.equal(session.undo(),true); assert.equal(session.redo(),true);
      } else {
        const normal=await raster(source,bytes,1,{usage:'Print'});
        const down=await raster(source,bytes,1,{annotationAppearance:{id:id(row.trap),phase:'D'}});
        const sample=pixel(normal,159,90);
        assert.ok(Math.max(...sample)<150,sample.join(','));
        assert.deepEqual(pixel(down,159,90),sample);
        assert.ok(Math.max(...pixel(independent,159,90))<150);
        assert.equal(session.apply({kind:'pdf.moveAnnotation',pageNumber:1,annotationId:id(row.trap),x:48,y:52}).changed,true);
      }
      saved=Buffer.from(session.save());
    } finally {session.close();}
    writeFileSync(outputFile,saved);
    assert.deepEqual(saved.subarray(0,bytes.length),bytes);
    const modelAgain=parsePdfDocumentModel(saved);
    const reopened=await raster(outputFile,saved,1);
    const independentAfter=await referenceRaster(outputFile,1);
    if (modern) {
      const change=annotation(modelAgain,row.watermark);
      const settings=modelAgain.resolve(change.FixedPrint);
      assert.deepEqual(settings.entries.Matrix.map(Math.round),[1,0,0,1,40,-27]);
      assert.equal(settings.entries.H,.55);
      assert.equal(settings.entries.V,.6);
      close(pixel(reopened,250,141),cyan);
      close(pixel(reopened,224,181),slate);
      close(pixel(independentAfter,75,219),navy);
      const second=await raster(outputFile,saved,2);
      close(pixel(second,169,241),cyan);
      assert.deepEqual(annotation(modelAgain,row.otherWatermark),annotation(model,row.otherWatermark));
      assert.deepEqual(modelAgain.resolve(change.AP),model.resolve(annotation(model,row.watermark).AP));
    } else {
      const change=annotation(modelAgain,row.trap);
      assert.deepEqual(change.Rect,[48,52,269,80]);
      assert.deepEqual(change.AP,annotation(model,row.trap).AP);
      for (const surface of [reopened,independentAfter]) {
        assert.ok(Math.max(...pixel(surface,159,66))<150);
        assert.ok(Math.min(...pixel(surface,159,90))>240);
      }
    }
    for (const [name,canvas] of Object.entries({before,independent,reopened,independentAfter})) {
      writeFileSync(join(output,row.version+'-'+name+'.png'),canvas.toBuffer('image/png'));
    }
    assert.deepEqual(readFileSync(source),bytes);
    results.push({source,sourceSha256:hash(bytes),reopened:outputFile,reopenedSha256:hash(saved),status:'verified',
      version:row.version,pages:pages.length,renderers:['mokrew','Poppler']});
  }
  const lock=join(tree,'tree-lock.sha256');
  const treeLock=existsSync(lock)?readFileSync(lock,'utf8').trim():undefined;
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,verified:results.length,unverified:0},results},null,2)+'\n');
}

if (action==='generate') generate();
else await verify();
