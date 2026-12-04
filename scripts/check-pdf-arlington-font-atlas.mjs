import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {dirname,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [mode,sourceDir,reportDir]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode) && sourceDir && reportDir);
const fixtures=resolve(sourceDir),output=resolve(reportDir);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(pkg,file)).href);
const runtime=file=>load('engine/pdfRuntime/'+file);
const {create}=await load('format.js');
const {createPdfFile,createPdfIncrementalUpdate}=await runtime('document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await runtime('document/pdfDocumentModel.js');
const {decodePdfEmbeddedStreamData}=await runtime('filters/pdfEmbeddedStreamData.js');
const {parsePdfTrueTypeFont}=await runtime('font/pdfTruetype.js');
const {pdfSfntTableSlice,readPdfSfntTables}=await runtime('font/pdfTruetypeReader.js');
const {buildPdfEncodingMaps}=await runtime('font/pdfEncodingMaps.js');
const {pdfGlyphWidth}=await runtime('font/pdfFontMetrics.js');
const {effectivePdfVersion}=await runtime('document/pdfDocumentHeader.js');
const {extractPdfFontStructures}=await runtime('document/pdfFontStructure.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const source=join(fixtures,'pdf20-embedded-font-atlas.pdf');
const manifestPath=join(fixtures,'manifest.json');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const refKey=value=>value.objectNumber+':'+value.generationNumber;
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(text,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(text)});
const signal=new AbortController().signal;
const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});

const templates={
  truetype:'pdf-60-native-cid-vertical-and-cff-fonts.pdf',
  cidCff:'arlington-stream-families/pdf17-cid-keyed-cff-font-file.pdf',
  type1:'arlington-stream-families/pdf17-type1-font-program-stream.pdf',
};
const metrics={Leading:125,StemH:82,AvgWidth:650};
const cffVertical=[100,[-840,300,710,-650,325,710]];
const panose=Buffer.from([0,0,2,0,5,0,0,0,0,0,0,0]);
const proportionalMetrics={Leading:120,AvgWidth:600,MaxWidth:600,MissingWidth:600};

function generate() {
  const readSource=file=>readFileSync(join(dirname(fixtures),file));
  const objects=[];
  const add=(value=null)=>{
    const pointer=ref(objects.length+1);
    objects.push({ref:pointer,value});
    return pointer;
  };
  const put=(pointer,value)=>{objects[pointer.objectNumber-1].value=value};
  const root=add(),pages=add();
  const kids=[];
  function importer(model) {
    const references=new Map();
    function clone(value) {
      if (Array.isArray(value)) return value.map(clone);
      if (value?.kind==='dict') return dict(Object.fromEntries(Object.entries(value.entries).map(([key,item])=>[key,clone(item)])));
      if (value?.kind==='stream') return {kind:'stream',dict:clone(value.dict),data:value.data};
      if (value?.kind!=='ref') return value;
      const key=refKey(value);
      if (references.has(key)) return references.get(key);
      const pointer=add();
      references.set(key,pointer);
      put(pointer,clone(model.resolve(value)));
      return pointer;
    }
    return clone;
  }
  const fontName=name('Helvetica');
  const captionDescriptor=add(dict({Type:name('FontDescriptor'),FontName:fontName,Flags:32,
    FontBBox:[-166,-225,1000,931],ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88}));
  const captionFont={Type:name('Font'),Subtype:name('Type1'),BaseFont:fontName,Encoding:name('WinAnsiEncoding')};
  const encoding=buildPdfEncodingMaps(new Map(),dict(captionFont));
  const captionMetrics={displayName:'Helvetica',subtype:'Type1',encodingGlyphNames:encoding.glyphNames,firstChar:32,widths:[],
    cidWidths:new Map(),defaultWidth:0};
  const captionWidths=Array.from({length:95},(_,i)=>pdfGlyphWidth(captionMetrics,i+32,String.fromCharCode(i+32)));
  const caption=add(dict({...captionFont,FirstChar:32,LastChar:126,Widths:captionWidths,FontDescriptor:captionDescriptor}));
  function page(label,resource,art) {
    const content=add(stream('1 g 0 0 420 280 re f 0 g BT /Caption 13 Tf 30 245 Td ('+label+') Tj ET\n'+art));
    kids.push(add(dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,420,280],
      Resources:dict({Font:dict({F:resource,Caption:caption})}),Contents:content})));
  }
  const ttBytes=readSource(templates.truetype);
  const tt=parsePdfDocumentModel(ttBytes);
  const ttClone=importer(tt);
  const sourceDescriptor=tt.resolve(ref(11)).entries;
  const program=decodePdfEmbeddedStreamData(tt.objects,tt.resolve(sourceDescriptor.FontFile2));
  const sfnt=readPdfSfntTables(program);
  const os=pdfSfntTableSlice(program,sfnt,'OS/2');
  const ttf=parsePdfTrueTypeFont(program);
  assert.ok(ttf && os);
  const nameBytes=os.subarray(30,42);
  const stateCff={kind:'hex-bytes',data:panose};
  const {FontFile2,...standardDescriptor}=sourceDescriptor;
  const openType=add(stream(program,{Subtype:name('OpenType'),Length1:program.length}));
  const simpleDescriptor=add(dict({...standardDescriptor,Flags:32,Leading:125,FontFile3:openType}));
  const widths=[65,66].map(code=>Math.round(ttf.advanceWidth(ttf.glyphIndexForCodePoint(code))*1000/ttf.unitsPerEm));
  assert.ok(widths.every(width=>width>0));
  const simple=add(dict({Type:name('Font'),Subtype:name('TrueType'),BaseFont:standardDescriptor.FontName,
    FirstChar:65,LastChar:66,Widths:widths,FontDescriptor:simpleDescriptor,Encoding:name('WinAnsiEncoding')}));
  page('OpenType TrueType outlines',simple,'0 g BT /F 62 Tf 50 140 Td (AB) Tj ET');

  const ttVertical=tt.resolve(ref(7)).entries;
  const oldCid=tt.resolve(ttVertical.DescendantFonts[0]).entries;
  const ttDescriptor=add(dict({...standardDescriptor,FontFile2:ttClone(FontFile2),StemH:72,Lang:name('en'),
    Style:dict({Panose:{kind:'hex-bytes',data:nameBytes}})}));
  const newTtCid=add(dict({...ttClone(dict(oldCid)).entries,FontDescriptor:ttDescriptor}));
  const trueTypeCid=add(dict({...ttClone(dict(ttVertical)).entries,DescendantFonts:[newTtCid]}));
  page('TrueType CID vertical metrics',trueTypeCid,'0 g BT /F 39 Tf 100 208 Td <4181018102> Tj ET');

  const cffBytes=readSource(templates.cidCff);
  const cff=parsePdfDocumentModel(cffBytes);
  const cffClone=importer(cff);
  const cffTop=cff.resolve(ref(11)).entries;
  const cffSub=cff.resolve(cffTop.DescendantFonts[0]).entries;
  const oldCffDescriptor=cff.resolve(cffSub.FontDescriptor).entries;
  const cffProgram=decodePdfEmbeddedStreamData(cff.objects,cff.resolve(oldCffDescriptor.FontFile3));
  const cffDescriptor=add(dict({...oldCffDescriptor,...metrics,
    FontFile3:add(stream(cffProgram,{Subtype:name('CIDFontType0C')})),
    Style:dict({Panose:stateCff}),Lang:name('en')}));
  const newCffCid=add(dict({...cffClone(dict(cffSub)).entries,FontDescriptor:cffDescriptor,W:[100,[650,650]],DW2:[880,-1000],
    W2:cffVertical}));
  const type0=add(dict({...cffClone(dict(cffTop)).entries,Encoding:name('Identity-V'),DescendantFonts:[newCffCid]}));
  page('CID keyed CFF and W2 offsets',type0,'.1 .39 .68 rg BT /F 62 Tf 100 190 Td <00640065> Tj ET');

  const oldType1Bytes=readSource(templates.type1);
  const oldType1=parsePdfDocumentModel(oldType1Bytes);
  const type1Clone=importer(oldType1);
  const type1=oldType1.resolve(ref(5)).entries;
  const type1Descriptor=oldType1.resolve(type1.FontDescriptor).entries;
  const type1File=oldType1.resolve(type1Descriptor.FontFile);
  const type1Program=decodePdfEmbeddedStreamData(oldType1.objects,type1File);
  const type1Lengths=Object.fromEntries(['Length1','Length2','Length3'].map(key=>[key,type1File.dict.entries[key]]));
  const newType1Descriptor=add(dict({...type1Descriptor,Leading:118,FontFile:add(stream(type1Program,type1Lengths))}));
  const darkGarden=add(dict({...type1Clone(dict(type1)).entries,FontDescriptor:newType1Descriptor}));
  page('Type 1 program and leading',darkGarden,'0 g BT /F 49 Tf 48 135 Td (TYPE ONE) Tj ET');

  // Adobe-Japan1-UCS2 maps CIDs 34 and 35 to A and B.
  const gids=Buffer.alloc(36*2);
  gids.writeUInt16BE(ttf.glyphIndexForCodePoint(65),34*2);
  gids.writeUInt16BE(ttf.glyphIndexForCodePoint(66),35*2);
  const {FontName:fixtureName,...defaultMetrics}=standardDescriptor;
  const proportional=add(dict({...defaultMetrics,FontName:name(fixtureName.value+'-Proportional'),...proportionalMetrics}));
  const subsetDescriptor=add(dict({...standardDescriptor,FontFile2:ttClone(FontFile2),
    FD:dict({Proportional:proportional})}));
  const japan1=add(dict({Type:name('Font'),Subtype:name('CIDFontType2'),BaseFont:fixtureName,
    CIDSystemInfo:dict({Registry:'Adobe',Ordering:'Japan1',Supplement:0}),FontDescriptor:subsetDescriptor,
    CIDToGIDMap:add(stream(gids)),DW:600,W:[34,widths]}));
  const japanUnicode=add(stream(`/CIDInit /ProcSet findresource begin
12 dict begin begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def
/CMapName /EchoAtlasJapan1UTF16 def /CMapType 2 def
1 begincodespacerange <0000> <FFFF> endcodespacerange
2 beginbfchar <0022> <0041> <0023> <0042> endbfchar
endcmap CMapName currentdict /CMap defineresource pop end end`));
  const classes=add(dict({Type:name('Font'),Subtype:name('Type0'),BaseFont:fixtureName,Encoding:name('Identity-H'),
    DescendantFonts:[japan1],ToUnicode:japanUnicode}));
  page('Adobe Japan1 proportional glyph metrics',classes,'0 g BT /F 62 Tf 50 140 Td <00220023> Tj ET');

  put(pages,dict({Type:name('Pages'),Count:kids.length,Kids:kids}));
  put(root,dict({Type:name('Catalog'),Pages:pages}));
  const info=add(dict({Title:'Embedded font coverage atlas'}));
  const authored=createPdfFile(objects,root,info,'2.0');
  writeFileSync(source,authored);
  writeFileSync(manifestPath,JSON.stringify({
    file:'pdf20-embedded-font-atlas.pdf',version:'2.0',sha256:hash(authored),
    inputHashes:Object.fromEntries(Object.values(templates).map(file=>[file,hash(readSource(file))])),
    cffFont:newCffCid.objectNumber,pages:kids.length,panose:[...panose],cffVertical,metrics,
  },null,2)+'\n');
}

async function pigment(bytes,predicate) {
  const image=await loadImage(bytes);
  const target=createCanvas(image.width,image.height);
  const ctx=target.getContext('2d');
  ctx.drawImage(image,0,0);
  const top=Math.round(image.height*.19);
  const pixels=ctx.getImageData(0,top,image.width,image.height-top).data;
  let count=0;
  for(let i=0;i<pixels.length;i+=4) if (predicate(pixels[i],pixels[i+1],pixels[i+2],pixels[i+3])) count++;
  return count;
}

async function open(id,bytes,file) {
  const model=parsePdfDocumentModel(bytes);
  assert.equal(effectivePdfVersion(model),'2.0');
  execFileSync(qpdf,['--check',file]);
  await driver.open({id,name:'Embedded font atlas',bytes,history:[],cursor:0,cleanCursor:0});
  const fonts=extractPdfFontStructures(model).filter(font=>font.resourceName==='F');
  assert.deepEqual(fonts.map(font=>[font.subtype,font.embeddedFont.kind]),[
    ['TrueType','FontFile3'],['Type0','FontFile2'],['Type0','FontFile3'],['Type1','FontFile'],['Type0','FontFile2'],
  ]);
  assert.deepEqual(fonts[1].cidDescriptor.language,'en');
  assert.equal(fonts[1].descriptorMetrics.StemH,72);
  assert.equal(fonts[0].descriptorMetrics.Leading,125);
  assert.equal(fonts[3].descriptorMetrics.Leading,118);
  assert.deepEqual(fonts[2].cidDescriptor,{language:'en',panose:[...panose]});
  assert.deepEqual(Object.entries(metrics).map(([key,value])=>[key,fonts[2].descriptorMetrics[key]]),Object.entries(metrics));
  assert.equal(fonts[2].writingMode,1);
  assert.equal(fonts[2].verticalWidthCount,2);
  assert.equal(fonts[4].cidSystemInfo.ordering,'Japan1');
  const proportional=fonts[4].cidDescriptor.glyphClassMetrics.Proportional;
  assert.deepEqual(Object.fromEntries(Object.keys(proportionalMetrics).map(key=>[key,proportional[key]])),proportionalMetrics);
  return {model,fonts};
}

const render=async(id,file)=>Promise.all([1,2,3,4,5].map(async page=>{
  const bytes=Buffer.from((await driver.render(id,page,signal)).bytes);
  const poppler=execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',file]);
  const colors=page===3 ? (r,g,b,a)=>a===255&&r<60&&g>65&&b>140 : (r,g,b,a)=>a===255&&Math.max(r,g,b)<75;
  writeFileSync(join(output,id+'-'+page+'-echo.png'),bytes);
  writeFileSync(join(output,id+'-'+page+'-poppler.png'),poppler);
  const ink=await pigment(bytes,colors);
  const refInk=await pigment(poppler,colors);
  assert.ok(ink>35,JSON.stringify({page,ink}));
  assert.ok(refInk>35,JSON.stringify({page,refInk}));
  return {echo:hash(bytes),poppler:hash(poppler)};
}));

mkdirSync(fixtures,{recursive:true});
mkdirSync(output,{recursive:true});
if (mode==='generate') generate();
const manifest=JSON.parse(readFileSync(manifestPath,'utf8'));
const bytes=readFileSync(source);
assert.equal(hash(bytes),manifest.sha256);
try {
  const original=await open('original',bytes,source);
  const before=await render('original',source);
  const cid=ref(manifest.cffFont);
  const cff=original.model.resolve(cid);
  assert.deepEqual(cff.entries.W2,cffVertical);
  const positions=Buffer.from(createPdfIncrementalUpdate(original.model,{objects:[
    {ref:cid,value:dict({...cff.entries,W2:[100,[-1000,650,550,-1000,550,550]]})},
  ]}));
  await driver.open({id:'changed-w2',name:'W2 position control',bytes:positions,history:[],cursor:0,cleanCursor:0});
  assert.notEqual(hash(Buffer.from((await driver.render('changed-w2',3,signal)).bytes)),before[2].echo);
  driver.apply('original',{kind:'pdf.setMetadata',values:{Title:'Embedded font atlas revision'}});
  const saved=Buffer.from(await driver.serialize('original',false));
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const reopened=join(output,'font-atlas-native-reopened.pdf');
  writeFileSync(reopened,saved);
  const next=await open('reopened',saved,reopened);
  assert.deepEqual(next.fonts,original.fonts);
  const after=await render('reopened',reopened);
  assert.deepEqual(after,before);
  const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock,files:1,verified:1,unverified:0},
    results:[{source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),version:'2.0',pages:manifest.pages,status:'verified',
      edit:'pdf.setMetadata',fontResources:next.fonts,sourceRender:before,reopenedRender:after}],
  },null,2)+'\n');
  console.log('Verified font atlas pages, glyph class metrics, vertical geometry and byte-preserved native reopen.');
} finally {
  await driver.release();
}
