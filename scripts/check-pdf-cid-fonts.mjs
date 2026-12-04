import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { cidFixture,buildCidFixture,assertCidPixels,width,height } from './pdf-cid-font-fixture.mjs';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-cid-fonts');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const module=name=>import(pathToFileURL(join(runtime,name)));
const { readPdfDocumentBuffer,createPdfPreviewDocumentSource }=await module('pdfEngine.js');
const { parsePdfDocumentModel }=await module('document/pdfDocumentModel.js');
const { createPdf2DocumentSession }=await module('editing/pdfDocumentSession.js');
const { parsePdfToUnicodeCMap }=await module('font/pdfToUnicodeCmap.js');
const { renderPdfPageToCanvas }=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const pixels=canvas=>(x,y)=>[...canvas.getContext('2d').getImageData(x,y,1,1).data];

function inspect(view) {
  const fonts = new Map(view.fontResources.map(font=>[font.resourceName,font]));
  assert.deepEqual(['H','V','OpenType','TypeOne'].map(name=>[fonts.get(name).subtype,fonts.get(name).writingMode]),
    [['Type0',0],['Type0',1],['Type1',0],['Type1',0]]);
  assert.deepEqual(fonts.get('H').encodingCMap.codeSpaceRanges,[
    {bytes:1,min:0,max:127},{bytes:2,min:33024,max:33279},{bytes:2,min:33280,max:33535},
  ]);
  assert.equal(fonts.get('H').cidWidthCount,4);
  assert.deepEqual(fonts.get('V').verticalDefaultWidth,[930,-1300]);
  assert.equal(fonts.get('V').verticalWidthCount,3);
  assert.deepEqual(fonts.get('H').cidToGidMap,{kind:'stream',entries:104});
  assert.equal(fonts.get('OpenType').embeddedFont.subtype,'OpenType');
  assert.equal(fonts.get('TypeOne').embeddedFont.subtype,'Type1C');
  assert.equal(fonts.get('OpenType').encoding,'WinAnsiEncoding');
  assert.deepEqual(fonts.get('TypeOne').simpleEncoding,{base:'MacRomanEncoding',differences:[{code:65,glyph:'B'},{code:66,glyph:'A'}]});
  assert.deepEqual(fonts.get('H').subset,{prefix:'CIDAAA',baseName:'EchoAtlasFixture-Regular'});
  assert.deepEqual(fonts.get('OpenType').subset,{prefix:'CFFAAA',baseName:'EchoCffFixture-Regular'});
  assert.equal(fonts.get('TypeOne').subset.prefix,'CFFBBB');
  const descriptor=fonts.get('H').descriptorMetrics;
  assert.deepEqual(descriptor.FontBBox,[0,-200,600,800]);
  assert.deepEqual([descriptor.Ascent,descriptor.Descent,descriptor.CapHeight,descriptor.XHeight,
    descriptor.StemV,descriptor.ItalicAngle,descriptor.MissingWidth],[800,-200,650,510,70,0,599]);
  const page=view.pages[0];
  const embedded=page.textItems.filter(item=>item.fontSource==='embedded')
    .sort((left,right)=>left.contentSource.operatorIndex-right.contentSource.operatorIndex
      || left.contentSource.textOperandIndex-right.contentSource.textOperandIndex);
  assert.deepEqual(embedded.map(item=>item.text),['Ω字🚀�','Ω字','🚀','�','AB','BA']);
  assert.ok(embedded.every(item=>item.glyphOutlineStatus==='rendered'));
  const observed=embedded[0].sourceCodes;
  assert.deepEqual(observed.map(item=>[item.hex,item.cid,item.unicodeMapped]),[
    ['41',100,true],['8101',101,true],['8102',102,true],['8200',103,false],
  ]);
  assert.deepEqual(embedded.filter(item=>item.writingMode===1).map(({x,y})=>[x,y]),[[276,268],[276,159],[276,102]]);
  const verticalRuns=page.renderOps.filter(item=>item.type==='showGlyphRun').filter(item=>item.glyphs[1]===.05);
  const glyphOrigins=verticalRuns.flatMap(({glyphs})=>Array.from({length:glyphs.length/7},(_,i)=>glyphs.slice(i*7+5,i*7+7)));
  assert.deepEqual(glyphOrigins,[[260,232],[259,183],[261,119],[262.25,55.5]]);
}

async function render(path,phase){
  const bytes=readFileSync(path);
  const view=await readPdfDocumentBuffer(path,bytes);
  inspect(view);
  const page=view.pages[0];
  const canvas=createCanvas(width,height);
  await renderPdfPageToCanvas({canvas,page,renderResources:page.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
  writeFileSync(join(output,'pdf-60-'+phase+'-echo.png'),canvas.toBuffer('image/png'));
  assertCidPixels(pixels(canvas),'mokrew '+phase);
  const comparison=join(output,'pdf-60-'+phase+'-poppler');
  execFileSync('pdftoppm',['-r','72','-png','-singlefile',path,comparison]);
  const png=await loadImage(comparison+'.png');
  const reference=createCanvas(width,height);
  reference.getContext('2d').drawImage(png,0,0);
  assertCidPixels(pixels(reference),'Poppler '+phase);
  return view;
}
test('CID mapping, vertical displacements, font subsets, CFF and original Unicode codes render after native save and reopen',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(fixtures,cidFixture);
  const bytes=readFileSync(path);
  const original=parsePdfDocumentModel(bytes);
  const fonts={ttf:original.resolve(ref(13)).data,otf:original.resolve(ref(17)).data,cff:original.resolve(ref(20)).data};
  assert.deepEqual(bytes,buildCidFixture(fonts));
  const cmap=parsePdfToUnicodeCMap(original.resolve(ref(14)));
  assert.deepEqual(['41','8101','8102','70','71','72','8200'].map(hex=>cmap.get(hex)),['Ω','字','🚀','a','b','c',undefined]);
  await render(path,'before');
  const source=createPdfPreviewDocumentSource(path,bytes);
  const otf=await source.readFontResourceBuffer('pdf-font:15:0:OpenType');
  assert.deepEqual(otf.buffer,fonts.otf);
  const update=createPdf2DocumentSession(path,bytes);
  const text='CID atlas saved';
  assert.equal(update.apply({kind:'pdf.appendText',pageNumber:1,x:20,y:21,fontSize:8,text}).changed,true);
  const saved=update.serialize();
  assert.deepEqual(Buffer.from(saved.subarray(0,bytes.length)),bytes);
  const copy=join(output,'pdf-60-native-cid-saved-reopened.pdf');
  writeFileSync(copy,saved);
  const parsed=parsePdfDocumentModel(saved);
  for(let number=4;number<=20;number++) assert.deepEqual(parsed.resolve(ref(number)),original.resolve(ref(number)));
  const reopened=await render(copy,'reopened');
  assert.ok(reopened.pages[0].text.includes(text));
});
