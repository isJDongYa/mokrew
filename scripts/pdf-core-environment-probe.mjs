// Run on each host against the same dist/tree and copies of the two fixtures.
// No macOS binaries, workspace data, signing keys or host paths are required by the guest.
import {readFileSync,writeFileSync,readdirSync} from 'node:fs';
import {createRequire} from 'node:module';
import {platform,arch,release,cpus} from 'node:os';
import {join,resolve} from 'node:path';
import assert from 'node:assert/strict';
import {out,read,parse,engine,sha,sample,compile} from './pdf-core-runtime.mjs';
import {raster,environmentBonds} from './pdf-core-raster.mjs';

const require=createRequire(import.meta.url);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const folder=join(tree,'node_modules','@mokrew');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const environment={os:platform(),release:release(),arch:arch(),node:process.version,
  locale:Intl.DateTimeFormat().resolvedOptions().locale,cpu:cpus()[0]?.model,cores:cpus().length,
  canvas:require('@napi-rs/canvas/package.json').version,fonts:require('@napi-rs/canvas').GlobalFonts.families.length,
  packages:Object.fromEntries(['fflate','bidi-js','harfbuzzjs','pkijs','utif','jpeg2000'].map(k=>
    [k,JSON.parse(readFileSync('node_modules/'+k+'/package.json')).version]))};
const build=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const identity={};
for(const name of ['growth.document.pdf','document','contracts']){
  const dir=join(folder,name,'dist');
  const files=readdirSync(dir,{recursive:true}).filter(n=>n.endsWith('.js')).sort();
  identity[name]=sha(files.map(f=>f+' '+sha(readFileSync(join(dir,f)))).join('\n'));
}
const font=process.env.MOKREW_PDF_PARITY_FONT;
if (font) {
  environment.controlled=sha(readFileSync(font));
  process.env.MOKREW_PDF_TEST_FONT_MAP='standard:Courier='+resolve(font);
}
const results=[];
for(const [kind,name,initial,expected] of [
  ['field','pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf','京','中e\u0301'],
  ['table','pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf','(42.50)','123456789012']
]){
  const input=sample(name);
  const get=ast=>kind==='field'?read(ast,{scope:'fields'}).items.find(f=>f.name==='contact.city'):
    read(ast,{scope:'tables',page:1,tableRow:2,tableColumn:3}).items[0];
  const value=ast=>{const i=get(ast);return kind==='field'?i.value:i.text};
  const start=performance.now();
  const s=open(name,input,{environmentBonds});
  const a=s.ast(),item=get(a);
  assert.equal(value(a),initial);
  const opened=performance.now();
  const edit=kind==='field'?{operation:'setFormFieldValue',fieldName:'contact.city',value:expected}:
    {operation:'replaceTableCellText',pageNumber:1,tableId:item.table,tableRow:2,tableColumn:3,
     documentId:item.parts[0].selection.documentId,revision:item.parts[0].selection.revision,confirmInferred:true,text:expected};
  s.apply(edit);
  const after=s.ast();
  assert.equal(value(after),expected);
  s.undo();assert.equal(s.ast(),a);
  s.redo();assert.equal(s.ast(),after);
  const edited=performance.now();
  const bytes=compile(after);
  const dest=join(out,kind+'.pdf');
  writeFileSync(dest,bytes);
  s.close();
  const b=parse(readFileSync(dest),{environmentBonds});
  assert.equal(value(b),expected);
  assert.equal(b.model.objectReferences.unresolved.length,0);
  assert.deepEqual(sample(name),input);
  const reopened=performance.now();
  const pixels=[];
  const fonts=[...new Set(read(b,{scope:'text',page:1,fontDiagnostics:true},{environmentBonds}).items.map(i=>{
    const f=i.fontDiagnostics;
    return JSON.stringify([i.fontName,f?.requested,f?.matched,f?.sha256]);
  }))].map(f=>JSON.parse(f));
  for(let page=1;page<=b.pages.length;page++){
    const png=await raster(name,b,page,1);
    const canvas=require('@napi-rs/canvas');
    const image=await canvas.loadImage(png);
    const context=canvas.createCanvas(image.width,image.height).getContext('2d');
    context.drawImage(image,0,0);
    pixels.push({width:image.width,height:image.height,sha:sha(context.getImageData(0,0,image.width,image.height).data)});
  }
  const stamp=performance.now();
  results.push({kind,name,source:sha(input),initial,value:value(b),saved:sha(bytes),pages:b.pages.length,
    revisions:b.model.xref.revisions.length,fonts,pixels,
    ms:{open:opened-start,editAndHistory:edited-opened,saveAndReopen:reopened-edited,raster:stamp-reopened}});
}
const evidence={build,identity,environment,results,probe:sha(readFileSync(new URL(import.meta.url)))};
writeFileSync(join(out,'platform.json'),JSON.stringify(evidence,null,2));
console.log('MOKREW_PLATFORM '+JSON.stringify(evidence));
