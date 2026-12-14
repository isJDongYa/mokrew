// Offline comparison of real reference-application artifacts with coreMatrix.
// Usage: node scripts/docx-reference-report.mjs <coreMatrix/artifacts> <reference> <core-completion/artifacts> <out> <WPS version>
// reference/matrix contains the seven k264-*-input.docx copies and matching
// WPS PDFs. reference/wps contains Legacy-{vml,wordart,wps}.docx from k176-*,
// and RoundTrip04.docx saved by WPS after prefixing the title with 【回验】.
// Each has a PDF exported locally from WPS. No application launch or upload.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, mkdirSync, writeFileSync } from 'node:fs';
import { resolve, join } from 'node:path';
import { createCanvas } from '@napi-rs/canvas';
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { unzipSync } from 'fflate';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
const [matrix,ref,checked,out]=process.argv.slice(2,6).map(p=>resolve(p));
const wpsVersion=process.argv[6];
assert.ok(wpsVersion,'Record the version of WPS that produced the references');
mkdirSync(out,{recursive:true});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const read=file=>JSON.parse(readFileSync(file,'utf8'));
const save=(name,value)=>writeFileSync(join(out,name),JSON.stringify(value,null,2)+'\n');
const compact=text=>text.normalize('NFKC').replace(/[\s\u200b-\u200f\u202a-\u202e]/gu,'');
const signature=path=>Object.fromEntries(Object.entries(unzipSync(readFileSync(path))).filter(([p])=>!p.endsWith('/')).map(([p,b])=>[p,sha(b)]));
function sameInput(a,b){
  // ZIP timestamps may change. Compare every uncompressed part before
  // using the external evidence, including relationships and media.
  assert.deepEqual(signature(a),signature(b),'Reference input is stale for '+b);
  return {file:b,sha256:sha(readFileSync(b)),matchesAllParts:true};
}
async function inspect(path,stem){
  const data=readFileSync(path);
  const pdf=getDocument({data:Uint8Array.from(data),isEvalSupported:false,verbosity:0});
  const pages=[];
  try{
    const doc=await pdf.promise;
    for(let i=1;i<=doc.numPages;i++){
      const page=await doc.getPage(i);
      const viewport=page.getViewport({scale:1});
      const canvas=createCanvas(Math.ceil(viewport.width),Math.ceil(viewport.height));
      const ctx=canvas.getContext('2d');
      await page.render({canvas,canvasContext:ctx,viewport}).promise;
      const snapshot=canvas.toBuffer('image/png');
      const png=join(out,stem+'-'+i+'.png');
      writeFileSync(png,snapshot);
      const items=(await page.getTextContent()).items.filter(v=>v.str);
      const text=items.map(v=>v.str).join('');
      const {fnArray}=await page.getOperatorList();
      const fonts=[...new Set(items.map(item=>item.fontName))].map(key=>
        page.commonObjs.has(key)?page.commonObjs.get(key)?.name??key:key);
      pages.push({page:i,widthPt:viewport.width,heightPt:viewport.height,fonts,text,
        firstBaselinePt:items[0]?.transform.slice(4),lastBaselinePt:items.at(-1)?.transform.slice(4),
        png,raster:sha(snapshot),images:fnArray.filter(op=>op===OPS.paintImageXObject||op===OPS.paintInlineImageXObject).length,
        paths:fnArray.filter(op=>op===OPS.constructPath).length});
      page.cleanup();
    }
  }finally{await pdf.destroy()}
  assert.ok(pages.some(p=>p.text.trim()),path);
  return {path,sha256:sha(data),pages};
}
const reference={wpsVersion,environment:{system:Intl.DateTimeFormat().resolvedOptions(),fontSource:'PDF embedded names and page display CSS families',paper:'PDF size in points per page',preset:'Standard PDF, high quality, local folder, AI bookmarks off'},word:{status:'not-run',reason:'Word is unavailable on the reference Mac'},target:'local WPS',groups:[]};
for(const item of read(join(matrix,'matrix.json'))){
  const stem='k264-'+item.tag;
  const input=stem+'-input.docx';
  const file=sameInput(join(matrix,input),join(ref,'matrix',input));
  const wps=await inspect(join(ref,'matrix',stem+'-input.pdf'),stem+'-wps');
  const engine=await inspect(join(matrix,stem+'-output.pdf'),stem+'-engine');
  assert.equal(item.pdfHash,engine.sha256);
  const categories=new Set();
  if(wps.pages.length!==engine.pages.length)categories.add('page-count');
  const textOf=p=>compact(p.pages.map(p=>p.text).join(''));
  const sameAlphabet=(a,b)=>[...a].sort().join('')===[...b].sort().join('');
  if(textOf(wps)!==textOf(engine))categories.add(sameAlphabet(textOf(wps),textOf(engine))?'pdf-text-order':'extracted-char-difference');
  const match=item.tag==='03'?/NB-\d{3}/gu:item.tag==='79'?/\d\d·/gu:item.tag==='09'?/\d{1,2}:30/gu:null;
  const anchors=pdf=>pdf.pages.map(page=>compact(page.text).match(match)??[]);
  if(match){
    item.anchors={wps:anchors(wps),engine:anchors(engine)};
    assert.ok(item.anchors.wps.flat().length>0);
    const ids=parts=>parts.flat().sort();
    assert.deepEqual(ids(item.anchors.engine),ids(item.anchors.wps));
  }
  const deltas=Array.from({length:Math.max(wps.pages.length,engine.pages.length)},(_,i)=>{
    const a=wps.pages[i],b=engine.pages[i];
    if(!a||!b)return {page:i+1,missingFrom:a?'Mokrew':'WPS'};
    const size=[b.widthPt-a.widthPt,b.heightPt-a.heightPt];
    if(size.some(v=>Math.abs(v)>1))categories.add('paper-size-or-order');
    if(!sameAlphabet(compact(a.text),compact(b.text)))categories.add('page-content-or-break');
    if(a.raster!==b.raster)categories.add('raster');
    if(a.images!==b.images)categories.add('image-count');
    return {page:i+1,deltaPt:size,textSame:compact(a.text)===compact(b.text),rasterSame:a.raster===b.raster};
  });
  console.log(item.tag,wps.pages.length,engine.pages.length,[...categories].join(','));
  reference.groups.push({...item,source:join(matrix,stem+'-source.docx'),input:file,wps,engine,deltas,categories:[...categories]});
}
assert.equal(new Set(reference.groups.map(r=>r.tag)).size,7);
save('reference.json',reference);
const legacy=[];
for(const kind of ['vml','wordart','wps']){
  const stem='Legacy-'+kind;
  const input=sameInput(join(checked,'k176-'+kind+'.docx'),join(ref,'wps',stem+'.docx'));
  const wps=await inspect(join(ref,'wps',stem+'.pdf'),stem);
  const d=open(stem+'.docx',readFileSync(input.file));
  const drawings=d.read({scope:'drawings'}).word.items;
  const text=wps.pages.map(page=>page.text).join('');
  console.log(kind,drawings.length,text.slice(0,60),wps.pages.map(p=>[p.paths,p.images]));
  assert.ok(drawings.length);
  assert.match(text,/注/u);
  if(kind==='vml'){
    assert.equal(drawings.length,5);
    assert.ok(wps.pages[0].paths>=4&&wps.pages[0].images>=1);
  }
  if(kind==='wordart')assert.ok(drawings.some(d=>d.text==='Gauge record'&&d.objectKind==='text-box'));
  if(kind==='wps')assert.match(compact(text),/WPSTEXTBOXEXTENSIONWITNESS/u);
  legacy.push({kind,input,drawings,wps});d.close();
}
save('legacy.json',{wpsVersion,legacy});
const input=join(ref,'matrix','k264-04-input.docx');
const path=join(ref,'wps','RoundTrip04.docx');
const prior=open(input,readFileSync(input)),after=open(path,readFileSync(path));
const wps=await inspect(join(ref,'wps','RoundTrip04.pdf'),'roundtrip');
assert.equal(wps.pages.length,3);
assert.ok(compact(wps.pages[0].text).includes('回验'));
function semantic(d){
  const {blocks,styleSheet}=d.ast().word;
  const title=styleSheet.styles.find(s=>s.id===blocks[0].styleId);
  return {text:blocks.map(b=>b.text),titleStyle:title?.name,
    listLevels:blocks.filter(b=>b.numberingId).map(b=>b.numberingLevel),
    emphasis:blocks[3].runs.map(r=>({text:r.text,bold:!!r.bold,italic:!!r.italic,underline:!!r.underline}))};
}
const before=semantic(prior),returned=semantic(after);
const expected=structuredClone(before);
expected.text[0]='【回验】'+expected.text[0];
assert.deepEqual(returned,expected);
const paragraphId=after.ast().word.blocks[1].id;
const suffix='已核。';
const offset=returned.text[1].length;
const receipt=after.apply({kind:'word.editTextSelection',paragraphId,startOffset:offset,endOffset:offset,text:suffix});
assert.ok(receipt.changed);
expected.text[1]+=suffix;
assert.deepEqual(semantic(after),expected);
assert.ok(after.undo());assert.deepEqual(semantic(after),returned);
assert.ok(after.redo());assert.deepEqual(semantic(after),expected);
const result=join(out,'roundtrip-final.docx');
writeFileSync(result,after.save());
prior.close();after.close();
const cold=open(result,readFileSync(result));
assert.deepEqual(semantic(cold),expected);cold.close();
save('roundtrip.json',{wpsVersion,wps,word:reference.word,input,path,result,
  sha256:[input,path,result].map(f=>sha(readFileSync(f))),before,returned,expected,undo:true,redo:true,cold:true});
console.log('Round trip',expected.text.length,'blocks',expected.listLevels.length,'numbered');
