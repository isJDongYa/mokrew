// node --expose-gc scripts/measure-docx-scale.mjs <test1 copy> <report directory>
import assert from 'node:assert/strict';
import {channel} from 'node:diagnostics_channel';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createCanvas} from '@napi-rs/canvas';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {createDocxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

if(!global.gc)throw new Error('Run with --expose-gc');
const root=resolve(process.argv[2],'__echoink_document_fixtures__','docx'),out=resolve(process.argv[3]);
const name='docx-23-valve-marker-pictures.docx',path=join(root,name),source=readFileSync(path);
const hash=data=>createHash('sha256').update(data).digest('hex');
const initial=hash(source),report={initial,samples:[],ratios:[]};
mkdirSync(out,{recursive:true});
const record=()=>writeFileSync(join(out,'scale.json'),JSON.stringify(report,null,2)+'\n');
const ns=channel('mokrew.docx.engine'),main='word/document.xml';
function prepare(kind,n){
  const parts=unzipSync(source);
  if(kind==='pixels'){
    const canvas=createCanvas(2048,n),ctx=canvas.getContext('2d');
    for(let y=0;y<n;y++){
      ctx.fillStyle='rgb('+(y%256)+','+(y%127)+','+(y%223)+')';ctx.fillRect(0,y,2048,1);
    }
    const part=Object.keys(parts).find(p=>/^word\/media\/.*\.png$/iu.test(p));assert.ok(part);
    parts[part]=canvas.toBuffer('image/png');
    return {bytes:zipSync(parts),part};
  }
  const para=text=>'<w:p><w:r><w:t>'+text+'</w:t></w:r></w:p>';
  const tableRow='<w:tr>'+('<w:tc>'+para('Cell 行')+'</w:tc>').repeat(2)+'</w:tr>';
  const field='<w:p><w:fldSimple w:instr="REF Station"><w:r><w:t>0</w:t></w:r></w:fldSimple></w:p>';
  const body=para('Stable input')+(kind==='rows'?'<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'+tableRow.repeat(n)+'</w:tbl>':
    kind==='characters'?para('AB中文'.repeat(n/4)):
    kind==='sections'?'<w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr></w:p>'.repeat(n):
    kind==='fields'?'<w:p><w:bookmarkStart w:id="7" w:name="Station"/><w:r><w:t>Gate</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>'+field.repeat(n):'');
  parts[main]=strToU8(strFromU8(parts[main]).replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'<w:sectPr/></w:body>'));
  return {bytes:zipSync(parts)};
}
function exercise(kind,n){
  const {bytes,part}=prepare(kind,n),digest=hash(bytes);
  const phases={};
  const run=(key,fn)=>{
    const before=process.memoryUsage(),start=performance.now(),result=fn(),elapsed=performance.now()-start,after=process.memoryUsage();
    phases[key]={ms:Number(elapsed.toFixed(3)),heapDelta:after.heapUsed-before.heapUsed,rss:after.rss,external:after.external};
    return result;
  };
  global.gc();
  const controller=new AbortController();
  const stop=event=>{if(event.stage==='read-xml')controller.abort(new Error('cancel-layout'))};
  ns.subscribe(stop);
  try{run('abortOpen',()=>assert.throws(()=>open(name,bytes,{signal:controller.signal}),/cancel-layout/u))}
  finally{ns.unsubscribe(stop)}
  run('limit',()=>assert.throws(()=>open(name,bytes,{archiveLimits:{maxCompressedBytes:bytes.length-1}}),e=>e.category==='docx-resource-limit'||e.code==='docx-resource-limit'));
  const d=run('open',()=>open(name,bytes));
  try{
    run('read',()=>d.read({scope:'digest'}));
    const blocks=d.ast().word.blocks;
    const p=blocks.find(p=>p.type==='paragraph'&&p.text);
    const change={kind:'word.editTextSelection',paragraphId:p.id,startOffset:0,endOffset:0,text:'文'};
    if(kind==='fields'){
      assert.equal(d.ast().word.fields.length,n);
      run('fieldRefresh',()=>d.apply({kind:'word.refreshFields',report:true}));
      assert.ok(d.ast().word.fields.every(f=>f.result==='Gate'));
    }
    if(kind==='rows')assert.equal(blocks.find(p=>p.type==='table').rows.length,n);
    if(kind==='sections')assert.equal(d.ast().word.sections.length,n+1);
    if(kind==='characters')assert.equal(blocks[1].text.length,n);
    if(kind==='pixels')run('readMedia',()=>assert.ok(d.readPreviewResource(part).bytes.length));
    if(kind==='cycles')run('cycles',()=>{for(let i=0;i<n;i++)open(name,bytes).close()});
    const start=d.ast();
    const cancelled=AbortSignal.abort(new Error('cancel-command'));
    run('abortEdit',()=>assert.throws(()=>d.apply(change,{signal:cancelled}),/cancel-command/u));
    assert.strictEqual(d.ast(),start);
    const total=kind==='history'?n:1;
    run('edit',()=>{for(let i=0;i<total;i++)d.apply(change)});
    run('undoRedo',()=>{for(let i=0;i<total;i++)assert.ok(d.undo());assert.strictEqual(d.ast(),start);
      for(let i=0;i<total;i++)assert.ok(d.redo())});
    const result=run('save',()=>d.save());
    const cold=run('reopen',()=>open(name,result));
    try{assert.ok(cold.ast().word.blocks.some(b=>b.text==='文'.repeat(total)+p.text))}
    finally{cold.close()}
  }finally{d.close()}
  assert.equal(hash(bytes),digest);assert.equal(hash(readFileSync(path)),initial);
  global.gc();
  const row={kind,n,phases,postClose:process.memoryUsage(),bytes:bytes.length,inputHash:digest};
  report.samples.push(row);record();console.log(kind,n,'ok');
  return row;
}
for(const [kind,n] of Object.entries({characters:131072,rows:1000,sections:128,fields:256,pixels:1024,history:160,cycles:16})){
  const first=exercise(kind,n),second=exercise(kind,2*n);
  report.ratios.push({kind,stages:Object.fromEntries(Object.keys(first.phases).map(key=>[key,
    +(second.phases[key].ms/Math.max(.001,first.phases[key].ms)).toFixed(2)]))});
}
report.unchanged=hash(readFileSync(path))===initial;record();
