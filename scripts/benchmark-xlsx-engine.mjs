/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {crc32,deflateSync} from 'node:zlib';
import {cpus,totalmem,platform,arch,release} from 'node:os';
import {readFileSync,writeFileSync,unlinkSync,existsSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
import {createBlankXlsx} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/blank.js';
import {createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';

const [scenario='S1',dir='.',iteration='1']=process.argv.slice(2);
const path=join(dir,'generated-'+scenario+'-'+iteration+'.xlsx');
if(existsSync(path)) throw Error('Refusing to overwrite '+path);
const id='workbook:sheet:1',seed=20261213;
const now=()=>performance.now();
const measure=(fn)=>{const t=now(),value=fn();return {value,ms:now()-t};};
const digest=b=>createHash('sha256').update(b).digest('hex');
const report={scenario,iteration,seed,host:{cpu:cpus()[0].model,platform:platform(),arch:arch(),release:release(),ram:totalmem(),node:process.version}};
// Optional allocation-efficient fixture producer. Leave the historic run
// available (without this switch) and keep all output verification intact.
const compact=process.argv.includes('--prepare-input');
if(compact)assert.ok(['S7','S7text','S7grid'].includes(scenario));
const parts=unzipSync(createBlankXlsx());
let rand=seed;
const random=()=>rand=(Math.imul(rand,1664525)+1013904223)>>>0;
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
function sheet(n,w,formula){
  const chunks=[];
  let data='<worksheet xmlns="'+ns+'"><sheetData>';
  for(let i=1;i<=n;i++){
    data+='<row r="'+i+'">';
    for(let j=0;j<w;j++){
      const ref=String.fromCharCode(65+j)+i;
      if(scenario==='S7text' && j===0){
        const chars=Buffer.alloc(2304);
        for(let k=0;k<chars.length;k+=4) chars.writeUInt32LE(random(),k);
        data+='<c r="'+ref+'" t="inlineStr"><is><t>'+chars.toString('base64')+'</t></is></c>';
      } else if(scenario==='S7grid' && j>=2){
        data+='<c r="'+ref+'"><v>'+(random()*10000+random()%10000)+'</v></c>';
      } else if(j===2&&formula){
        data+='<c r="'+ref+'"><f>A'+i+'+B'+i+'</f><v>'+(i+1)+'</v></c>';
      }else if(j===8){
        data+='<c r="'+ref+'" t="inlineStr"><is><t>记录'+(random()%10000)+'</t></is></c>';
      }else data+='<c r="'+ref+'"><v>'+(j===0?i:j===1?1:random()%10000)+'</v></c>';
    }
    data+='</row>';
    if(i%4096===0){chunks.push(Buffer.from(data));data='';}
  }
  chunks.push(Buffer.from(data+'</sheetData></worksheet>'));
  return Buffer.concat(chunks);
}
const formula=['S1','S2','S8'].includes(scenario);
const n=scenario==='S7text'?42500:scenario==='S7grid'?400000:scenario.startsWith('S4')?1000:scenario==='S1'?10000:formula?100000:scenario==='S3a'?500000:scenario==='S3b'?1000000:100;
const w=scenario==='S7grid'?9:scenario.startsWith('S4')?8:formula?10:4;
parts['xl/worksheets/sheet1.xml']=sheet(n,w,formula);
if(scenario.startsWith('S4') || scenario==='S7grid'){
  const append=(name,point,xml)=>parts[name]=Buffer.from(Buffer.from(parts[name]).toString().replace(point,xml+point));
  for(let k=2;k<=(scenario==='S7grid'?3:100);k++){
    const name='xl/worksheets/sheet'+k+'.xml';
    append('xl/workbook.xml','</sheets>','<sheet name="Sheet'+k+'" sheetId="'+k+'" r:id="rId'+k+'"/>');
    append('xl/_rels/workbook.xml.rels','</Relationships>','<Relationship Id="rId'+k+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+k+'.xml"/>');
    append('[Content_Types].xml','</Types>','<Override PartName="/'+name+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
    parts[name]=sheet(n,w,false);
    if(scenario==='S4b' && k===100)parts[name]=Buffer.from(parts[name].toString().replace(/<c r="H1">.*?<\/c>/u,'<c r="H1"><f>Sheet1!B1</f><v>1</v></c>'));
  }
}
if(scenario==='S7') {
  const width=6000,height=5800;
  const data=Buffer.alloc((width*3+1)*height);
  for(let i=0;i+4<=data.length;i+=4) data.writeUInt32LE(random(),i);
  for(let i=0;i<height;i++)data[i*(width*3+1)]=0;
  const word=v=>{const out=Buffer.alloc(4);out.writeUInt32BE(v);return out;};
  const chunk=(name,raw)=>{
    if(compact){
      const type=Buffer.from(name);
      return [word(raw.length),type,raw,word(crc32(raw,crc32(type)))];
    }
    const content=Buffer.concat([Buffer.from(name),raw]);
    return Buffer.concat([word(raw.length),content,word(crc32(content))]);
  };
  parts['xl/media/preserved.png']=Buffer.concat([Buffer.from([137,80,78,71,13,10,26,10]),
    chunk('IHDR',Buffer.concat([word(width),word(height),Buffer.from([8,2,0,0,0])])),
    chunk('IDAT',deflateSync(data,{level:0})),chunk('IEND',Buffer.alloc(0))].flat());
  parts['xl/worksheets/sheet1.xml']=Buffer.from(parts['xl/worksheets/sheet1.xml'].toString().replace('</worksheet>',
    '<picture xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></worksheet>'));
  parts['xl/worksheets/_rels/sheet1.xml.rels']=Buffer.from('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/preserved.png"/></Relationships>');
  parts['[Content_Types].xml']=Buffer.from(Buffer.from(parts['[Content_Types].xml']).toString().replace('</Types>','<Default Extension="png" ContentType="image/png"/></Types>'));
}
function fixture(){
  const packed=zipSync(parts,{level:1,mtime:new Date(2026,11,13,0,0,0)});
  return compact?Buffer.from(packed.buffer,packed.byteOffset,packed.byteLength):Buffer.from(packed);
}
const bytes=fixture();
Object.assign(report,{n,w,bytes:bytes.length,uncompressed:Object.values(parts).reduce((t,v)=>t+v.length,0),sha256:digest(bytes)});
// Keep the original end-to-end run unchanged. A separate process may
// prepare a byte-identical input to measure the engine without fixture generation.
if(compact){
  writeFileSync(path,bytes,{flag:'wx'});
  report.fixturePeakKiB=process.resourceUsage().maxRSS;
  console.log(JSON.stringify(report));
  process.exit(0);
}
function page(s,row,count=1){return s.readWorkbookPage({sheetId:id,rowStart:row,rowCount:count,columnStart:1,columnCount:w});}
function scalar(s,row,col){return page(s,row).rows[0]?.cells.find(c=>c.column===col)?.value;}
const change=(cell,value)=>({kind:'sheet.setCell',sheet:id,cell,value});
const p95=values=>[...values].sort((a,b)=>a-b)[Math.ceil(values.length*.95)-1];
const stats=values=>({runs:values,p50:[...values].sort((a,b)=>a-b)[Math.floor(values.length/2)],p95:p95(values),max:Math.max(...values)});
try {
  const start=now();
  const s=open(path,bytes,{paged:true});
  report.open=now()-start;
  assert.equal(page(s,1,100).returnedCells,100*w);
  report.first100=now()-start;
  const grid=s.ast().worksheets.get(id);
  assert.equal(grid.cells.length,n*w);
  if(n>100) {
    assert.ok(grid.pages);
    report.outline=measure(()=>assert.equal(s.readWorkbookView({view:'workbench'}).workbook.sheets[0].maxRow,n)).ms;
    report.window=measure(()=>{
      const grid=s.readWorkbookView({view:'grid',sheet:id,rowStart:n-9,rowCount:10,columnStart:1,columnCount:w});
      if(scenario==='S7text')assert.equal(grid.rows[9].cells[0].value.length,3072);
      else assert.equal(Number(grid.rows[9].cells[0].value),n);
    }).ms;
    if(formula){
      const graph=s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'dependents',sheetId:id,cell:'B5000'}}).xlsx;
      assert.deepEqual(graph.items.map(item=>item.cell),['C5000']);
      const search={scope:'search',sheetId:id,target:'formula',query:'A5000+B5000'};
      let offset=0,total=0;
      for(let i=0;i<5;i++){
        const page=s.readWorkbookView({view:'xlsx-agent-ast',selector:{...search,offset}}).xlsx;
        assert.ok(page.scanned<=16384);
        total+=page.scanned;
        if(page.items.length){assert.equal(page.items[0].reference,'C5000');report.scanned=total;break;}
        assert.ok(page.nextOffset>offset);
        offset=page.nextOffset;
      }
      assert.ok(report.scanned);
      assert.throws(()=>{grid.cells[0].content.value=9;},TypeError);
    }
  }
  if(scenario==='S7text') {
    assert.equal(scalar(s,1,1).length,3072);
    report.lastText=digest(scalar(s,n,1));
  } else {
  assert.equal(scalar(s,1,1),1);
  assert.equal(scalar(s,Math.ceil(n/2),1),Math.ceil(n/2));
  assert.equal(scalar(s,n,1),n);
  }
  if(scenario.startsWith('S4')){
    const jump=i=>s.readWorkbookPage({sheetId:'workbook:sheet:'+i,rowStart:1,rowCount:1,columnStart:1,columnCount:8}).rows[0].cells;
    report.lastTab=measure(()=>assert.equal(jump(100)[0].value,1)).ms;
    report.visitAll=measure(()=>{for(let i=1;i<=100;i++)assert.equal(jump(i)[1].value,1);}).ms;
    const other=s.ast().worksheets.get('workbook:sheet:50');
    report.edit=measure(()=>s.apply(change('B1',9))).ms;
    assert.equal(other,s.ast().worksheets.get('workbook:sheet:50'));
    assert.equal(jump(50)[1].value,1);
    if(scenario==='S4b')assert.equal(jump(100)[7].value,9);
  }else if(formula){
    assert.equal(scalar(s,5000,3),5001);
    const writes=[],reads=[];
    for(let i=0;i<35;i++){
      const result=measure(()=>s.apply(change('B5000',i%2?2:4)));
      assert.equal(result.value.calculations[0].evaluatedFormulas,1);
      assert.equal(result.value.calculations[0].indexedCells,10);
      report.hotCalculation=result.value.calculations[0];
      assert.equal(scalar(s,5000,3),i%2?5002:5004);
      const read=measure(()=>page(s,4950,100));
      assert.equal(read.value.returnedCells,1000);
      if(i>=5){writes.push(result.ms);reads.push(read.ms);}
    }
    report.writes=stats(writes); report.reads=stats(reads);
    report.verifyAll=measure(()=>{
      for(let row=1;row<=n;row+=100) for(const r of page(s,row,100).rows)
        assert.equal(r.cells[2].value,r.index+(r.index===5000?4:1));
    }).ms;
    if(scenario==='S2'){
      const totalRow=n+1;
      const total=n*(n+1)/2+n;
      const reference='C'+totalRow;
      const aggregate={...change(reference,null),formula:{kind:'normal',text:'SUM(C1:C'+n+')'}};
      report.addSummary=measure(()=>s.apply(aggregate)).ms;
      assert.equal(scalar(s,totalRow,3),total+3);
      const updated=measure(()=>s.apply(change('B5000',7)));
      report.summaryUpdate=updated.ms;
      assert.equal(updated.value.calculations[0].evaluatedFormulas,2);
      assert.equal(scalar(s,totalRow,3),total+6);
      const calculated=open(path,s.serialize(),{paged:true});
      assert.equal(scalar(calculated,totalRow,3),total+6);
      report.completeRebuild=measure(()=>calculated.apply({kind:'workbook.recalculate'})).ms;
      assert.equal(scalar(calculated,totalRow,3),total+6);
      calculated.close();
      assert.ok(s.undo());assert.ok(s.undo());
    }
    if(scenario==='S8'){
      const values=Array.from({length:1000},(_,i)=>Array.from({length:10},(_,j)=>i+j));
      const prior=s.ast();
      report.operations=[];
      const operation = command => {
        const prior=s.historyInfo().bytes;
        const result=measure(()=>s.apply(command));
        report.operations.push({kind:command.kind,ms:result.ms,nodes:result.value.summary.nodeCount,
          parts:result.value.summary.partCount,history:s.historyInfo().bytes,delta:s.historyInfo().bytes-prior,
          evaluated:(result.value.calculations??[]).reduce((n,v)=>n+v.evaluatedFormulas,0)});
        return result;
      };
      const paste={kind:'sheet.setRange',sheet:id,startCell:'A1001',values};
      const batch=operation(paste);
      report.paste={ms:batch.ms,count:batch.value.summary.nodeCount};
      assert.equal(scalar(s,2000,10),1008);
      assert.equal(s.undo(),true); assert.equal(s.ast(),prior);
      const order={kind:'sheet.sortRange',sheetId:id,range:'A1:J100000',hasHeader:false,keys:[{column:1,order:'descending'}]};
      report.sort=operation(order).ms;
      assert.equal(scalar(s,1,1),n);
      assert.equal(scalar(s,n,1),1);
      assert.equal(scalar(s,95001,3),5004);
      assert.equal(s.ast().worksheets.get(id).pages.read(95001)[2].formula.text,'A95001+B95001');
      const sorted=open(path,s.serialize(),{paged:true});
      assert.equal(scalar(sorted,95001,3),5004);
      assert.equal(scalar(sorted,1,1),n);
      sorted.close();
      assert.ok(s.undo());assert.equal(s.ast(),prior);
      const filter={kind:'sheet.setAutoFilterColumn',sheetId:id,reference:'A1:J100000',columnId:1,
        criteria:{kind:'values',values:['4'],blank:false}};
      report.filter=operation(filter).ms;
      assert.equal(s.ast().worksheets.get(id).pages.hidden(5000),false);
      assert.equal(s.ast().worksheets.get(id).pages.hidden(5001),true);
      const filtered=open(path,s.serialize(),{paged:true});
      assert.ok(filtered.ast().worksheets.get(id).pages.hidden(5001));
      filtered.apply({...filter,criteria:null});
      assert.equal(filtered.ast().worksheets.get(id).pages.hidden(5001),false);
      filtered.close();
      assert.ok(s.undo());assert.equal(s.ast(),prior);
      report.insert=operation({kind:'sheet.insertRows',sheetId:id,beforeRow:1,count:1}).ms;
      assert.equal(scalar(s,5001,3),5004);
      assert.ok(s.undo());assert.equal(s.ast(),prior);
      const clear=operation({...paste,values:values.map(row=>row.map(()=>null))});
      assert.ok(clear.value.changed);
      assert.ok(s.undo());assert.equal(s.ast(),prior);
      const abort=new AbortController();
      const cancellable=open(path,bytes,{paged:true,signal:abort.signal});
      const base=cancellable.ast();
      const trial=measure(()=>cancellable.prepare(paste));
      abort.abort();
      const cancelled=measure(()=>assert.throws(()=>cancellable.commit(trial.value.token),{name:'AbortError'}));
      report.cancel={ms:cancelled.ms,prepare:trial.ms,bytes:cancellable.historyInfo().bytes};
      assert.equal(cancellable.ast(),base);
      assert.equal(report.cancel.bytes,0);
      cancellable.close();
      const session=open(path,bytes,{paged:true,historyLimit:1000});
      const t=now();
      for(let i=0;i<1000;i++)session.apply(change('B5000',i+2));
      for(let i=0;i<1000;i++)assert.ok(session.undo());
      assert.deepEqual(session.serialize(),bytes);
      report.thousandChangesAndUndos=now()-t;
      session.close();
      const resident=()=>{global.gc?.();return {heap:process.memoryUsage().heapUsed,rss:process.memoryUsage().rss,resources:process.getActiveResourcesInfo()};};
      report.cycles=[resident()];
      report.lifecycle=measure(()=>{
        for(let i=1;i<=50;i++){
          const instance=open(path,bytes,{paged:true});
          assert.equal(scalar(instance,5000,3),5001);
          instance.close();
          if(i%10===0)report.cycles.push(resident());
        }
      }).ms;
    }
  }else if(scenario.startsWith('S3')){
    let sum=0;
    report.aggregate=measure(()=>{
      for(let row=1;row<=n;row+=1000) for(const r of page(s,row,1000).rows) sum+=r.cells[0].value;
    }).ms;
    assert.equal(sum,n*(n+1)/2);
    report.sum=sum;
    s.apply(change('A'+n,444));
    assert.equal(scalar(s,n,1),444);
    s.apply(change('A'+n,null));
    assert.equal(scalar(s,n,1),undefined);
    assert.ok(s.undo());
    report.insert=measure(()=>s.apply({kind:'sheet.insertRows',sheetId:id,beforeRow:1,count:1})).ms;
    assert.equal(scalar(s,n+1,1),444);
    assert.equal(scalar(s,2,1),1);
  } else s.apply(change('B1',9));
  const compiled=measure(()=>s.compile());
  report.compile=compiled.ms;
  report.parts=compiled.value.report.changed;
  report.reused=compiled.value.report.reusedBytes;
  assert.deepEqual(report.parts,scenario==='S4b'?['xl/worksheets/sheet1.xml','xl/worksheets/sheet100.xml']:scenario==='S7' ? ['xl/workbook.xml','xl/worksheets/sheet1.xml'] : ['xl/worksheets/sheet1.xml']);
  if(scenario==='S7'){
    const snapshot=unzipSync(compiled.value.bytes);
    assert.match(Buffer.from(snapshot['xl/workbook.xml']).toString(),/forceFullCalc="1"/u);
    assert.equal(digest(snapshot['xl/media/preserved.png']),digest(parts['xl/media/preserved.png']));
  }
  report.write=measure(()=>writeFileSync(path,compiled.value.bytes,{flag:'wx'})).ms;
  const saved=readFileSync(path);
  assert.equal(digest(saved),digest(compiled.value.bytes));
  const reopen=measure(()=>open(path,saved,{paged:true}));
  report.reopen=reopen.ms;
  const book=reopen.value;
  if(formula)assert.equal(scalar(book,5000,3),5004);
  else if(scenario.startsWith('S3'))assert.equal(scalar(book,n+1,1),444);
  else assert.equal(scalar(book,1,2),9);
  if(scenario==='S7text')assert.equal(digest(scalar(book,n,1)),report.lastText);
  if(scenario==='S7grid')assert.equal(scalar(book,n,1),n);
  if(scenario==='S4b')assert.equal(book.readWorkbookPage({sheetId:'workbook:sheet:100',rowStart:1,rowCount:1,columnStart:1,columnCount:8}).rows[0].cells[7].value,9);
  s.close();book.close();
  report.ok=true;
} catch(error) {report.error=String(error);throw error;}
finally {
  if(existsSync(path))unlinkSync(path);
  Object.assign(report,{peakKiB:process.resourceUsage().maxRSS,heap:process.memoryUsage().heapUsed});
  console.log(JSON.stringify(report));
}
