import assert from 'node:assert/strict';
import {registerHooks} from 'node:module';
import {zipSync,unzipSync} from 'fflate';
const source=process.argv[2]==='source';
assert.ok(source||process.argv[2]==='domain');
let switched,observed;
globalThis.observeXmlRoute=()=>{switched=true};
const hook=registerHooks({load(url,c,next){
  const ret=next(url,c);
  if(!url.endsWith('/editor/transaction.js'))return ret;
  const text=Buffer.from(ret.source).toString();
  const start=/function stageSourceEdit\([^\n]+\) \{/u;
  assert.match(text,start);
  observed=true;
  return {...ret,source:text.replace(start,m=>m+' globalThis.observeXmlRoute();')};
}});
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await import('../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
hook.deregister();
assert.ok(observed);
const sheetId='workbook:sheet:1',read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const commands=[
  {kind:'sheet.setCell',sheet:sheetId,cell:'A1',value:9},
  {kind:'sheet.setTypedCell',sheetId,cell:'A1',content:{kind:'number',value:9}},
  {kind:'sheet.insertRows',sheetId,beforeRow:1,count:1},
  {kind:'sheet.insertColumns',sheetId,beforeColumn:1,count:1},
  {kind:'workbook.renameSheet',sheetId,name:'Review'},
  {kind:'sheet.setViewState',sheetId,workbookViewId:0,showGridLines:false},
  {kind:'sheet.setRangeStyle',sheetId,range:'A1',style:{numberFormat:'0.00',...source?{font:{bold:false}}:{}}}
];
for(const [idx,c] of commands.entries()){
  const b=blank();
  b.commit(b.prepare({kind:'sheet.setCell',sheet:sheetId,cell:'A1',...source&&idx<2?
    {value:null,formula:{kind:'normal',text:'SEQUENCE(1)'}}:{value:1}}).token);
  const file='xl/worksheets/sheet1.xml';
  const z=unzipSync(b.serialize());
  const opaque=Buffer.from('<data xmlns="urn:opaque"><![CDATA[Sheet1!A1]]></data>');
  z['xl/k2-local.xml']=opaque;
  let xml=Buffer.from(z[file]).toString();
  if(!source&&idx>=2&&idx<=4)xml=xml.replace(/<selection [^>]+\/>/gu,'');
  if(source&&idx===5)xml=xml.replace(/<sheetViews>[\s\S]*?<\/sheetViews>/u,'');
  if(source&&idx>=2&&idx<=4)xml=xml.replace('</worksheet>','<extLst><ext uri="urn:local"><k:keep xmlns:k="urn:k2">unchanged</k:keep></ext></extLst></worksheet>');
  z[file]=Buffer.from(xml);
  const bytes=Buffer.from(zipSync(z));
  const s=open('case.xlsx',bytes);
  assert.equal(read(s,'A1').value,1);
  switched=false;
  const change=s.apply(c);
  const path=switched?'source':'domain';
  const address=idx===2?'A2':idx===3?'B1':'A1';
  function describe(b){
    const a=read(b,address),sh=b.ast().worksheets.get(sheetId);
    return {cell:a.value,formatted:a.formattedValue,name:b.ast().workbook.sheets[0].name,grid:sh.views[0]?.showGridLines??true};
  }
  assert.ok(change.changed&&change.summary.nodeCount>0&&change.summary.partCount>0);
  const state=describe(s);
  assert.ok(s.undo());assert.deepEqual(s.serialize(),bytes);
  assert.ok(s.redo());
  const output=s.serialize();
  assert.deepEqual(Buffer.from(unzipSync(output)['xl/k2-local.xml']),opaque);
  const after=describe(open('saved.xlsx',output));
  console.log(JSON.stringify({kind:c.kind,path,state,after,parts:change.summary.parts}));
  assert.deepEqual(after,state);
  assert.equal(path,source?'source':'domain',c.kind);
}

// A flat grid has two real sort implementations. Use identical worksheet
// bytes and select the loader explicitly, including in service replays.
{
  const z=unzipSync(blank().serialize());
  const rows=Array.from({length:3600},(_,i)=>'<row r="'+(i+1)+'"><c r="A'+(i+1)+'"><v>'+(3600-i)+'</v></c></row>').join('');
  z['xl/worksheets/sheet1.xml']=Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+rows+'</sheetData></worksheet>');
  const opaque=Buffer.from('<keep xmlns="urn:k2">Sheet1!A3</keep>');
  z['xl/k2-local.xml']=opaque;
  const bytes=Buffer.from(zipSync(z,{level:1}));
  const s=open('sort.xlsx',bytes,{paged:!source});
  assert.equal(!!s.ast().worksheets.get(sheetId).pages,!source);
  const command={kind:'sheet.sortRange',sheetId,range:'A1:A3600',keys:[{column:1,order:'ascending'}]};
  const describe=b=>b.ast().worksheets.get(sheetId).cells.map(c=>c.content.value);
  switched=false;
  const change=s.apply(command);
  const path=switched?'source':'domain';
  assert.equal(path,source?'source':'domain');
  const expected=Array.from({length:3600},(_,i)=>i+1);
  assert.deepEqual(describe(s),expected);
  assert.ok(change.changed&&change.summary.partCount);
  assert.ok(s.undo());
  assert.deepEqual(s.serialize(),bytes);
  assert.ok(s.redo());
  const out=s.serialize(),copy=open('sorted.xlsx',out,{paged:source});
  assert.deepEqual(Buffer.from(unzipSync(out)['xl/k2-local.xml']),opaque);
  assert.deepEqual(describe(copy),expected);
  const describeResult=b=>[read(b,'A1').value,read(b,'A1800').value,read(b,'A3600').value];
  console.log(JSON.stringify({kind:command.kind,path,state:describeResult(s),after:describeResult(copy),parts:change.summary.parts}));
  s.close();copy.close();
}
