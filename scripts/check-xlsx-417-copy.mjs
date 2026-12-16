// Test output isolation with a pending native receipt, including a user-visible
// change to FORMULATEXT and an image that needs independent conversion consent.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync,mkdirSync,readFileSync,renameSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';

const folder=resolve('tmp/arch07/copy417');
mkdirSync(folder,{recursive:true});
const ui=JSON.parse(readFileSync('tmp/arch07/session417/files/session.json','utf8'));
const source=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx',ui.name);
const digest=data=>createHash('sha256').update(data).digest('hex');
const file=path=>digest(readFileSync(path));
assert.equal(file('dist/tree/tree-lock.json'),ui.build);
assert.equal(file(source),ui.original);
const original=join(folder,'editable.xlsx');
const standard=join(folder,'native.xlsx');
const sheet='workbook:sheet:1';
const read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
const formula=(cell,text)=>({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text}});
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
const commands=[formula('D1','ERF.PRECISE(1)'),formula('E1','FORMULATEXT(D1)'),
  {kind:'sheet.insertCellImage',sheetId:sheet,cell:'F1',mimeType:'image/png',dataBase64:png,alt:'control 417'}];
const inspect=s=>{
  const d=read(s,'D1'),e=read(s,'E1'),image=read(s,'F1').cellImage;
  assert.ok(Math.abs(d.value-.842700792949715)<1e-12);
  assert.equal(e.formula.text,'_xlfn.FORMULATEXT(D1)');
  assert.equal(image.alt,'control 417');
  assert.equal(Buffer.from(s.entries().get(image.partPath)).toString('base64'),png);
  assert.equal(read(s,'C1').value,836);
  return {formula:d.formula.text,value:d.value,display:e.value,storage:image.storage,part:image.partPath};
};
writeFileSync(original,readFileSync(source));
const session=open(original,readFileSync(original),{preview:false});
const edit={kind:'document.batch',commands};
session.apply(edit);
const initial=inspect(session);
assert.equal(initial.formula,'_xlfn.ERF.PRECISE(1)');
assert.ok(session.undo());
assert.equal(read(session,'D1').value,null);
assert.ok(session.redo());
assert.deepEqual(inspect(session),initial);
const before=session.state();
const ast=session.ast();
const ordinary=session.compile({inspectCompatibility:true});
writeFileSync(standard,ordinary.bytes);
const receipt=session.outputReceipt();
assert.equal(receipt.outputHash,file(standard));
const report=ordinary.report.compatibility;
assert.equal(report.readsFormula,true);
assert.equal(report.cellImages,1);
const log={original:ui.original,build:ui.build,report,before,receipt,initial,standard:file(standard),refusals:[],copies:[]};
const check=()=>{
  assert.equal(session.ast(),ast);
  assert.deepEqual(session.state(),before);
  assert.deepEqual(session.outputReceipt(),receipt);
  assert.deepEqual(inspect(session),initial);
  assert.equal(file(standard),receipt.outputHash);
  assert.equal(file(original),ui.original);
};
for (const permissions of [{},{acceptCellImageConversion:true},{acceptFormulaTextChange:true}]) {
  assert.throws(()=>session.compile({target:'compatible-copy',...permissions}),e=>{
    assert.equal(e.code,'XLSX_UNSAFE_COMPATIBLE_COPY');
    log.refusals.push({permissions,code:e.code,message:e.message,report:e.report});
    return true;
  });
  check();
}
for (const mode of ['incremental','full']) {
  const exported=session.compile({mode,target:'compatible-copy',acceptCellImageConversion:true,acceptFormulaTextChange:true});
  assert.equal(exported.copy,true);
  assert.deepEqual(exported.report.compatibility.rewritten,[{sheetId:sheet,cell:'D1'}]);
  assert.deepEqual(exported.report.compatibility.convertedCellImages,[{sheetId:sheet,cell:'F1'}]);
  const fileName=join(folder,mode+'.xlsx');
  writeFileSync(fileName,exported.bytes);
  const copy=open(fileName,readFileSync(fileName),{preview:false});
  const details=inspect(copy);
  assert.equal(details.formula,'ERF(1)');
  assert.equal(details.storage,'displayImage');
  assert.notEqual(details.display,initial.display);
  log.copies.push({mode,sha:file(fileName),details,report:exported.report.compatibility});
  copy.close();
  check();
}
copyFileSync(standard,original+'.staged');
renameSync(original+'.staged',original);
assert.equal(file(original),receipt.outputHash);
session.acceptSaved(receipt);
log.accepted=session.state();
assert.equal(log.accepted.dirty,false);
assert.equal(log.accepted.filePath,original);
assert.equal(log.accepted.revision,before.revision);
session.close();
const saved=open(original,readFileSync(original),{preview:false});
assert.deepEqual(inspect(saved),initial);
saved.close();
assert.equal(file(source),ui.original);
writeFileSync(join(folder,'report.json'),JSON.stringify(log,null,2)+'\n');
console.log('verified',JSON.stringify(initial),JSON.stringify(log.copies[0].details));
