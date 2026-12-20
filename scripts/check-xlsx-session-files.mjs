import { workbookFiles } from './xlsx-revision-files.mjs';
// Run after the workbook desktop transaction. Each calculation mode starts
// with an independent process and verifies the same saved session evidence.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync } from 'fflate';
import { buildId, documentCheck, treeLock } from './document-check.mjs';
import { createXlsxDocumentSession as open } from './xlsx-session.mjs';

const [evidence,mode]=process.argv.slice(2);
assert.ok(evidence, 'Pass the directory containing session.json from the workbook desktop check');
const {fixtures,output:folder}=documentCheck('xlsx','session-files');
const digest=data=>createHash('sha256').update(data).digest('hex');
const file=path=>digest(readFileSync(path));
const ui=JSON.parse(readFileSync(join(evidence,'session.json'),'utf8'));
assert.equal(ui.name,workbookFiles.X417);
assert.equal(ui.build,buildId());
assert.equal(ui.build,file(treeLock));
const source=join(fixtures,ui.name);
assert.equal(file(source),ui.original);
assert.equal(ui.steps.at(-1).step,'verified');
assert.equal(file(join(evidence,ui.name)),ui.steps.at(-1).output);
for(const step of ['ui-live','ui-undo','ui-redo','agent-live','agent-undo','agent-redo','reopen'])
  assert.ok(ui.steps.some(event=>event.step===step),step);

const modes=['original','reversed','manual'];
if(!mode) {
  for (const variant of modes) {
    execFileSync(process.execPath,[process.argv[1],resolve(evidence),variant],{stdio:'inherit',timeout:60000});
    assert.equal(file(source),ui.original);
  }
  verifyDetachedCopy();
} else {
  assert.ok(modes.includes(mode));
  verifyCalculation(mode);
}

function verifyCalculation(mode) {
  const sheet='xl/worksheets/sheet1.xml',chain='xl/calcChain.xml',sheetId='workbook:sheet:1';
  const fixture=mode==='reversed' ? join(fixtures,workbookFiles['X417-reversed']) : source;
  const input=readFileSync(fixture);
  const parts=unzipSync(input);
  if(mode==='reversed') {
    assert.equal(digest(input).slice(0,12),'a7fdf9b94fab');
    assert.equal(strFromU8(parts[sheet]).match(/<v>9876<\/v>/gu)?.length,2);
  } else assert.equal(parts[chain],undefined);
  const logCase={mode,build:ui.build,original:ui.original,fixture,input:digest(input),steps:[]};
  const manual=mode==='manual';
  const s=open('input.xlsx',input,{preview:false});
  if (mode==='reversed') {
    logCase.chain=s.ast().workbook.calculationChain.cells.map(v=>v.cell);
    assert.deepEqual(logCase.chain,['C1','B1']);
  } else assert.equal(s.ast().workbook.calculationChain,undefined);
  const inspect=(stage,book,values,cached=false)=>{
    const cells=['A1','B1','C1'].map(cell=>book.readWorkbookView({
      view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell);
    assert.deepEqual(cells.map(c=>c.value),values,stage);
    assert.deepEqual(cells.slice(1).map(c=>c.formula.text),['A1+1','B1*2']);
    for (const c of cells.slice(1)) {
      if (cached) {
        assert.equal(c.calculationIssue?.state,'cached');
        assert.equal(c.calculationIssue.code,'MANUAL');
      } else assert.equal(c.calculationIssue,undefined);
    }
    logCase.steps.push({stage,cells});
  };
  const change=()=>s.apply({kind:'sheet.setCell',sheet:sheetId,cell:'A1',value:4172});
  const baseline=['A1','B1','C1'].map(cell=>s.readWorkbookView({
    view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell.value);
  assert.deepEqual(baseline,mode==='reversed'?[417,9876,9876]:[417,418,836]);
  inspect('initial',s,baseline);
  if (manual) s.apply({kind:'workbook.setCalculation',mode:'manual'});
  const after=manual?[4172,418,836]:[4172,4173,8346];
  change();
  inspect('edit',s,after,manual);
  const displayed=s.readWorkbookPage({sheetId,rowStart:1,columnStart:1,rowCount:2,columnCount:3});
  assert.deepEqual(displayed.rows[0].cells.map(c=>c.value),after);
  inspect('after-page',s,after,manual);
  assert.ok(s.undo());
  inspect('undo',s,baseline);
  assert.ok(s.redo());
  inspect('redo',s,after,manual);
  const output=join(folder,mode+'.xlsx');
  writeFileSync(output,s.serialize());
  s.close();
  const bytes=readFileSync(output);
  logCase.output=digest(bytes);
  if (!manual) assert.equal(logCase.output,ui.steps.at(-1).output);
  const xml=strFromU8(unzipSync(bytes)[sheet]);
  for (const [index,formula] of ['A1+1','B1*2'].entries()) {
    const body=xml.match(new RegExp('<c r="'+('BC'[index])+'1"[^>]*>(.*?)</c>'))?.[1];
    assert.ok(body?.includes(formula) && body.includes('<v>'+after[index+1]+'</v>'),body);
  }
  const again=open('out.xlsx',bytes,{preview:false});
  inspect('reopen',again,after,manual);
  if (manual) {
    again.apply({kind:'workbook.recalculate'});
    inspect('explicit',again,[4172,4173,8346]);
  }
  again.close();
  assert.equal(digest(readFileSync(fixture)),logCase.input);
  writeFileSync(join(folder,mode+'.json'),JSON.stringify(logCase,null,2)+'\n');
  console.log(mode,logCase.output);
}

// A copy may convert a cell image and change a formula's displayed spelling.
// Neither the copy nor a refusal can consume the pending native save receipt.
function verifyDetachedCopy() {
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
  copyFileSync(source,original);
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
  const view='sheet-compatible-copy';
  const plan=session.readWorkbookView({view,inspect:true});
  const expected=plan.expected;
  assert.equal(expected.generation,receipt.generation);
  assert.equal(expected.id,receipt.id);
  const task={view,expected,export:true,acceptFormulaTextChange:true,acceptCellImageConversion:true};
  const exported=session.readWorkbookView(task);
  const bytes=Buffer.from(exported.base64,'base64');
  assert.equal(digest(bytes),log.copies[0].sha);
  assert.notEqual(digest(bytes),receipt.outputHash);
  assert.notEqual(exported.filename,before.filePath.split('/').pop());
  log.detached={filename:exported.filename,output:digest(bytes),expected};
  check();
  const repeated=session.compile({mode:'incremental'});
  assert.equal(digest(repeated.bytes),receipt.outputHash);
  assert.equal(repeated.revision.token,receipt.token);
  assert.equal(repeated.revision.generation,receipt.generation);
  log.ordinaryAgain={output:digest(repeated.bytes),generation:repeated.revision.generation};
  check();
  copyFileSync(standard,original+'.staged');
  renameSync(original+'.staged',original);
  assert.equal(file(original),receipt.outputHash);
  session.acceptSaved(receipt);
  log.accepted=session.state();
  assert.equal(log.accepted.dirty,false);
  assert.equal(log.accepted.filePath,original);
  assert.equal(log.accepted.revision,before.revision);
  assert.ok(session.undo());
  assert.equal(read(session,'D1').value,null);
  assert.equal(session.state().dirty,true);
  assert.throws(()=>session.readWorkbookView(task),{code:'XLSX_STALE_REVISION'});
  assert.ok(session.redo());
  assert.equal(session.state().dirty,false);
  assert.deepEqual(inspect(session),initial);
  log.restored=session.state();
  session.close();
  const saved=open(original,readFileSync(original),{preview:false});
  assert.deepEqual(inspect(saved),initial);
  saved.close();
  assert.equal(file(source),ui.original);
  writeFileSync(join(folder,'report.json'),JSON.stringify(log,null,2)+'\n');
  console.log('verified',JSON.stringify(initial),JSON.stringify(log.copies[0].details));
}
