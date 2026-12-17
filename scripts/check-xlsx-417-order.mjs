// Cold-start X417 without calculation metadata, with a stale chain and in manual mode.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync,existsSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const [mode]=process.argv.slice(2);
const out=resolve('tmp/arch07/chain417');
const log=JSON.parse(readFileSync('tmp/arch07/session417/files/session.json','utf8'));
const base=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx');
const path=join(base,log.name);
const sha=b=>createHash('sha256').update(b).digest('hex');
const source=readFileSync(path);
assert.equal(sha(source),log.original);
assert.equal(sha(readFileSync('dist/tree/tree-lock.json')),log.build);
const sheet='xl/worksheets/sheet1.xml',chain='xl/calcChain.xml';
const parts=unzipSync(source);
assert.equal(parts[chain],undefined);
const sheetId='workbook:sheet:1';
if (!mode) {
  mkdirSync(out,{recursive:true});
  for (const scenario of ['original','reversed','manual']) {
    const result=spawnSync(process.execPath,[process.argv[1],scenario],{stdio:'inherit',timeout:60000});
    assert.equal(result.status,0,scenario);
    assert.equal(sha(readFileSync(path)),log.original);
  }
} else {
  const {createXlsxDocumentSession:open}=await import('../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  let input=source,fixture=path;
  const logCase={mode,build:log.build,original:log.original,steps:[]};
  if (mode==='reversed') {
    const patch=(part,from,to)=>{
      const xml=strFromU8(parts[part]);
      assert.ok(xml.includes(from));
      parts[part]=strToU8(xml.replace(from,to));
    };
    patch(sheet,'<v>418</v>','<v>9876</v>');
    patch(sheet,'<v>836</v>','<v>9876</v>');
    patch('[Content_Types].xml','</Types>',
      '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>');
    patch('xl/_rels/workbook.xml.rels','</Relationships>',
      '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml" Id="rId4"/></Relationships>');
    parts[chain]=strToU8('<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c i="1" r="C1"/><c r="B1"/></calcChain>');
    input=zipSync(parts,{mtime:new Date('2000-01-01T00:00:00Z')});
    fixture=join(base,'arch07-X417-reversed-'+sha(input).slice(0,12)+'.xlsx');
    if (!existsSync(fixture)) writeFileSync(fixture,input,{flag:'wx'});
    assert.equal(sha(readFileSync(fixture)),sha(input));
  }
  Object.assign(logCase,{fixture,input:sha(input)});
  const manual=mode==='manual';
  const s=open('input.xlsx',readFileSync(fixture),{preview:false});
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
  if (mode!=='reversed') assert.deepEqual(baseline,[417,418,836]);
  assert.equal(baseline[0],417);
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
  const output=join(out,mode+'.xlsx');
  writeFileSync(output,s.serialize());
  s.close();
  const bytes=readFileSync(output);
  logCase.output=sha(bytes);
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
  assert.equal(sha(readFileSync(fixture)),logCase.input);
  writeFileSync(join(out,mode+'.json'),JSON.stringify(logCase,null,2)+'\n');
  console.log(mode,logCase.output);
}
