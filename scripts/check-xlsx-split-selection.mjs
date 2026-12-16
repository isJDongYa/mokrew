import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync,strFromU8} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const {createXlsxDocumentSession:open}=await import(pathToFileURL(resolve(tree,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
const {worksheetZoomEdits}=await import(pathToFileURL(resolve(tree,'growth.web/dist/ui/sheet-zoom-state.js')));
const name='xlsx-04-tables-validation-review.xlsx',id='workbook:sheet:1';
const original=readFileSync(resolve(process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1',
  '__echoink_document_fixtures__','xlsx',name));
const sheet=doc=>({id,view:doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'sheet',sheetId:id}}).xlsx.views.items[0]});
const pane={state:'split',xSplit:4080,ySplit:1700,topLeftCell:'C5',activePane:'bottomRight'};
const position={visible:['topLeft','topRight','bottomLeft','bottomRight'],pane:'bottomRight',active:'D7',
  ranges:['B3:D7'],activeCellId:0,topLeftCell:'A1',second:'B3'};
const edit={kind:'sheet.setViewState',sheetId:id,workbookViewId:0,pane};
const contract='pane=object,selections=arrayN,sheetId=string,topLeftCell=string,workbookViewId=number';
const envelope=command=>({...command,commandVersion:1,requires:['argumentProfiles'],argumentProfile:contract});

test('U-I24 drag and zoom coalesce, preserve all unrelated parts and survive edit/undo/redo',async()=>{
  const session=open(name,original),draft=worksheetZoomEdits();
  session.apply(edit);
  const base=sheet(session),cursor=session.state();
  draft.record(base,125);draft.recordSplit(base,position);
  assert.equal(draft.trackingSplit(base),true);
  assert.deepEqual(session.state(),cursor);
  const capture=[];
  await draft.flush([base],async cmd=>{
    capture.push(cmd);
    assert.equal(cmd.commands.length,2);
    cmd.commands[1]=envelope(cmd.commands[1]);
    session.apply(cmd);
  });
  assert.equal(capture.length,1);
  const result=sheet(session).view;
  assert.deepEqual(result.pane,{...pane,topLeftCell:'B3'});
  assert.equal(result.topLeftCell,'A1');
  assert.equal(result.zoomScale,125);
  assert.deepEqual(result.selections.at(-1),{pane:'bottomRight',activeCell:'D7',activeCellId:0,activeRange:'B3:D7',ranges:['B3:D7'],rangeCount:1});
  const bytes=session.serialize();
  const a=unzipSync(original),b=unzipSync(bytes);
  assert.deepEqual(Object.keys(b).sort(),Object.keys(a).sort());
  const changed=Object.keys(b).filter(f=>!Buffer.from(a[f]).equals(Buffer.from(b[f])));
  assert.deepEqual(changed,['xl/worksheets/sheet1.xml']);
  const xml=strFromU8(b[changed[0]]);
  assert.match(xml,/activeCell="D7"/);assert.match(xml,/sqref="B3:D7"/);
  assert.deepEqual(sheet(open(name,bytes)).view,result);
  assert.ok(session.undo());assert.deepEqual(sheet(session),base);
  assert.ok(session.redo());assert.deepEqual(sheet(session).view,result);
  await draft.flush([sheet(session)],async()=>assert.fail('double save'));
});

test('U-I24 stale, cancelled and invalid view edits never override a different pane',async()=>{
  const session=open(name,original),draft=worksheetZoomEdits();
  draft.recordSplit(sheet(session),position);
  await draft.flush([sheet(session)],async()=>assert.fail('not split'));
  session.apply(edit);
  const base=sheet(session);
  draft.recordSplit(base,position);
  await assert.rejects(draft.flush([base],async()=>{throw Error('cancelled')}),/cancelled/);
  assert.equal(draft.trackingSplit(base),true);
  session.apply({...edit,pane:{...pane,activePane:'bottomLeft'}});
  await draft.flush([sheet(session)],async()=>assert.fail('active pane changed'));
  assert.equal(draft.trackingSplit(sheet(session)),false);
  const before=session.state();
  assert.throws(()=>session.apply(envelope({...edit,topLeftCell:'A1',selections:[
    {pane:'topLeft'},{pane:'bottomRight',activeCell:'D7',ranges:['C5:C6']},
  ]})));
  assert.deepEqual(session.state(),before);
});

test('U-I24 retain an inactive pane and report the active range past the bounded preview',async()=>{
  const session=open(name,original),draft=worksheetZoomEdits();
  session.apply(envelope({...edit,topLeftCell:'A1',selections:[
    {pane:'topLeft',activeCell:'B3',ranges:['B3']},{pane:'bottomRight',activeCell:'D7',ranges:['D7']},
  ]}));
  const ranges=Array.from({length:20},(_,i)=>'D'+(i+1));
  draft.recordSplit(sheet(session),{...position,active:'D19',activeCellId:18,ranges});
  await draft.flush([sheet(session)],async c=>session.apply(c));
  const opened=sheet(open(name,session.serialize())).view;
  const active=opened.selections.at(-1);
  assert.equal(opened.selections[0].activeCell,'B3');
  assert.equal(active.activeCell,'D19');
  assert.equal(active.rangeCount,20);assert.deepEqual(active.ranges,ranges.slice(0,16));
  assert.equal(active.activeRange,'D19');
});
