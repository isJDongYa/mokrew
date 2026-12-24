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
import { tree } from './document-check.mjs';
// OX-071 / OX-075. All edits run on the live AST. XML is only used to build
// additional hostile inputs and to check neighboring part bytes after save.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {unzipSync,zipSync} from 'fflate';

const fixtures = resolve(process.argv[2]), out = resolve(process.argv[3]);
const load = name => import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime',name+'.js')));
const {createPptxDocumentSession:open} = await load('session');
const {readPptxAgentView} = await load('ast/agentView');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const sources = {
  P052:'pptx-07-tables-and-charts.pptx',
  P075:'pptx-28-native-table-valve-handover.pptx',
  P076:'pptx-29-native-table-selection-and-margins.pptx',
  P077:'pptx-30-native-table-borders-fills-and-style-presets.pptx',
  P091:'pptx-44-native-table-conflicting-borders.pptx',
  P182:'regressions/table-style-audit/table-fill-matrix-and-fonts.pptx',
  P183:'regressions/table-style-audit/table-regions-and-fill-cases.pptx',
  P184:'regressions/table-styles/pptx-76-rtl-table-style-layers.pptx',
  P185:'regressions/table-styles/pptx-87-style-presence-colored-default.pptx',
  P186:'regressions/table-styles/pptx-87-style-presence-empty-default.pptx',
  P188:'regressions/text-layout/p163-table-tab-alignment.pptx',
  P201:'regressions/xsd-declarations/pptx-v004-44-native-table-conflicting-borders.pptx',
};
mkdirSync(out,{recursive:true});

const slide = doc => doc.ast().presentation.slides[0];
const table = doc => slide(doc).elements.find(item=>item.type==='table');
const target = doc => ({slideId:slide(doc).id, shapeId:table(doc).id});
const read = (doc,cellId) => readPptxAgentView(doc.ast(),{...target(doc),scope:'table',cellId,limit:100}).pptx;
const ids = items => items.map(item=>item.nativeId);
const uniq = values => {
  assert.equal(new Set(values).size,values.length);
  assert.ok(values.every(v=>Number.isSafeInteger(v) && v>=0 && v<=0xffffffff));
};
const snapshot = doc => ({
  rows:ids(table(doc).rows),columns:ids(table(doc).columns),cells:read(doc).cells.items,
  dimensions:[table(doc).bounds.width,table(doc).bounds.height],
});

function verify(doc,initial) {
  const state = snapshot(doc), n = initial.rows.length;
  uniq(state.rows);
  uniq(state.columns);
  assert.equal(state.rows.length,n+1);
  assert.equal(state.columns.length,initial.columns.length+1);
  for (const original of initial.cells) {
    const cell = read(doc,original.cellKey).cell;
    assert.equal(cell.row,original.row===0 ? n : original.row);
    assert.equal(cell.column,original.column+1);
    for (const prop of ['text','cellKey','ownerCellKey','covered','rowSpan','columnSpan']) assert.equal(cell[prop],original[prop]);
    if (original.row===0) {
      const copy = read(doc,table(doc).rows[0].cells[cell.column].id).cell;
      assert.notEqual(copy.cellKey,cell.cellKey);
      for (const prop of ['text','covered','rowSpan','columnSpan']) assert.equal(copy[prop],cell[prop]);
    }
  }
  assert.equal(state.cells.length,(n+1)*state.columns.length);
  return state;
}

function change(doc,command) {
  const before = doc.ast();
  doc.preflight(command);
  assert.strictEqual(doc.ast(),before);
  const edit = doc.apply(command);
  assert.equal(edit.changed,true);
  const after = doc.ast();
  assert.ok(doc.undo());
  assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo());
  assert.strictEqual(doc.ast(),after);
  return edit.replayCommand ?? command;
}

const part = 'ppt/slides/slide1.xml';
function derived(name,transform) {
  const parts = unzipSync(readFileSync(join(fixtures,sources.P075)));
  const original = Buffer.from(parts[part]).toString();
  const xml = transform(original);
  assert.notEqual(xml,original);
  parts[part] = Buffer.from(xml);
  const path = join(out,name+'.pptx');
  writeFileSync(path,zipSync(parts));
  return path;
}

function commands(doc) {
  const {rows,columns} = table(doc);
  const cmd = (kind,fields) => ({kind:'presentation.'+kind,...target(doc),...fields});
  return [
    cmd('moveTableRow',{rowId:rows[0].id,referenceRowId:rows.at(-1).id,position:'after'}),
    cmd('duplicateTableRow',{rowId:rows.at(-1).id,referenceRowId:rows[0].id,position:'before'}),
    cmd('insertTableColumn',{referenceColumnId:columns[0].id,position:'before'}),
  ];
}

async function exercise(id,input) {
  const bytes = readFileSync(input), original = unzipSync(bytes);
  const doc = open(input,bytes), recovery = open(input,bytes);
  try {
    assert.equal(slide(doc).partPath,part);
    const start = snapshot(doc);
    assert.equal(start.cells.length,start.rows.length*start.columns.length);
    if (id.startsWith('P') && id!=='P052') { uniq(start.rows); uniq(start.columns); }
    const [move,copy,column] = commands(doc);
    if (id==='P075') {
      const before = doc.ast();
      for(const command of [move,copy]){
        for(const changed of [{rowId:'6:row:1'},{referenceRowId:'6:row:1',position:'after'}]){
          assert.throws(()=>doc.apply({...command,...changed}),/vertically merged/u);
          assert.strictEqual(doc.ast(),before);
        }
      }
    }
    const records = [];
    if (id==='P201') {
      // This source intentionally carries every drawing lock. Only unlock
      // the fixture copy, through the public AST command.
      const unlock = locks => change(doc,{kind:'presentation.setShapeLocks',...target(doc),locks});
      for (const operation of [move,copy,column]) assert.throws(()=>doc.preflight(operation),/noSelect/u);
      records.push(unlock({noSelect:false}));
      assert.throws(()=>doc.preflight(copy),/noResize/u);
      records.push(unlock({noResize:false}));
    }
    for (const command of [move,copy,column]) records.push(change(doc,command));
    for(const record of records) recovery.replay(JSON.parse(JSON.stringify(record)));
    const expected = verify(doc,start);
    assert.deepEqual(verify(recovery,start),expected);
    const first = table(doc).rows[0], last = table(doc).rows.at(-1);
    assert.notEqual(first.nativeId,last.nativeId);
    const writes=[];
    for(const archiveMode of ['full','incremental']){
      const file = id+'-'+archiveMode+'.pptx', output = join(out,file);
      writeFileSync(output,doc.serialize({archiveMode}));
      const disk = readFileSync(output), parts = unzipSync(disk);
      assert.deepEqual(Object.keys(parts).sort(),Object.keys(original).sort());
      assert.deepEqual(Object.keys(parts).filter(path=>!Buffer.from(parts[path]).equals(original[path])),[part]);
      const cold = open(output,disk);
      try{
        assert.deepEqual(verify(cold,start),expected);
        const validation = await cold.validateSchema({});
        assert.equal(validation.invalidParts,0,JSON.stringify(validation.issues));
        writes.push({file,sha256:sha(disk),checked:validation.checkedParts});
      }finally{cold.close()}
    }
    assert.deepEqual(readFileSync(input),bytes);
    const compact = ({rows,columns}) => ({rows,columns});
    writeFileSync(join(out,id+'.json'),JSON.stringify({id,source:sources[id]??(id+'.pptx'),input:sha(bytes),...target(doc),
      before:compact(start),after:compact(expected),trackedCells:start.cells.length,writes},null,2)+'\n');
  }finally{doc.close();recovery.close()}
}

for(const [id,file] of Object.entries(sources))test(id+' preserves every original cell key after reorder, copy and insertion',
  ()=>exercise(id,join(fixtures,file)));

test('Partially tagged table accepts explicit +, zero, max, and missing track IDs without collision',()=>{
  const id='mixed';
  return exercise(id,derived(id,xml=>xml.replace('val="3810301"','val=" +0000 "')
    .replace('val="3810303"','val="4294967295"')
    .replace(/<a:extLst><a:ext uri="[^"]+"><a16:rowId [^>]+val="3810302"\/><\/a:ext><\/a:extLst>/u,'')
    .replace('val="4821401"','val="4294967295"')
    .replace(/<a:extLst><a:ext uri="[^"]+"><a16:colId [^>]+val="4821403"\/><\/a:ext><\/a:extLst>/u,'')));
});

for (const axis of ['row','column']) for(const bad of ['duplicate','negative','overflow','decimal','missing','repeated','namespace']){
  test(axis+' '+bad+' rejects ambiguous address before editing and keeps coordinate reads',()=>{
    const id=axis+'-'+bad, isRow=axis==='row';
    const name=isRow?'rowId':'colId', value=isRow?'3810301':'4821401';
    const input=derived(id,xml=>xml.replace(new RegExp('<a16:'+name+' [^>]+val="'+value+'"/>','u'),marker=>{
      if(bad==='namespace')return marker.replace('/2014/main','/2014/wrong');
      if(bad==='missing')return marker.replace(' val="'+value+'"','');
      if(bad==='repeated')return marker+marker;
      return marker.replace(value,({duplicate:String(Number(value)+1),negative:'-1',overflow:'4294967296',decimal:'1.5'})[bad]);
    }));
    const bytes=readFileSync(input),doc=open(input,bytes);
    try{
      const before=doc.ast(), cell=read(doc,'6:cell:0:0').cell;
      assert.equal(cell.text,'Asset');
      assert.equal(cell.cellKey,undefined);
      assert.match(cell.identityIssue,/身份(重复|无效)/u);
      assert.throws(()=>read(doc,'pptx:cell:'+slide(doc).id+':6:3810301:4821401'),/身份/u);
      const cases=commands(doc);
      for (const command of isRow ? cases.slice(0,2) : cases.slice(2)) {
        assert.throws(()=>doc.preflight(command),/身份/u);
        assert.throws(()=>doc.apply(command),/身份/u);
        assert.strictEqual(doc.ast(),before);
      }
      assert.equal(doc.undo(),false);
      assert.deepEqual(readFileSync(input),bytes);
    }finally{doc.close()}
  });
}

test('Merged paragraphs, covered cells and an inserted row retain their identities through split and reopen', () => {
  const file = sources.P052;
  const parts = unzipSync(readFileSync(join(fixtures,file)));
  const text = '<a:t>North Pier</a:t></a:r>';
  const equation = '<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" '+
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m>';
  parts[part] = Buffer.from(Buffer.from(parts[part]).toString().replace(text,text+equation));
  const doc = open(file,zipSync(parts));
  const cell = (r,c) => table(doc).rows[r].cells[c];
  const check = () => {
    const cold = open(file,doc.serialize());
    try {
      assert.deepEqual(table(doc).rows,table(cold).rows);
      assert.deepEqual(read(doc).cells,read(cold).cells);
    } finally {cold.close()}
  };
  try {
    const cmd = (kind,fields) => change(doc,{kind:'presentation.'+kind,...target(doc),...fields});
    const original = cell(1,0).textBody.paragraphs[0].runs.at(-1).math;
    assert.equal(original.id,'paragraph:0:math:0');
    cmd('mergeTableCells',{startCellId:cell(1,1).id,endCellId:cell(0,0).id});
    const paragraphs = cell(0,0).textBody.paragraphs;
    assert.deepEqual(paragraphs.map(p=>p.id),['paragraph:0','paragraph:1','paragraph:2','paragraph:3']);
    const moved = paragraphs[2].runs.at(-1);
    assert.equal(moved.id,'paragraph:2:math:0');
    assert.equal(moved.math.id,moved.id);
    assert.strictEqual(moved.math.ast,original.ast);
    assert.equal(original.id,'paragraph:0:math:0');
    check();
    cmd('insertTableRow',{referenceRowId:table(doc).rows[1].id,position:'after'});
    assert.equal(cell(0,0).rowSpan,2);
    assert.equal(cell(2,0).text,'');
    assert.deepEqual([cell(2,0).rowSpan,cell(2,0).columnSpan,cell(2,1).horizontalMerge],[1,2,true]);
    assert.equal(read(doc,cell(2,1).id).cell.ownerCellId,cell(2,0).id);
    check();
    cmd('splitTableCell',{cellId:cell(0,0).id});
    assert.equal(cell(0,0).rowSpan,1);
    assert.equal(cell(1,0).text,'');
    assert.equal(cell(2,0).columnSpan,2);
    check();
  } finally {doc.close()}
});

for (const [row,position] of [[0,'before'],[0,'after'],[1,'before'],[2,'before']]) {
  test('New row follows the referenced horizontal merges and extends only crossing spans: '+row+' '+position, () => {
    const file = sources.P052, doc = open(file,readFileSync(join(fixtures,file)));
    const cell = (r,c) => table(doc).rows[r].cells[c];
    const edit = (kind,fields) => change(doc,{kind:'presentation.'+kind,...target(doc),...fields});
    try {
      for (const [r,c,y,x] of [[0,0,0,1],[1,0,1,1],[0,2,1,2]]) {
        edit('mergeTableCells',{startCellId:cell(r,c).id,endCellId:cell(y,x).id});
      }
      edit('setTableCellStyle',{cellId:cell(0,0).id,textDirection:'eastAsianVertical',marginLeft:3.6});
      const source = cell(row,0), at = row + Number(position==='after');
      const texts = table(doc).rows.map(r=>r.cells.map(c=>c.text));
      edit('insertTableRow',{referenceRowId:table(doc).rows[row].id,position});
      const moved = r => r + Number(at<=r);
      texts.forEach((values,r) => assert.deepEqual(table(doc).rows[moved(r)].cells.map(c=>c.text),values));
      assert.ok(table(doc).rows[at].cells.every(c=>c.text===''));
      for (const r of [moved(0),moved(1)]) {
        assert.deepEqual([cell(r,0).columnSpan,cell(r,1).horizontalMerge],[2,true]);
      }
      const inserted = cell(at,0);
      assert.deepEqual([inserted.rowSpan,inserted.columnSpan,inserted.textDirection,inserted.marginLeft],
        [1,source.columnSpan,source.textDirection,source.marginLeft]);
      assert.equal(cell(moved(0),2).rowSpan,at===1 ? 3 : 2);
      assert.equal(cell(at,2).verticalMerge===true,at===1);
      const cold = open(file,doc.serialize());
      try {
        assert.deepEqual(table(cold).rows,table(doc).rows);
        assert.deepEqual(read(cold).cells,read(doc).cells);
      } finally {cold.close()}
    } finally {doc.close()}
  });
}

for (const action of ['write','paste','merge','insert']) {
  test('Table cells without a text body or a run survive '+action+' and cold edits', () => {
    const file = sources.P052, parts = unzipSync(readFileSync(join(fixtures,file)));
    const empty = '<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN" altLang="en-US"/></a:p></a:txBody>';
    let index = 0;
    parts[part] = Buffer.from(Buffer.from(parts[part]).toString().replace(/<a:tc><a:txBody>.*?<\/a:txBody>/gu,
      original => ++index===1 ? '<a:tc>' : index===2 ? '<a:tc>'+empty : original));
    const doc = open(file,zipSync(parts));
    const cell = (r,c) => table(doc).rows[r].cells[c];
    const edit = (kind,fields) => change(doc,{kind:'presentation.'+kind,...target(doc),...fields});
    try {
      const a = cell(0,0).id, b = cell(0,1).id;
      const language = {language:'zh-CN',alternativeLanguage:'en-US'};
      assert.equal(cell(0,0).textBody.paragraphs.length,0);
      assert.deepEqual(cell(0,1).textBody.paragraphs[0].endParagraphRunProperties,language);
      assert.throws(()=>doc.preflight({kind:'presentation.setTableCellCharacters',...target(doc),cellId:a,
        replacements:[{paragraphIndex:0,runIndex:0,expected:'',text:'X'}]}),/editable text run/u);
      const fill = cell(0,0).fill;
      if (action==='write') {
        edit('setTableCellText',{cellId:a,paragraphs:[{runs:[{text:'X'}]}]});
        edit('setTableCellText',{cellId:b,paragraphs:[{runs:[{...language,text:'Y'}],endParagraphRunProperties:language}]});
      } else if (action==='paste') {
        edit('pasteTableRange',{startCellId:a,values:[['X','Y']]});
      } else if (action==='merge') {
        const donor = cell(0,2).text;
        edit('mergeTableCells',{startCellId:a,endCellId:cell(0,2).id});
        assert.equal(cell(0,0).text,donor);
        edit('splitTableCell',{cellId:a});
      } else {
        edit('insertTableRow',{referenceRowId:table(doc).rows[0].id,position:'after'});
        edit('insertTableColumn',{referenceColumnId:table(doc).columns[0].id,position:'after'});
        assert.equal(cell(1,1).text,'');
      }
      assert.deepEqual(cell(0,0).fill,fill);
      if (action==='write'||action==='paste') {
        assert.deepEqual(cell(0,1).textBody.paragraphs[0].endParagraphRunProperties,language);
        assert.equal(cell(0,0).textBody.paragraphs[0].runs[0].id,'run:0');
        edit('setTableCellCharacters',{cellId:a,replacements:[{paragraphIndex:0,runIndex:0,expected:'X',text:'XY'}]});
      }
      const output = doc.serialize();
      const cold = open(file,output);
      try {
        assert.deepEqual(table(cold).rows,table(doc).rows);
        assert.deepEqual(read(cold).cells,read(doc).cells);
        if(action==='write'||action==='paste') {
          const native = Buffer.from(unzipSync(output)[part]).toString().split('<a:tc>')[1].split('</a:tc>')[0];
          assert.match(native,/^<a:txBody>.*<a:t>XY<\/a:t>.*<\/a:txBody><a:tcPr /u);
          change(cold,{kind:'presentation.setTableCellCharacters',...target(cold),cellId:a,
            replacements:[{paragraphIndex:0,runIndex:0,expected:'XY',text:'XYZ'}]});
          assert.equal(table(cold).rows[0].cells[0].text,'XYZ');
        }
      } finally {cold.close()}
    } finally {doc.close()}
  });
}
