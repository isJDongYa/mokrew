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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck, xlsxFixtureBaseline } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { spawnSync } from 'node:child_process';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const runFiles=xlsxSchemaCheck('calculation-chain');
const baseline = xlsxFixtureBaseline(runFiles.fixtures);
const { validateXlsxPackageForSave } = await xlsxPart('spreadsheet/validation.js');

const fixtures = runFiles.fixtures, schemaRoot = runFiles.schema;
const opts = {preview:false};
const base = blank('test.xlsx',opts);
const seed = unzipSync(base.serialize());
base.close();
const types = '[Content_Types].xml', book = 'xl/workbook.xml', rels = 'xl/_rels/workbook.xml.rels';
const sheet = 'xl/worksheets/sheet1.xml', chain = 'xl/plan/cells.xml';
const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const address = '<c i="1" r="A1"/><c r="B1"/><c r="C1"/>';
const rebuild = {kind:'workbook.rebuildCalculationChain'}, drop = {kind:'workbook.deleteCalculationChain'};
const xml = (parts,path) => strFromU8(parts[path]);
const edit = (parts,path,a,b) => {
  const source = xml(parts,path);
  assert.ok(source.includes(a),path+' '+a);
  parts[path] = strToU8(source.replace(a,b));
};
function sample(strict, cells, settings = '', id = 1) {
  const parts = {...seed};
  edit(parts,book,'sheetId="1"','sheetId="'+id+'"');
  if (settings) edit(parts,book,'</workbook>',settings+'</workbook>');
  edit(parts,sheet,'<sheetData/>','<sheetData><row><c><f>1+1</f><v>8</v></c><c><f t="normal">A1+1</f><v>9</v></c>'
    +'<c r="C1"><f t="array" ref="C1">B1+1</f><v>10</v></c><c><v>0</v></c></row></sheetData>');
  edit(parts,sheet,'dimension ref="A1"','dimension ref="A1:D1"');
  if (cells !== undefined) {
    parts[chain] = strToU8('<calcChain xmlns="'+ns+'">'+cells+'</calcChain>');
    edit(parts,types,'</Types>','<Override PartName="/'+chain+'" ContentType="'+mime+'calcChain+xml"/></Types>');
    edit(parts,rels,'</Relationships>','<Relationship Id="rOrder" Type="'+rel+'/calcChain" Target="plan/cells.xml"/></Relationships>');
  }
  if (strict) for (const path in parts) parts[path] = strToU8(xml(parts,path)
    .replaceAll(ns,'http://purl.oclc.org/ooxml/spreadsheetml/main')
    .replaceAll(rel,'http://purl.oclc.org/ooxml/officeDocument/relationships'));
  return parts;
}
const start = parts => open('example.xlsx',zipSync(parts),opts);
function schema(parts,strict,invalid) {
  if (!schemaRoot) return;
  for (const path of [book,sheet,chain,'xl/calcChain.xml']) if (parts[path]) {
    const validation = spawnSync('xmllint',['--nonet','--noout','--schema',join(schemaRoot,strict?'schema1':'schema4','sml.xsd'),'-'],{input:parts[path]});
    assert.equal(validation.status,invalid === path ? 3 : 0,path+' '+validation.stderr);
  }
}
function roundtrip(session,strict,check) {
  for (const mode of ['incremental','full']) {
    const {bytes,report} = session.compile({mode});
    if (mode === 'incremental') assert.deepEqual(report.unplanned,[]);
    const saved = unzipSync(bytes);
    schema(saved,strict);
    const reopened = open('out.xlsx',bytes,opts);
    try { check(reopened.ast().workbook,saved); } finally { reopened.close(); }
  }
}
for (const strict of [true,false]) {
  const family = strict ? 'Strict' : 'Transitional';
  function cachedRows(settings, formula='A1+1', chainCells) {
    const parts=sample(strict,chainCells,settings);
    const data='<sheetData><row r="1"><c r="A1"><v>4</v></c><c r="B1"><v>5</v></c>' +
      '<c r="C1"><f>'+formula+'</f><v>5</v></c><c r="D1"><f>B1+C1</f><v>10</v></c></row></sheetData>';
    edit(parts,sheet,xml(parts,sheet).match(/<sheetData>.*?<\/sheetData>/u)[0],data);
    return parts;
  }
  test(family+' scalar replacements carry verified dependencies without adding a reload or a calculation ID',()=>{
    for(const settings of ['', '<calcPr calcId="741" calcOnSave="0"/>']){
      const input=cachedRows(settings);
      const s=start(input);
      try {
        const check=values=>roundtrip(s,strict,(model,saved)=>{
          assert.deepEqual(model.calculation,s.ast().workbook.calculation);
          assert.equal(xml(saved,book),xml(input,book));
          assert.deepEqual([...xml(saved,sheet).matchAll(/<v>(\d+)<\/v>/gu)].map(m=>Number(m[1])),values);
        });
        const id=s.ast().workbook.sheets[0].id;
        s.apply({kind:'sheet.setCell',sheet:id,cell:'A1',value:6});
        check([6,5,7,12]);
        s.apply({kind:'sheet.setTypedCell',sheetId:id,cell:'B1',content:{kind:'number',value:9}});
        check([6,9,7,16]);
        s.undo(); check([6,5,7,12]);
        s.redo(); check([6,9,7,16]);
        s.apply({kind:'sheet.setRange',sheet:id,startCell:'A1',values:[[5,6]]});
        check([5,6,6,12]);
      } finally {s.close()}
    }
  });
  test(family+' scalar cache updates preserve a complete calculation chain and reject an incomplete chain',()=>{
    const complete='<c r="C1" i="1"/><c r="D1"/>';
    for(const cells of [complete,'<c r="C1" i="1"/>']){
      const input=cachedRows('<calcPr calcId="741"/>',undefined,cells);
      const s=start(input);
      try {
        const id=s.ast().workbook.sheets[0].id;
        s.apply({kind:'sheet.setCell',sheet:id,cell:'A1',value:6});
        roundtrip(s,strict,(model,saved)=>{
          if (cells === complete) {
            assert.deepEqual(model.calculationChain,s.ast().workbook.calculationChain);
            assert.deepEqual(model.calculation,s.ast().workbook.calculation);
            for(const path of [book,chain,rels,types])assert.equal(xml(saved,path),xml(input,path));
            assert.match(xml(saved,sheet),/<v>12<\/v>/u);
          } else {
            assert.equal(model.calculationChain,undefined);
            assert.equal(model.calculation.fullCalculationOnLoad,true);
            assert.equal(model.calculation.calculationCompleted,false);
          }
        });
      } finally {s.close()}
    }
  });
  test(family+' pending, unsupported and structural edits keep their recalculation request',()=>{
    for(const [settings,formula] of [
      ['<calcPr fullCalcOnLoad="1"/>'],['<calcPr calcCompleted="0"/>'],['<calcPr calcMode="manual"/>'],
      ['<calcPr forceFullCalc="1"/>'],['','_xlfn.UNKNOWNFN(A1)'],['','replace formula'],
    ]){
      const structural=formula==='replace formula';
      const s=start(cachedRows(settings,structural?undefined:formula));
      try {
        const write=(cell,value)=>s.apply({kind:'sheet.setCell',sheet:s.ast().workbook.sheets[0].id,cell,value});
        if(structural)write('C1',8);
        write('A1',6);
        roundtrip(s,strict,model=>{
          assert.equal(model.calculation.fullCalculationOnLoad,true);
          assert.equal(model.calculation.calculationCompleted,false);
        });
      } finally {s.close()}
    }
  });
  test(family+' array anchor and its explicit child retain both chain records and one formula',()=>{
    const pair='<c i="1" r="C1" l="1" a="1"/><c i="1" r="C1" s="1"/>';
    for(const omit of [false,true]) {
      const input=sample(strict,pair+'<c r="A1"/>'+(omit?'':'<c r="B1" s="0"/>'));
      const session=start(input);
      try {
        const chainModel=session.ast().workbook.calculationChain;
        assert.deepEqual(chainModel.omissions,omit?[{sheetId:'workbook:sheet:1',count:1,first:'B1'}]:undefined);
        const rows=chainModel.cells;
        assert.notEqual(rows[0].id,rows[1].id);
        assert.deepEqual(rows.slice(0,3).map(c=>[c.cell,c.arrayFormula,c.declaredArray,c.childChain,c.newDependencyLevel]),[
          ['C1',true,undefined,false,true],['C1',true,false,true,false],['A1',false,undefined,true,false],
        ]);
        const original=(book,parts)=>{
          assert.deepEqual(book.calculationChain,chainModel);
          assert.deepEqual(parts[chain],input[chain]);
          assert.deepEqual(parts[sheet],input[sheet]);
        };
        roundtrip(session,strict,original);
        session.apply(rebuild);
        const rebuilt=book=>assert.deepEqual(book.calculationChain.cells.map(c=>c.cell),['A1','B1','C1']);
        roundtrip(session,strict,rebuilt);
        assert.ok(session.undo()); roundtrip(session,strict,original);
        assert.ok(session.redo()); roundtrip(session,strict,rebuilt);
      } finally { session.close(); }
    }
  });
  test(family+' inherited child state is valid on a paired entry, explicit reset is not',()=>{
    const before='<c i="1" r="A1" s="1"/><c r="B1"/><c r="C1" a="true"/>';
    const input=sample(strict,before+'<c r="c1"/>');
    const session=start(input);
    try {
      const model=session.ast().workbook.calculationChain;
      assert.equal(model.omissions,undefined);
      assert.deepEqual(model.cells.map(c=>[c.cell,c.childChain]),[['A1',true],['B1',true],['C1',true],['C1',true]]);
      roundtrip(session,strict,(book,parts)=>{
        assert.deepEqual(book.calculationChain,model);
        assert.deepEqual(parts[chain],input[chain]);
      });
    } finally { session.close(); }
    assert.throws(()=>start(sample(strict,before+'<c r="C1" s="0"/>')),/Duplicate XLSX calculation chain cell/u);
  });
  test(family+' duplicates require adjacent array and child flags on the same formula anchor',()=>{
    const parent='<c i="1" r="C1" a="1"/>', child='<c r="c1" s="true"/>';
    const reject=parts=>assert.throws(()=>start(parts),/Duplicate XLSX calculation chain cell/u);
    for(const links of [
      parent+parent,parent+child+child,parent+'<c r="A1"/>'+child,
      parent+'<c r="C1"/>',parent+'<c r="C1" s="0"/>',
      parent+'<c r="C1" s="1" l="1"/>',parent+'<c r="C1" s="1" t="1"/>',
      parent+'<c r="C1" s="1" a="1"/>','<c r="C1" i="1"/>'+child,
      '<c r="C1" i="1" a="1" s="1"/>'+child,'<c r="C1" i="1" a="1" t="1"/>'+child,
      '<c r="A1" i="1" a="1"/><c r="A1" s="1"/>','<c r="B1" i="1" a="1"/><c r="B1" s="1"/>',
      '<c i="1" r="C1" s="1"/>'+parent,
      ...(!strict?[parent+'<c ref="C1" s="1"/>', '<c ref="C1" i="1" a="1"/>'+child]:[]),
    ]) reject(sample(strict,links));
    for(const ref of ['', ' ref="A1:C1"']){
      const parts=sample(strict,parent+child);
      edit(parts,sheet,' t="array" ref="C1"',' t="array"'+ref);
      reject(parts);
    }
  });
  function spillWithChain(suffix='') {
    const s=start(sample(strict));
    try {
      const id=s.ast().workbook.sheets[0].id;
      s.apply({kind:'sheet.setCell',sheet:id,cell:'E2',value:null,
        formula:{kind:'dynamicArray',text:'SEQUENCE(2,2)',range:'E2:F3'}});
      const parts=unzipSync(s.serializeForSave());
      const familyNs=strict?'http://purl.oclc.org/ooxml/spreadsheetml/main':ns;
      const familyRel=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':rel;
      parts[chain]=strToU8('<calcChain xmlns="'+familyNs+'">'+address+'<c r="E2" i="1" a="1"/>'+suffix+'</calcChain>');
      edit(parts,types,'</Types>','<Override PartName="/'+chain+'" ContentType="'+mime+'calcChain+xml"/></Types>');
      edit(parts,rels,'</Relationships>','<Relationship Id="rOrder" Type="'+familyRel+'/calcChain" Target="plan/cells.xml"/></Relationships>');
      return parts;
    } finally {s.close()}
  }
  test(family+' clearing or replacing a dynamic owner invalidates its old chain before workbook revalidation',()=>{
    const source=spillWithChain();
    for(const clear of [true,false]) {
      const s=start(source);
      try {
        const id=s.ast().workbook.sheets[0].id;
        const at=cell=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:id,cell}}).xlsx.cell;
        const data=()=>['E2','F2','E3','F3'].map(a=>at(a).value);
        assert.deepEqual(data(),[1,2,3,4]);
        assert.equal(at('F3').formulaMembership.masterCell,'E2');
        const original=(model,parts)=>{
          assert.deepEqual(parts[chain],source[chain]);
          assert.deepEqual(parts[sheet],source[sheet]);
          assert.deepEqual(model.calculationChain.cells.map(c=>c.cell),['A1','B1','C1','E2']);
        };
        const check=(model,parts)=>{
          assert.equal(model.calculationChain,undefined);
          assert.equal(parts[chain],undefined);
          assert.doesNotMatch(xml(parts,rels),/\/calcChain"/u);
          assert.doesNotMatch(xml(parts,types),/\.calcChain\+xml/u);
          assert.equal(model.calculation.fullCalculationOnLoad,true);
          assert.doesNotMatch(xml(parts,sheet),/SEQUENCE/u);
          assert.match(xml(parts,sheet),/A1\+1/u);
        };
        const next=[clear?null:99,null,null,null];
        const op=clear?{kind:'sheet.setCell',sheet:id,cell:'E2',value:null}:
          {kind:'sheet.setTypedCell',sheetId:id,cell:'E2',content:{kind:'number',value:99}};
        assert.throws(()=>s.apply({...op,cell:'F3'}),/spill|溢出/u);
        s.apply(op); assert.deepEqual(data(),next); roundtrip(s,strict,check);
        assert.ok(s.undo()); assert.deepEqual(data(),[1,2,3,4]); roundtrip(s,strict,original);
        assert.ok(s.redo()); assert.deepEqual(data(),next); roundtrip(s,strict,check);
      } finally {s.close()}
    }
  });
  test(family+' dynamic owner edits preserve the original when the chain is malformed or has opaque data',()=>{
    const malformed=spillWithChain('<c r="D1"/>');
    assert.throws(()=>start(malformed),/calculation chain cell does not contain a formula/iu);
    const parts=spillWithChain('<extLst><ext uri="urn:test"><keep xmlns="urn:test"/></ext></extLst>');
    const s=start(parts);
    try {
      const state=s.state(),id=s.ast().workbook.sheets[0].id;
      for (const value of [null,99]) {
        assert.throws(()=>s.apply({kind:'sheet.setCell',sheet:id,cell:'E2',value}),{code:'XLSX_OPAQUE_CALCULATION_CHAIN'});
        assert.deepEqual(s.state(),state);
      }
      roundtrip(s,strict,(model,saved)=>{
        assert.equal(model.calculationChain.opaquePayload,true);
        assert.deepEqual(saved[chain],parts[chain]);
        assert.deepEqual(saved[sheet],parts[sheet]);
      });
    } finally {s.close()}
  });
  // A fixed array can list a second dependency level, one entry per
  // physical result, ending at the master already listed in the first.
  const master='<c r="D1" i="1" a="1"/>';
  const order='<c r="F2" l="1"/><c r="E2"/><c r="D2"/><c r="F1"/><c r="E1"/><c r="D1"/>';
  function rectangle(body=master+order) {
    const parts=sample(strict,'<c i="1" r="C1" l="1"/>'+body);
    const row1='<row><c><v>1</v></c><c><v>5</v></c><c><f>A1+1</f><v>2</v></c>'+
      '<c r="D1"><f t="array" ref="D1:F2">TRANSPOSE(A1:B3)</f><v>1</v></c><c><v>2</v></c><c><v>3</v></c></row>';
    const row2='<row><c><v>2</v></c><c><v>7</v></c><c r="D2"><v>5</v></c><c><v>7</v></c><c r="F2"><v>8</v></c></row>';
    const row3='<row><c><v>3</v></c><c><v>8</v></c><c r="F3"><v>9</v></c></row>';
    edit(parts,sheet,xml(parts,sheet).match(/<sheetData>.*?<\/sheetData>/u)[0],'<sheetData>'+row1+row2+row3+'</sheetData>');
    edit(parts,sheet,'dimension ref="A1:D1"','dimension ref="A1:F3"');
    return parts;
  }
  test(family+' fixed array result order retains all chain entries and just one formula owner',()=>{
    const input=rectangle();
    const session=start(input);
    try {
      const source=session.ast().workbook.calculationChain;
      assert.equal(source.omissions,undefined);
      assert.deepEqual(source.cells.map(c=>c.cell),['C1','D1','F2','E2','D2','F1','E1','D1']);
      assert.equal(new Set(source.cells.map(c=>c.id)).size,8);
      assert.ok(source.cells.slice(1).every(c=>c.arrayFormula));
      assert.ok(source.cells.slice(2).every(c=>c.declaredArray===false));
      const owner=session.ast().worksheets.values().next().value;
      const followers=owner.cells.filter(c=>c.formulaMembership?.masterCell==='D1' && c.reference!=='D1');
      assert.deepEqual(followers.map(c=>c.reference),['E1','F1','D2','E2','F2']);
      assert.ok(followers.every(c=>c.formula===undefined));
      const before=session.state();
      assert.throws(()=>session.apply({kind:'sheet.setCell',sheet:owner.id,cell:'F2',value:18}),/D1:F2/u);
      assert.deepEqual(session.state(),before);
      const original=(model,parts)=>{
        assert.deepEqual(model.calculationChain,source);
        assert.deepEqual(parts[chain],input[chain]);
        assert.deepEqual(parts[sheet],input[sheet]);
      };
      roundtrip(session,strict,original);
      session.apply(rebuild);
      const rebuilt=book=>assert.deepEqual(book.calculationChain.cells.map(c=>c.cell).sort(),['C1','D1']);
      roundtrip(session,strict,rebuilt);
      assert.ok(session.undo()); roundtrip(session,strict,original);
      assert.ok(session.redo()); roundtrip(session,strict,rebuilt);
    } finally {session.close()}
  });
  test(family+' fixed array chain does not absorb unrelated caches or weaken duplicate validation',()=>{
    const reject=p=>assert.throws(()=>start(p),/calculation chain|range/iu);
    const list=master+order;
    for (const body of [
      order, list.replace('<c r="E1"/><c r="D1"/>','<c r="E1"/>'), list+'<c r="D1"/>',list+'<c r="E2"/>',
      list.replace('a="1"','s="1"'),list.replace('a="1"','a="1" t="1"'),
      list.replace(' l="1"',''), list.replace('F2','F3'),list.replace('E2','B1'),
      list.replace('F2','D2'),list.replace('E1','F1'),list.replace('E2','C1'),
      list.replace('r="E2"','r="E2" a="1"'),list.replace('r="E2"','r="E2" s="1"'),
      list.replace('r="E2"','r="E2" t="1"'),list.replace('r="E2"','r="E2" l="1"'),
      list.replace('r="E2"','r="E2" i="2"'),list.replace('r="E2"','ref="E2"'),
      list.replace('<c r="E1"/><c r="D1"/>','<c r="E1"/><c r="F3"/>'),
    ]) reject(rectangle(body));
    // E2 has a real cached value in both sheets. A cross-sheet jump and
    // return inside the candidate block still cannot prove membership.
    const cross=rectangle(list.replace('r="E2"','r="E2" i="2"').replace('r="D2"','r="D2" i="1"'));
    cross['xl/worksheets/sheet2.xml']=cross[sheet];
    const uri=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':rel;
    edit(cross,book,'</sheets>','<sheet name="Sheet2" sheetId="2" r:id="rSecond"/></sheets>');
    edit(cross,rels,'</Relationships>','<Relationship Id="rSecond" Type="'+uri+'/worksheet" Target="worksheets/sheet2.xml"/></Relationships>');
    edit(cross,types,'</Types>','<Override PartName="/xl/worksheets/sheet2.xml" ContentType="'+mime+'worksheet+xml"/></Types>');
    assert.throws(()=>start(cross),/calculation chain array member: workbook:sheet:2!E2/u);
    for (const [old,next] of [
      [' r="D1"',' r="D1" cm="1"'],[' r="F2"',' r="F2" cm="1"'],
      ['<c r="F2"><v>8</v></c>',''],['r="F2"><v>','r="F2"><f>8</f><v>'],
      ['TRANSPOSE(A1:B3)',''],['t="array"','t="normal"'],
      ['D1:F2','A1:F2'],['D1:F2','D1:F1'],['D1:F2','D1:XFD1048576']
    ]) {
      const parts=rectangle();
      edit(parts,sheet,old,next);
      reject(parts);
    }
  });
  // Two fixed owners at the first level. A single-cell array has a
  // separate child entry; its inherited s flag survives the next level.
  const parentRows='<c i="1" r="D1" a="1"/><c r="C1" a="1"/><c r="C1" s="1"/><c r="G1" a="1"/><c r="B1"/>';
  const extraResult='<c r="G1"/><c r="G2"/>';
  function twoOwners(body=parentRows+order+extraResult) {
    const parts=rectangle();
    edit(parts,chain,'<c i="1" r="C1" l="1"/>'+master+order,body);
    edit(parts,sheet,'<c><v>5</v></c><c><f>A1+1</f><v>2</v></c>',
      '<c><f>4+1</f><v>5</v></c><c><f t="array" ref="C1">A1+1</f><v>2</v></c>');
    edit(parts,sheet,'<c><v>3</v></c></row><row><c><v>2</v></c>',
      '<c><v>3</v></c><c r="G1"><f t="array" ref="G1:G2">A1:A2</f><v>1</v></c></row><row><c><v>2</v></c>');
    edit(parts,sheet,'<c r="F2"><v>8</v></c>','<c r="F2"><v>8</v></c><c><v>2</v></c>');
    edit(parts,sheet,'dimension ref="A1:F3"','dimension ref="A1:G3"');
    return parts;
  }
  test(family+' a level may pair single-cell fixed array declarations with their cached result',()=>{
    const pairs='<c i="1" r="C1" a="1" l="1"/><c i="1" r="C1"/><c i="1" r="B1" a="1"/><c i="1" r="B1"/>';
    const single=()=>{
      const parts=sample(strict,pairs+'<c i="1" r="A1"/>');
      edit(parts,sheet,'<f t="normal">A1+1</f>','<f t="array" ref="B1">A1+1</f>');
      return parts;
    };
    const parts=single(),s=start(parts);
    try {
      const value=s.ast().workbook.calculationChain;
      assert.deepEqual(value.cells.map(c=>c.cell),['C1','C1','B1','B1','A1']);
      assert.ok(value.cells.every(c=>!c.childChain));
      assert.equal(value.omissions,undefined);
      assert.equal(value.cells[1].declaredArray,false);
      roundtrip(s,strict,(book,out)=>{
        assert.deepEqual(book.calculationChain,value);
        assert.deepEqual(out[chain],parts[chain]);
      });
    }finally{s.close()}
    for (const [p,from,to]of [
      [chain,' l="1"',''],[chain,'r="C1"/>','r="C1" s="0"/>'],
      [chain,'r="C1"/>','r="C1" t="1"/>'],[chain,'r="C1"/>','r="C1" l="1"/>'],
      [chain,'r="C1"/>','r="C1" a="1"/>'],[chain,'r="C1"/>','r="C1"/><c r="C1"/>'],
      [sheet,' t="array" ref="C1"',''],[sheet,' ref="C1"',' ref="C1:D1"'],
      [sheet,'<v>10</v>',''],[sheet,'<c r="C1">','<c r="C1" cm="1">'],
    ]){
      const bad=single();edit(bad,p,from,to);
      assert.throws(()=>start(bad),/calculation chain|range|metadata/iu);
    }
  });
  test(family+' fixed results may begin with their master then enumerate every other cell in reverse order',()=>{
    const ownerFirst='<c r="D1" l="1"/><c r="F2"/><c r="E2"/><c r="D2"/><c r="F1"/><c r="E1"/>';
    const input=rectangle(master+ownerFirst),s=start(input);
    try {
      const model=s.ast().workbook.calculationChain;
      assert.deepEqual(model.cells.map(c=>c.cell),['C1','D1','D1','F2','E2','D2','F1','E1']);
      assert.ok(model.cells.slice(2).every(c=>c.arrayFormula&&!c.declaredArray));
      roundtrip(s,strict,(book,out)=>{
        assert.deepEqual(book.calculationChain,model);
        assert.deepEqual(out[chain],input[chain]);
      });
    }finally{s.close()}
    for(const group of [ownerFirst.replace('F2','F1'),ownerFirst.replace('F1','F2'),
      ownerFirst.replace('F1','D1'),ownerFirst.replace('E1','F3'),ownerFirst.replace('<c r="E1"/>','')])
      assert.throws(()=>start(rectangle(master+group)),/calculation chain/iu);
  });

  test(family+' delayed fixed-array results admit consecutive complete blocks in either direction',()=>{
    const parts=twoOwners(),s=start(parts);
    try {
      const source=s.ast().workbook.calculationChain;
      assert.equal(source.omissions,undefined);
      assert.deepEqual(source.cells.map(c=>c.cell),['D1','C1','C1','G1','B1','F2','E2','D2','F1','E1','D1','G1','G2']);
      assert.ok(source.cells.slice(5).every(c=>c.arrayFormula && c.childChain && c.declaredArray===false));
      assert.deepEqual(source.cells.filter(c=>c.newDependencyLevel).map(c=>c.cell),['F2']);
      const intact=(book,p)=>{
        assert.deepEqual(book.calculationChain,source);
        assert.deepEqual(p[chain],parts[chain]);
      };
      roundtrip(s,strict,intact);
      s.apply(rebuild);
      const unique=book=>assert.deepEqual(book.calculationChain.cells.map(c=>c.cell).sort(),['B1','C1','D1','G1']);
      roundtrip(s,strict,unique);
      assert.ok(s.undo());roundtrip(s,strict,intact);
      assert.ok(s.redo());roundtrip(s,strict,unique);
    }finally{s.close()}
  });
  test(family+' delayed array results reject ambiguous membership and extra records',()=>{
    const entries=parentRows+order;
    for (const body of [
      entries+'<c r="G1"/>',entries+'<c r="G2"/>',entries+extraResult+extraResult,
      entries+extraResult.replace('G2','F3'),entries+extraResult.replace('"G2"','"G2" s="1"'),
      entries+extraResult.replace('G2','B1'),entries+extraResult.replace('"G1"','"G1" a="1"'),
      entries+extraResult.replace('"G1"','"G1" t="1"'),entries+extraResult.replace('"G2"','"G2" s="0"'),
      entries.replace(' l="1"','')+extraResult,entries.replace('r="E1"','r="E1" s="0"')+extraResult,
      entries.replace('<c r="G1" a="1"/>','')+extraResult,entries+extraResult+order,
      parentRows+'<c r="G1" l="1"/><c r="G2"/><c r="G1"/>',
    ]) assert.throws(()=>start(twoOwners(body)),/calculation chain|range/iu);
  });

  test(family+' fixed array chain with extra markup is preserved and cannot be overwritten',()=>{
    const parts=rectangle(master+order+'<extLst><ext uri="urn:test"><keep xmlns="urn:test"/></ext></extLst>');
    const s=start(parts);
    try {
      assert.equal(s.ast().workbook.calculationChain.opaquePayload,true);
      for(const cmd of [rebuild,drop]) assert.throws(()=>s.apply(cmd),{code:'XLSX_OPAQUE_CALCULATION_CHAIN'});
      const id=s.ast().workbook.sheets[0].id;
      s.apply({kind:'sheet.setCell',sheet:id,cell:'A1',value:11});
      roundtrip(s,strict,(book,saved)=>{
        assert.equal(book.calculationChain.opaquePayload,true);
        assert.deepEqual(saved[chain],parts[chain]);
        assert.match(xml(saved,sheet),/<c r="D1"[^>]*><f[^>]*>TRANSPOSE\(A1:B3\)<\/f><v>11<\/v>/u);
      });
    } finally {s.close()}
  });
  test(family+' S-P01 CT_CalcCell, CT_CalcChain inheritance, array precedence, implicit grid and signed sheet IDs', () => {
    for (const id of [0,70000,2147483647]) {
      const input = sample(strict,'<c i="+'+id+'" r="A1" s="1" t="true"/><c '+(strict?'r':'ref')+'="B1" a="1"/>'
        +'<c r="C1" l="1" s="false"/><extLst/>','',id);
      schema(input,strict);
      const session = start(input);
      const {cells} = session.ast().workbook.calculationChain;
      assert.deepEqual(cells.map(c=>[c.sheetId,c.cell,c.referenceAttribute,c.childChain,c.newDependencyLevel,c.newThread,c.arrayFormula]),[
        ['workbook:sheet:'+id,'A1','r',true,false,true,false],
        ['workbook:sheet:'+id,'B1',strict?'r':'ref',true,false,false,false],
        ['workbook:sheet:'+id,'C1','r',false,true,false,true],
      ]);
      session.apply(rebuild);
      roundtrip(session,strict,(model,parts)=>{
        assert.equal(model.calculationChain.partPath,chain);
        assert.deepEqual(model.calculationChain.cells.map(c=>c.cell),['A1','B1','C1']);
        assert.match(xml(parts,chain),/<c r="C1" a="1"\s*\/>/u);
        assert.equal(xml(parts,chain).split(' i="').length,2);
        assert.match(xml(parts,rels),/Id="rOrder"/u);
        assert.equal(model.calculation.fullCalculationOnLoad,true);
        assert.equal(model.calculation.calculationCompleted,false);
      });
      session.close();
    }
  });
  test(family+' S-42 CT_CalcPr ST_CalcMode ST_RefMode settings, discard chain and regenerate', () => {
    const session = start(sample(strict,address));
    assert.deepEqual(session.ast().workbook.calculation,{mode:'auto',referenceMode:'A1',fullCalculationOnLoad:false,iterate:false,
      iterationCount:100,iterationDelta:0.001,fullPrecision:true,calculationCompleted:true,calculateOnSave:true,
      concurrentCalculation:true,forceFullCalculation:false});
    for (const mode of ['manual','autoNoTable','auto']) {
      const settings = {calculationId:0,mode,referenceMode:mode==='auto'?'A1':'R1C1',iterate:true,iterationCount:7,iterationDelta:0.00002,
        fullPrecision:false,concurrentCalculation:false,concurrentManualCount:3,calculateOnSave:false,forceFullCalculation:false};
      session.apply({kind:'workbook.setCalculation',...settings});
      roundtrip(session,strict,(model,parts)=>{
        for (const [name,value] of Object.entries(settings)) assert.equal(model.calculation[name],value,name);
        assert.match(xml(parts,book),/calcId="0"/u);
      });
    }
    session.apply(drop);
    roundtrip(session,strict,(model,parts)=>{
      assert.equal(model.calculationChain,undefined);
      assert.equal(parts[chain],undefined);
      for (const path of [types,rels]) assert.doesNotMatch(xml(parts,path),/calcChain|plan\/cells/u);
      assert.equal(model.calculation.forceFullCalculation,true);
      assert.equal(model.calculation.calculateOnSave,true);
    });
    session.apply(rebuild);
    roundtrip(session,strict,(model,parts)=>{
      assert.equal(model.calculationChain.cells.length,3);
      assert.equal(model.calculationChain.partPath,'xl/calcChain.xml');
      for (const path of [types,rels]) assert.match(xml(parts,path),/calcChain/u);
    });
    session.close();
  });
  test(family+' reject invalid chain and malformed settings, allow absent optional chain', () => {
    const noChain = start(sample(strict));
    assert.equal(noChain.ast().workbook.calculationChain,undefined);
    for (const delta of [{mode:'automatic'},{referenceMode:'B2'},{iterate:1},{iterationCount:null},{iterationCount:4294967296},
      {iterationDelta:NaN},{concurrentManualCount:-1},{calculationId:0.1}]) {
      const before = noChain.serialize();
      assert.throws(()=>noChain.apply({kind:'workbook.setCalculation',...delta}));
      assert.deepEqual(noChain.serialize(),before);
    }
    noChain.apply({kind:'workbook.recalculate'});
    roundtrip(noChain,strict,(_model,parts)=>{
      const values = [...xml(parts,sheet).matchAll(/<v>(\d+)<\/v>/gu)].map(([,v])=>v);
      assert.deepEqual(values,['2','3','4','0']);
    });
    noChain.close();
    for (const text of ['', '<extLst/>'+address,address+'<extLst/><extLst/>','<c r="A1" i="2147483648"/>','<c r="A1" s="on" i="1"/>']) {
      const input = sample(strict,text);
      schema(input,strict,chain);
      assert.throws(()=>start(input),/calculation|range/i,text);
    }
    for (const text of ['<c r="A1"/>','<c i="1"/>','<c i="1" ref="A1" r="A1"/>','<c i="1" ref="B1" r="A1"/>',
      '<c i="1" r="D1"/>','<c i="2" r="A1"/>','<c i="1" r="XFE1"/>','<c i="1" r="A1048577"/>',address+'<c r="A1"/>',
      ...(strict?['<c ref="B1" i="1"/>']:[])]) assert.throws(()=>start(sample(strict,text)),/calculation chain/i,text);
    for (const attrs of ['calcMode="automatic"','refMode="A2"','iterateDelta="0x01"','calcId="-1"','iterate="on"','iterateCount="4294967296"']) {
      const input = sample(strict,undefined,'<calcPr '+attrs+'/>');
      schema(input,strict,book);
      assert.throws(()=>start(input),/calculation|number|integer|range/i,attrs);
    }
    assert.throws(()=>start(sample(strict,undefined,'<calcPr/><calcPr/>')),/calcPr/);
    const tooLarge = start(sample(strict,undefined,'',2147483648));
    assert.throws(()=>tooLarge.apply(rebuild),/cannot represent/);
    tooLarge.close();
  });
}
test('S-P01, S-P23, S-P24 package ownership, MIME and cardinality',()=>{
  const check = parts => validateXlsxPackageForSave(new Map(Object.entries(parts)));
  for (const strict of [true,false]) {
    check(sample(strict,address));
    const orphan = sample(strict,address);
    delete orphan[chain];
    assert.throws(()=>check(orphan),/missing/i);
    for (const [path,kind] of [[chain,'calcChain'],[book,'sheet.main'],[sheet,'worksheet']]) {
      const parts = sample(strict,address);
      parts['xl/other.xml'] = parts[path];
      edit(parts,types,'</Types>','<Override PartName="/xl/other.xml" ContentType="'+mime+kind+'+xml"/></Types>');
      assert.throws(()=>check(parts),/unreferenced|duplicate|multiple/i);
    }
    const missing = sample(strict);
    edit(missing,sheet,'<sheetData>','<sheetData/><sheetData>');
    assert.throws(()=>check(missing),/sheetData/);
    const wrong = sample(strict,address);
    edit(wrong,types,'calcChain+xml','styles+xml');
    assert.throws(()=>check(wrong),/content type/i);
    const extra = sample(strict,address);
    const uri = strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':rel;
    const edge = '<Relationship Id="extra" Type="'+uri+'/worksheet" Target="worksheets/sheet1.xml"/>';
    edit(extra,rels,'</Relationships>',edge+'</Relationships>');
    assert.throws(()=>check(extra),/not bound/);
    const outbound = sample(strict,address);
    outbound['xl/plan/_rels/cells.xml.rels'] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+edge.replace('worksheets','../worksheets')+'</Relationships>');
    assert.throws(()=>check(outbound),/must not reference/);
  }
});
test('S-P01 actual fixtures preserve partial chains, expose AST diagnostics and rebuild',()=>{
  let files=0,partial=0;
  const expected = new Map([
    ['xlsx-62-soundings-standard-parts.xlsx', 0],
    ['xlsx-66-native-ledger-writeback.xlsx', 0],
    ['xlsx-67-soundings-extension-register.xlsx', 1],
    ['xlsx-70-harbor-external-data-cache.xlsx', 0],
    ['xlsx-73-harbor-analysis-and-model.xlsx', 1],
    ['xlsx-77-harbor-tabular-intake.xlsx', 0],
    ['xlsx-81-harbor-xml-maps.xlsx', 1],
    ['xlsx-87-harbor-linked-workbooks.xlsx', 0],
    ['xlsx-90-strict-calendar-lexicals.xlsx', 1],
    ['xlsx-90-transitional-calendar-lexicals.xlsx', 1],
    ['xlsx-94-offline-formulas.xlsx', 1],
    ['xlsx-101-harbor-linked-intake.xlsx', 1],
    ['xlsx-110-strict-element-catalog.xlsx', 1],
    ['arch07-X417-reversed-a7fdf9b94fab.xlsx', 0],
  ]);
  for (const path of readdirSync(fixtures).filter(p=>p.endsWith('.xlsx'))) {
    const bytes = readFileSync(join(fixtures,path));
    if (bytes[0]!==80 || !xml(unzipSync(bytes),types).includes('.calcChain+xml')) continue;
    const session = open(path,bytes,opts);
    const source = session.ast().workbook.calculationChain;
    const read = () => session.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics'}}).xlsx
      .items.filter(i=>i.code==='XLSX_CALC_CHAIN_INCOMPLETE');
    assert.deepEqual(Buffer.from(session.serialize()),bytes);
    assert.equal(read().length,source.omissions?.length??0);
    if (baseline.has(path)) { files++; if (read().length) partial++; }
    if (expected.has(path)) {
      assert.equal(read().length,expected.get(path),path);
      expected.delete(path);
    }
    const original = session.compile({mode:'full'}).bytes;
    const copy = open(path,original,opts);
    assert.deepEqual(copy.ast().workbook.calculationChain,source);
    copy.close();
    session.apply(rebuild);
    assert.deepEqual(read(),[]);
    const rebuilt = open(path,session.serialize(),opts);
    assert.equal(rebuilt.ast().workbook.calculationChain.omissions,undefined);
    rebuilt.close();
    session.close();
  }
  assert.deepEqual({files,partial},{files:13,partial:8});
  assert.deepEqual([...expected.keys()],[], 'missing calculation-chain fixtures');
});

test('C-073 reverse dependencies drive rebuild, imported order does not drive evaluation',()=>{
  for (const strict of [false,true]) {
    const parts = sample(strict,address,'<calcPr calcMode="manual" calcCompleted="0"/>');
    edit(parts,sheet,'1+1','B1+1');
    edit(parts,sheet,'>A1+1<','>C1+1<');
    edit(parts,sheet,'ref="C1">B1+1','ref="C1">1+1');
    const session = start(parts);
    const values = s => s.ast().worksheets.get('workbook:sheet:1').cells.map(c=>c.content.value);
    assert.deepEqual(values(session),[8,9,10,0]);
    session.apply(rebuild);
    roundtrip(session,strict,(model,saved)=>{
      assert.deepEqual(model.calculationChain.cells.map(c=>c.cell),['C1','B1','A1']);
      assert.deepEqual(saved[sheet],parts[sheet]);
    });
    session.apply(drop);
    session.apply({kind:'workbook.recalculate'});
    assert.deepEqual(values(session),[4,3,2,0]);
    const again = open('test.xlsx',session.serialize(),opts);
    assert.deepEqual(values(again),[4,3,2,0]);
    again.close();
    session.close();
  }
});

test('C-070 manual cache, pending formula, real error, sheet-local calculation and automatic resumption',()=>{
  const a = 'workbook:sheet:1', b = 'workbook:sheet:2';
  const set = (sheet,cell,value) => ({kind:'sheet.setCell',sheet,cell,value});
  const formula = (sheet,cell,text) => ({...set(sheet,cell,null),formula:{kind:'normal',text}});
  const read = (s,sheetId,cell) => s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
  const values = s => [[a,'B1'],[b,'A1'],[a,'C1'],[b,'B1']].map(([sheet,ref])=>read(s,sheet,ref).value);
  const s = blank('test.xlsx',opts);
  s.apply({kind:'workbook.addSheet',name:'Data'});
  for (const command of [set(a,'A1',2),formula(a,'B1','A1*3'),formula(b,'A1','Sheet1!B1+1'),formula(a,'C1','Data!A1*2'),formula(a,'D1','1/0')])
    s.apply(command);
  assert.deepEqual(values(s),[6,7,14,null]);
  s.apply({kind:'workbook.setCalculation',mode:'manual'});
  s.apply(set(a,'A1',4));
  s.apply(formula(b,'B1','A1*5'));
  const pending = copy => {
    assert.deepEqual(values(copy),[6,7,14,null]);
    assert.equal(read(copy,a,'B1').calculationIssue.state,'cached');
    assert.equal(read(copy,b,'B1').calculationIssue.state,'pending');
    assert.equal(read(copy,a,'D1').valueKind,'error');
    assert.equal(read(copy,a,'D1').value,'#DIV/0!');
  };
  pending(s);
  const saved = open('manual.xlsx',s.serialize(),opts);
  pending(saved);
  saved.close();
  s.apply({kind:'sheet.recalculate',sheetId:b});
  assert.deepEqual(values(s),[6,13,14,65]);
  assert.equal(read(s,b,'A1').calculationIssue,undefined);
  assert.equal(read(s,a,'B1').calculationIssue.code,'MANUAL');
  assert.equal(s.ast().workbook.calculation.calculationCompleted,false);
  const partial = open('partial.xlsx',s.serialize(),opts);
  assert.deepEqual(values(partial),[6,13,14,65]);
  assert.equal(partial.ast().workbook.calculation.calculationCompleted,false);
  partial.close();
  s.apply(set(a,'A1',5));
  assert.equal(read(s,b,'A1').calculationIssue.code,'MANUAL');
  s.apply({kind:'workbook.recalculate'});
  assert.deepEqual(values(s),[15,16,32,80]);
  assert.equal(read(s,b,'B1').calculationIssue,undefined);
  const done = open('complete.xlsx',s.serialize(),opts);
  assert.equal(done.ast().workbook.calculation.calculationCompleted,true);
  assert.deepEqual(values(done),[15,16,32,80]);
  done.close();
  s.apply(set(a,'A1',6));
  s.apply({kind:'workbook.setCalculation',mode:'auto'});
  assert.deepEqual(values(s),[18,19,38,95]);
  s.apply(set(a,'A1',7));
  assert.deepEqual(values(s),[21,22,44,110]);
  s.close();
});
