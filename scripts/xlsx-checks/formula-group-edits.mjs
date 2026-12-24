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
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank, xlsxSchemaCheck } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
import {after,test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {spawnSync} from 'node:child_process';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {formulaGroupFixture,formulaGroupSheet as ledger,sharedExpression,sharedResults,arrayExpression,arrayResults} from '../check-xlsx-formula-groups.mjs';
import {whatIfFixture,one,two} from '../check-xlsx-what-if.mjs';

const runFiles=xlsxSchemaCheck('formula-group-edits', { iso: true });
const {inspectOoxmlRelationshipGraph}=await installed('document/dist/opc/ooxml/relationships.js');
const fixtures=runFiles.fixtures;
const evidence={sources:{},rounds:[],expanded:[],rejections:[],schema:[]};
after(()=>{writeFileSync(runFiles.reportFile,JSON.stringify(evidence,null,2)+'\n')});
const first='workbook:sheet:1',page='xl/worksheets/sheet1.xml',report='xl/worksheets/sheet2.xml';
const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const strict='http://purl.oclc.org/ooxml/spreadsheetml/main';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const source=name=>{
  const bytes=readFileSync(join(fixtures,name));
  evidence.sources[name]=sha(bytes);
  return bytes;
};
const seed=source(formulaGroupFixture),whatIf=source(whatIfFixture);
const doc=bytes=>open('groups.xlsx',bytes,{preview:false});
const zip=parts=>Buffer.from(zipSync(parts));
const text=(parts,name)=>strFromU8(parts[name]);
const model=(book,id=ledger)=>book.ast().worksheets.get(id);
const at=(book,address,id)=>model(book,id).cells.find(cell=>cell.reference===address);
const val=(book,address,id)=>at(book,address,id)?.content?.value;
const command=(book,kind,fields,id=ledger)=>book.apply({kind:'sheet.'+kind,...(kind==='setCell'||kind==='setRange'?{sheet:id}:{sheetId:id}),...fields});
const set=(book,cell,value,id)=>command(book,'setCell',{cell,value},id);
const typed=(book,cell,value,id)=>command(book,'setTypedCell',{cell,content:{kind:'number',value}},id);
const formula=(book,cell,text,id)=>command(book,'setTypedCell',{cell,content:{kind:'blank'},formula:{kind:'normal',text}},id);
const change=(book,groupKind,master,range,expression,id)=>command(book,'editFormulaGroup',{groupKind,master,range,expression},id);
const read=(book,cell,id=ledger)=>book.readWorkbookView({view:'formula-group',sheet:id,cell});
const query=(book,sheetId,range)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'range',sheetId,range}}).xlsx.items;
const values=(book,want,id)=>{for(const [cell,expected] of Object.entries(want))assert.equal(val(book,cell,id),expected,cell)};
function round(book,label,verify) {
  for(const mode of ['incremental','full']) {
    const {bytes,report}=book.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const parts=unzipSync(bytes);
    assert.deepEqual(inspectOoxmlRelationshipGraph(new Map(Object.entries(parts))).issues,[]);
    const copy=doc(bytes);
    try {
      assert.deepEqual(copy.ast().parseDiagnostics,[]);
      verify(copy,parts);
      evidence.rounds.push({label,mode});
    } finally {copy.close()}
  }
}
function reject(book,label,action,pattern) {
  const rev=book.state().revision,prior=book.ast();
  assert.throws(action,pattern);
  assert.equal(book.state().revision,rev);
  assert.equal(book.ast(),prior);
  evidence.rejections.push(label);
}
const empty=blank('empty.xlsx'),template=unzipSync(empty.serialize());
empty.close();
function authored(ns,body) {
  const entries=Object.fromEntries(Object.entries(template).map(([path,bytes])=>[path,
    ns===strict?strToU8(strFromU8(bytes).replaceAll(sml,strict)
      .replaceAll(office,'http://purl.oclc.org/ooxml/officeDocument/relationships')):bytes]));
  entries[page]=strToU8('<worksheet xmlns="'+ns+'"><sheetData>'+body+'</sheetData></worksheet>');
  return doc(zip(entries));
}

for (const [name,perform] of [
  ['setCell',book=>set(book,'D3',7)],
  ['setTypedCell',book=>typed(book,'D3',7)],
  ['setRange',book=>command(book,'setRange',{startCell:'D3',values:[[7,9]]})],
  ['replace-with-formula',book=>formula(book,'D3','1+6')],
  ['clear',book=>set(book,'D3',null)],
])test('C-065 replace shared master through '+name+' and keep independent formulas live',()=>{
  const book=doc(seed);
  const result=perform(book);
  assert.ok(result.changedNodeIds.some(id=>id.endsWith(':E5')));
  const expected={D4:'A4+10',E4:'B4+10',D5:'A5+10',E5:'B5+10'};
  if(name!=='setRange')expected.E3='B3+10';
  const verify=current=>{
    assert.equal(val(current,'D3'),name==='clear'?undefined:7);
    if(name==='setRange')assert.equal(val(current,'E3'),9);
    for(const [ref,text] of Object.entries(expected)) {
      assert.equal(at(current,ref).formula.kind,'normal');
      assert.equal(at(current,ref).formula.text,text);
      assert.equal(at(current,ref).formula.sharedIndex,undefined);
    }
  };
  verify(book);
  assert.ok(book.undo());assert.equal(read(book,'E5').master,'D3');
  assert.ok(book.redo());verify(book);
  set(book,'B5',40);
  assert.equal(val(book,'E5'),50);
  round(book,name,(copy,parts)=>{
    verify(copy);assert.equal(val(copy,'E5'),50);
    assert.doesNotMatch(text(parts,report),/t="shared"/u);
  });
  evidence.expanded.push({name,expected});
  book.close();
});

test('C-065 overriding one interior member keeps earlier and later si=4 followers and an adjacent formula',()=>{
  const book=doc(seed);
  formula(book,'E4','A4*20');
  formula(book,'F4','E4+D4');
  change(book,'shared','D3','D3:E5',sharedExpression);
  round(book,'override',(copy,parts)=>{
    values(copy,{...sharedResults,E4:100,F4:121});
    assert.equal(at(copy,'E4').formula.kind,'normal');
    assert.equal(at(copy,'E4').formula.text,'A4*20');
    for(const ref of ['E3','D4','D5','E5']) {
      assert.equal(read(copy,ref).master,'D3');
      assert.equal(at(copy,ref).formula.sharedIndex,4);
    }
    assert.equal(text(parts,report).match(/t="shared"/gu).length,5);
  });
  book.close();
});

test('C-065 shared range extension, collision rollback and reduction preserve translated mixed references',()=>{
  const book=doc(seed);
  change(book,'shared','D3','D3:E5',sharedExpression);
  set(book,'F5',400);
  reject(book,'shared collision',()=>change(book,'shared','D3','D3:F5',sharedExpression),/覆盖/u);
  reject(book,'missing shared master',()=>change(book,'shared','D3','E3:F5',sharedExpression),/主单元格/u);
  set(book,'F5',null);
  change(book,'shared','D3','D3:F5',sharedExpression);
  round(book,'grow-shared',copy=>{
    values(copy,sharedResults);assert.equal(read(copy,'F5').range,'D3:F5');
    assert.equal(at(copy,'F5').formula.sharedIndex,4);
  });
  change(book,'shared','D3','D3:D4','A3+2');
  round(book,'shrink-shared',(copy,parts)=>{
    values(copy,{D3:5,D4:7,E5:38});
    assert.equal(read(copy,'D4').range,'D3:D4');
    assert.equal(at(copy,'E5').formula.text,'$A5*$B$2+E$2');
    assert.equal(at(copy,'F4').formula.text,'$A4*$B$2+F$2');
    assert.equal(text(parts,report).match(/t="shared"/gu).length,2);
  });
  book.close();
});

for(const method of ['setTypedCell','setCell'])test('S-41 author a shared rectangle through '+method+' with all six caches and a dependent',()=>{
  const book=blank('shared.xlsx');
  const put=(cell,expression)=>command(book,method,{cell,...(method==='setCell'?{value:null}:{content:{kind:'blank'}}),formula:expression},first);
  command(book,'setRange',{startCell:'A1',values:[[2,3],[4,5],[6,7]]},first);
  formula(book,'K1','SUM(D1:E3)',first);
  const spec={kind:'shared',range:'D1:E3',sharedIndex:0,text:'A1+2'};
  const result=put('D1',spec);
  assert.ok(result.changedNodeIds.some(id=>id.endsWith(':E3')));
  const expected={D1:4,E1:5,D2:6,E2:7,D3:8,E3:9,K1:39};
  values(book,expected,first);
  reject(book,'duplicate si '+method,()=>put('G1',{...spec,range:'G1:G2'}),/si/u);
  reject(book,'existing contents '+method,()=>put('J1',{...spec,sharedIndex:1,range:'J1:K1'}),/覆盖/u);
  round(book,method+'-shared',(copy,parts)=>{
    values(copy,expected,first);
    assert.deepEqual(query(copy,first,'D1:E3').map(item=>item.value),[4,5,6,7,8,9]);
    assert.equal(text(parts,page).match(/t="shared"/gu).length,6);
  });
  book.close();
});

test('C-065 partial writes fail before edits, array resize preserves neighbor and removes old follower caches',()=>{
  const book=doc(seed);
  for (const ref of ['H3','I4'])reject(book,'partial array '+ref,()=>typed(book,ref,33),/传统数组/u);
  reject(book,'partial rectangle',()=>command(book,'setRange',{startCell:'G4',values:[[1,2,3]]}),/传统数组/u);
  reject(book,'array collision',()=>change(book,'array','H3','H3:I6',arrayExpression),/覆盖/u);
  reject(book,'array move',()=>change(book,'array','H3','I3:J4',arrayExpression),/左上角/u);
  change(book,'array','H3','H3:I5',arrayExpression);
  formula(book,'J5','I5+H5');
  round(book,'expand-array',copy=>{
    values(copy,{...arrayResults,I6:911,J5:11});
    assert.equal(at(copy,'I5').formulaMembership.masterCell,'H3');
    assert.equal(read(copy,'I5').range,'H3:I5');
  });
  change(book,'array','H3','H3:I4','TRANSPOSE(A8:B9)');
  round(book,'shrink-array',copy=>{
    values(copy,{H5:undefined,I5:undefined,I6:911,J5:0});
    assert.equal(at(copy,'I4').formulaMembership.range,'H3:I4');
  });
  command(book,'setRange',{startCell:'H3',values:[[11,12],[13,14]]});
  round(book,'replace-array',copy=>{
    values(copy,{H3:11,I3:12,H4:13,I4:14,I6:911});
    assert.equal(at(copy,'I4').formulaMembership,undefined);
    assert.equal(at(copy,'H3').formula,undefined);
  });
  book.close();
});

test('S-41 single and dual variable data tables retain each source, recalculated members and ownership',()=>{
  const book=doc(whatIf);
  for(const spec of [one,two])command(book,'createWhatIfTable',spec);
  for(const ref of ['F6','F8','I6','K8'])reject(book,'partial data table '+ref,()=>set(book,ref,42),/模拟运算表/u);
  set(book,'C3',5);
  round(book,'data-tables',(copy,parts)=>{
    const top=at(copy,'F6').formula,next=at(copy,'I6').formula;
    assert.deepEqual([top.kind,top.range.reference,top.inputCell1,top.rowInput,top.twoDimensional],['dataTable','F6:F8','B3',false,false]);
    assert.deepEqual([next.range.reference,next.inputCell1,next.inputCell2,next.twoDimensional],['I6:K8','C3','B3',true]);
    assert.equal(at(copy,'K8').formulaMembership.masterCell,'I6');
    values(copy,{F6:52,F8:177,I6:22,K8:177});
    assert.equal(text(parts,report).match(/t="dataTable"/gu).length,2);
  });
  book.close();
});

const body=(attrs,formula='1+2',result='3',cell='A1')=>'<c r="'+cell+'"><f '+attrs+'>'+formula+'</f><v>'+result+'</v></c>';
const sheetXml=(ns,cells)=>'<worksheet xmlns="'+ns+'"><sheetData><row r="1">'+cells+'</row></sheetData></worksheet>';
for(const ns of [sml,strict]) {
  const family=ns===strict?'Strict':'Transitional',schema=ns===strict?'schema1':'schema4';
  test('S-41 '+family+' zero, signed and largest si, ignored follower text, inactive attributes and xml:space',()=>{
    const xml='<row r="1">'+body('t="normal" xml:space="preserve" ca=" 1 " bx="false"','  1+2  ')+
      body('t="shared" ref="B1:C1" si=" +4294967295 " xml:space="default"','A1*2','6','B1')+
      body('t="shared" si="4294967295"','0+999','12','C1')+
      body('t="array" ref="D1" aca="true"','5+10','15','D1')+
      body('t="dataTable" ref="F1" dt2D="1" dtr="true" del1="1" del2="true"','','0','F1')+
      body('t="dataTable" ref="G1" dtr="1" r1="XFD1048576"','','0','G1')+
      body('t="shared" ref="H1:I1" si="-0"','1+2','3','H1')+body('t="shared" si="0"','','3','I1')+'</row>';
    const book=authored(ns,xml);
    assert.deepEqual(book.ast().parseDiagnostics,[]);
    assert.equal(book.ast().workbook.conformance,family.toLowerCase());
    const check=current=>{
      const f=ref=>at(current,ref,first).formula;
      assert.equal(f('A1').text,'  1+2  ');
      assert.deepEqual([f('A1').preserveSpace,f('A1').calculateCell,f('A1').assignsValueToName],[true,true,false]);
      assert.equal(f('B1').sharedIndex,4294967295);
      assert.equal(f('C1').masterCell,'B1');
      assert.equal(f('D1').alwaysCalculateArray,true);
      assert.deepEqual([f('F1').twoDimensional,f('F1').rowInput,f('F1').inactiveAttributes.rowInput,
        f('F1').input1Deleted,f('F1').input2Deleted],[true,false,true,true,true]);
      assert.deepEqual([f('G1').rowInput,f('G1').inputCell1],[true,'XFD1048576']);
      assert.equal(f('H1').sharedIndex,0);
      assert.equal(f('I1').masterCell,'H1');
    };
    check(book);
    change(book,'shared','B1','B1:C1','A1*3',first);
    round(book,family+'-whitespace',(copy,parts)=>{
      check(copy);
      values(copy,{A1:3,B1:9,C1:27},first);
      const saved=text(parts,page);
      assert.match(saved,/<f [^>]*xml:space="preserve"[^>]*>  1\+2  <\/f>/u);
      assert.match(saved,/<f [^>]*xml:space="default"[^>]*>A1\*3<\/f>/u);
      assert.match(saved,/<f t="array" ref="D1" aca="true">5\+10<\/f>/u);
      assert.ok(saved.includes('0+999'));
    });
    book.close();
  });

  test('S-41 '+family+' semantic invalid groups leave the worksheet opaque with a diagnostic',()=>{
    const cases=[
      ['invalid-t','t="SHARED"',/formula type/u],['invalid-boolean','aca="yes"',/boolean/u],
      ['invalid-bx','bx="2"',/boolean/u],['overflow','si="4294967296"',/range/u],
      ['negative','si="-1"',/unsigned/u],['invalid-space','xml:space="trim"',/xml:space/u],
      ['missing-si','t="shared" ref="A1:B1"',/si/u],['orphan','t="shared" si="1"',/missing/u],
      ['wrong-ref','t="shared" si="5" ref="B1:B3"',/outside/u],['missing-array-ref','t="array"',/ref/u],
      ['bad-range','t="array" ref="A1:XFE1"',/outside/u],['reversed','t="array" ref="B1:A1"',/reversed/u],
      ['missing-table-ref','t="dataTable" r1="C1"',/ref/u],['missing-input1','t="dataTable" ref="A1"',/r1/u],
      ['missing-input2','t="dataTable" ref="A1" dt2D="1" r1="B1"',/r2/u],
      ['input2-on-1d','t="dataTable" ref="A1" r1="B1" r2="C1"',/r2/u],
      ['beyond-row','t="dataTable" ref="A1" r1="XFD1048577"',/outside/u],
      ['input-range','t="dataTable" ref="A1" r1="B1:C1"',/cell reference/u],
      ['empty-normal','','empty',''],['empty-master','t="shared" ref="A1:B1" si="1"','empty',''],
    ];
    const malformed=cases.map(([label,attrs,issue,expression])=>[label,body(attrs,expression),issue]);
    const master=body('t="shared" si="1" ref="A1:B1"');
    malformed.push(
      ['duplicate-si',master+body('t="shared" si="1" ref="C1:D1"','A1+2','5','C1'),/Duplicate/u],
      ['outside',master+body('t="shared" si="1"','','3','C1'),/outside/u],
      ['overlap',master+body('t="array" ref="B1:C1"','B3','0','B1'),/Overlapping/u],
      ['dependent-f',body('t="array" ref="A1:B1"')+body('','C1*2','1','B1'),/dependent/u],
      ['source-not-corner',body('t="array" ref="A1:B1"','1+2','3','B1'),/top-left/u],
      ['nontext',body('','<f/>'),/text only/u],
    );
    for (const [label,cells,pattern] of malformed) {
      const book=authored(ns,'<row r="1">'+cells+'</row>');
      const issues=book.ast().parseDiagnostics;
      assert.ok(model(book,first).opaqueSource,label);
      assert.match(issues.map(entry=>entry.message).join(' '),new RegExp(pattern),label);
      evidence.rejections.push(family+' '+label);
      book.close();
    }
  });

  if(runFiles.schema && runFiles.iso)
    test('S-41 '+family+' CT_CellFormula defaults, ST_CellFormulaType enumeration, ST_CellRef, ST_Ref and XML context',()=>{
      const attributes=['aca','dt2D','dtr','del1','del2','ca','bx'];
      const cases=[
        ['omitted','',true],...['normal','shared','array','dataTable'].map(v=>[v,'t="'+v+'"',true]),
        ['unknown','t="Shared"',false],['si-min','si="0"',true],['si-max','si="4294967295"',true],
        ['si-over','si="4294967296"',false],['si-negative','si="-1"',false],['si-whitespace','si=" +4 "',true],
        ['range','ref="A1:XFD1048576"',true],['inputs','r1="A1" r2="XFD1048576"',true],
        ['semantic-only','r1="XFE1" ref="A1:XFE1"',true],
        ['space-preserve','xml:space="preserve"',false,true],['space-default','xml:space="default"',false,true],
        ['space-invalid','xml:space="trim"',false,false],['foreign-attribute','foreign="1"',false],
        ...attributes.flatMap(key=>['1','0','true','false','yes'].map(value=>[key+'='+value,key+'="'+value+'"',value!=='yes'])),
      ].map(([label,attrs,ecma,iso=ecma])=>[label,sheetXml(ns,body(attrs)),ecma,iso]);
      const code=String.raw`
import sys,xmlschema,json,hashlib,pathlib
ecma,new=[pathlib.Path(path) for path in sys.argv[1:]]
suite=json.load(sys.stdin)
f=ecma/'sml.xsd'
path=new/'sml.xsd'
def digest(p):return hashlib.sha256(p.read_bytes()).hexdigest()
hash_before=digest(path)
def load(path):return xmlschema.XMLSchema10(path,validation='lax',allow='local',use_fallback=False)
old=load(f)
raw=load(path)
errors=[e.message for e in raw.all_errors]
assert not old.all_errors and len(errors)==7 and sum('xml:space' in e for e in errors)==5,errors
# Supply only the missing XML namespace import in memory. Leave all
# schema type declarations and both invalid non-formula defaults as-is.
link=(ecma.parent/'xml.xsd').as_uri()
source=path.read_text().replace('<xsd:import','<xsd:import namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="'+link+'"/><xsd:import',1)
ctx=xmlschema.XMLSchema10(source,validation='lax',allow='local',use_fallback=False,base_url=str(new))
remaining=[e.message for e in ctx.all_errors]
assert len(remaining)==2 and all(sum('default value '+repr(v) in e for e in remaining)==1 for v in ('true','false')),remaining
assert digest(path)==hash_before
for i,schema in enumerate([old,ctx]):
    attrs=schema.types['CT_CellFormula'].attributes
    assert attrs['t'].default=='normal'
    for flag in ['aca','dt2D','dtr','del1','del2','ca','bx']:assert attrs[flag].default=='false'
    assert attrs['ref'].type.local_name=='ST_Ref'
    assert attrs['r1'].type.local_name==attrs['r2'].type.local_name=='ST_CellRef'
    assert set(schema.types['ST_CellFormulaType'].enumeration)=={'normal','shared','array','dataTable'}
    for label,xml,a,b in suite:
        issues=list(schema.iter_errors(xml,use_defaults=False))
        assert (not issues)==[a,b][i],(i,label,issues)
print(json.dumps(dict(ecma=digest(f),iso=hash_before,xml=digest(ecma.parent/'xml.xsd'),isoErrors=len(errors),contextErrors=len(remaining),cases=len(suite))))
`;
      const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,
        join(runFiles.schema,schema),join(runFiles.iso,schema)],
      {input:JSON.stringify(cases),encoding:'utf8'});
      assert.equal(result.status,0,result.stderr);
      evidence.schema.push({family,...JSON.parse(result.stdout)});
    });
}

test('C-065 array ownership survives missing physical followers and partial writes roll back the entire batch',()=>{
  const book=authored(sml,'<row r="1">'+body('t="array" ref="A1:B2"','TRANSPOSE(D1:E2)')+'</row>');
  assert.equal(at(book,'B2',first),undefined);
  assert.equal(read(book,'B2',first).master,'A1');
  reject(book,'sparse batch',()=>book.apply({kind:'document.batch',commands:[
    {kind:'sheet.setCell',sheet:first,cell:'G9',value:44},{kind:'sheet.setCell',sheet:first,cell:'B2',value:33},
  ]}),/传统数组/u);
  assert.equal(at(book,'G9',first),undefined);
  book.close();
});

test('C-065 authoring a group cannot overwrite locked, merged or populated output members',()=>{
  const book=blank('protected.xlsx');
  const add=kind=>command(book,'setTypedCell',{cell:'A1',content:{kind:'blank'},
    formula:{kind,range:'A1:B1',text:'D1+1',...(kind==='shared'?{sharedIndex:3}:{})}},first);
  set(book,'B1',98,first);
  reject(book,'array over existing data',()=>add('array'),/覆盖/u);
  assert.equal(val(book,'B1',first),98);
  set(book,'B1',null,first);
  command(book,'mergeCells',{range:'A1:B1'},first);
  reject(book,'shared merged destination',()=>add('shared'),/覆盖/u);
  command(book,'unmergeCells',{range:'A1:B1'},first);
  command(book,'setRangeStyle',{range:'A1',style:{protection:{locked:false}}},first);
  command(book,'setProtection',{protection:{sheet:true}},first);
  for (const kind of ['shared','array']) reject(book,kind+' locked follower',()=>add(kind),/保护/u);
  book.close();
});

test('C-065 replacing the master by an SST string or a lowercase target preserves translated followers',()=>{
  const book=doc(seed);
  command(book,'setSharedString',{cell:'D3',item:{kind:'plain',text:'Manual'}});
  assert.equal(at(book,'D3').content.kind,'sharedString');
  round(book,'sst',copy=>assert.equal(at(copy,'D4').formula.text,'A4+10'));
  book.close();
  const second=doc(seed);
  typed(second,'d3',7);
  round(second,'lowercase',copy=>assert.equal(at(copy,'D4').formula.text,'A4+10'));
  second.close();
});
