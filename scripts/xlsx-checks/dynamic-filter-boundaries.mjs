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
import { xlsxSchemaCheck } from '../xlsx-session.mjs';
// CT_DynamicFilter, ECMA-376-1 §18.3.2.5 and ECMA-376-4 §15.4.2.1.
// A passing suite does not decide the conflicting Strict average-filter text.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {spawnSync} from 'node:child_process';
import {unzipSync,strFromU8,zipSync,strToU8} from 'fflate';
import {blank,open,range,sheet as sheetId,sha} from '../xlsx-function-roundtrip.mjs';

const runFiles=xlsxSchemaCheck('dynamic-filter-boundaries', { iso: true });
const fixtures=runFiles.fixtures;
const file='dynamic.xlsx',options={preview:false},reference='A1:A5',page='xl/worksheets/sheet1.xml';
const output={originals:[],rounds:[],rejected:[],imported:[],schemas:[],warnings:[]};
const xml=[];
const ws=(s,id=sheetId)=>s.ast().worksheets.get(id);
const hidden=s=>ws(s).rows.filter(r=>r.hidden).map(r=>r.index);
const filter=(s,table)=>table?ws(s).tables[0].filter:ws(s).autoFilter;
const criterion=(s,table)=>filter(s,table).columns[0].criteria;
const choose=(s,criteria,table=false)=>s.apply({kind:'sheet.setAutoFilterColumn',sheetId,reference,columnId:0,
  ...(table&&{tableId:ws(s).tables[0].id}),criteria});
const replace=(s,criteria)=>s.apply({kind:'sheet.setAutoFilter',sheetId,filter:{reference,
  columns:[{columnId:0,criteria:{kind:'dynamic',...criteria}}]}});
const iso=day=>'2026-12-'+day+'T00:00:00';
const modes=['incremental','full'];
const families=['strict','transitional'];
function keep(bytes,path,family,key){
  const part=unzipSync(bytes)[path];
  const text=strFromU8(part);
  const rules=text.match(/<(?:\w+:)?dynamicFilter\b[^>]*>/gu);
  assert.ok(rules?.length,key);
  if(family==='strict')for(const rule of rules)assert.doesNotMatch(rule,/\bmaxVal=/u,key);
  xml.push({family,key,text});
  return {key,path,rules,sha256:sha(bytes),partSha256:sha(part)};
}
function round(s,key,expected,criteria,table=false){
  const family=s.ast().workbook.conformance;
  const dateSystem=s.ast().workbook.properties.dateSystem;
  const path=table?ws(s).tables[0].partPath:page;
  const verify=t=>{
    assert.deepEqual(hidden(t),expected,key);
    assert.deepEqual(criterion(t,table),{kind:'dynamic',...criteria},key);
    assert.equal(t.ast().workbook.conformance,family);
  };
  verify(s);
  const outputs=modes.map(mode=>{
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const t=open(file,bytes,options);
    try{verify(t)}finally{t.close()}
    return {mode,...keep(bytes,path,family,key)};
  });
  output.rounds.push({key,family,dateSystem,expected,criteria,outputs});
}
function init(family,system,table){
  const s=blank(file,options);
  if(system==='1904')s.apply({kind:'workbook.setProperties',dateSystem:system});
  if(family==='strict')s.apply({kind:'document.setConformance',conformance:family});
  const day=system==='1904'?44910:46372;
  s.apply(range('A1',[['Day'],[day-1],[day],[day+0.75],[day+1]]));
  if(table)s.apply({kind:'sheet.manageStructuredTable',sheetId,action:'create',name:'Dated',range:reference,header:true});
  return {s,day};
}
for(const family of families)for(const system of ['1900','1904']){
  const strict=family==='strict';
  test(family+' '+system+' ISO precedence and whole filter replacement',()=>{
    const {s,day}=init(family,system,false);
    try{
      const current={type:'today',valueIso:iso(16),maximumValueIso:iso(17)};
      // Both serial values point to the wrong day.
      const mixed={...current,value:day-1,maximumValue:day};
      replace(s,mixed);
      round(s,'both ISO endpoints override serials',[2,5],strict?current:mixed);
      const lower={type:'today',value:day-1,valueIso:iso(16),maximumValue:day+1};
      replace(s,lower);
      round(s,'ISO lower endpoint only',[2,5],strict?current:lower);
      const upper={type:'today',value:day,maximumValue:day+0.25,maximumValueIso:iso(17)};
      replace(s,upper);
      round(s,'ISO upper endpoint only',[2,5],strict?current:upper);
      const zoned={type:'today',valueIso:'2026-12-16T08:00:00+08:00',maximumValueIso:'2026-12-16T24:00:00Z'};
      replace(s,zoned);
      round(s,'explicit offset and end-of-day',[2,5],zoned);
      const serial={type:'today',value:day,maximumValue:day+0.75};
      replace(s,serial);
      round(s,'exclusive fractional upper endpoint',[2,4,5],strict?{...current,maximumValueIso:'2026-12-16T18:00:00'}:serial);
      s.undo();assert.deepEqual(hidden(s),[2,5]);s.redo();assert.deepEqual(hidden(s),[2,4,5]);
      for(const invalid of [
        {type:'today',value:day,maximumValue:day},{type:'today',value:day+1,maximumValue:day},
        {type:'M1',value:day},{type:'aboveAverage',valueIso:iso(16)},{type:'belowAverage',value:day,maximumValue:day+1},
        {...current,valueIso:'2025-02-29T00:00:00'},{...current,valueIso:'2026-12-16T00:00:00+14:01'},
      ]){
        const ast=s.ast(),state=s.state();
        assert.throws(()=>replace(s,invalid));
        assert.equal(s.ast(),ast);
        assert.deepEqual(s.state(),state);
        output.rejected.push({family,system,invalid});
      }
    }finally{s.close()}
  });
  for(const table of [false,true])test(family+' '+system+' '+(table?'table':'worksheet')+' create, refresh and average',()=>{
    const {s,day}=init(family,system,table);
    try{
      const date=(n,d)=>strict?{type:'today',valueIso:iso(n),maximumValueIso:iso(n+1)}
        :{type:'today',value:d,maximumValue:d+1};
      choose(s,{kind:'dynamic',type:'today',asOf:'2026-12-16'},table);
      round(s,'new relative condition',[2,5],date(16,day),table);
      choose(s,{kind:'reapply',asOf:'2026-12-17'},table);
      round(s,'refresh thresholds',[2,3,4],date(17,day+1),table);
      for(const [type,hidden] of [['aboveAverage',[2,3]],['belowAverage',[4,5]]]){
        choose(s,{kind:'dynamic',type},table);
        round(s,type,hidden,{type,value:day+0.1875},table);
      }
    }finally{s.close()}
  });
}

test('CT_DynamicFilter threshold diagnostics use the worksheet and structured-table AST',()=>{
  const inspect=s=>s.inspectPackage({view:'workbook-package',section:'compatibility-lexicals'}).rows
    .filter(item=>item.kind==='dynamic-filter');
  for(const family of families)for(const table of [false,true]){
    const {s,day}=init(family,'1900',table);
    try {
      const part=table?ws(s).tables[0].partPath:page;
      for(const type of ['aboveAverage','belowAverage','today']){
        choose(s,{kind:'dynamic',type,asOf:'2026-12-16'},table);
        const bytes=s.serialize();
        const reopened=open(file,bytes,options);
        try{
          const [record,...extra]=inspect(reopened);
          assert.equal(extra.length,0);
          assert.equal(record.part,part);
          const details=Object.fromEntries(record.details.map(({key,value})=>[key,value]));
          assert.equal(details.type,type);
          if(type!=='today'){
            assert.equal(details.val,String(day+0.1875));
            for(const key of ['maxVal','maxValIso','valIso'])assert.ok(!Object.hasOwn(details,key));
          }
          if(type!=='today'&&family==='strict')assert.match(details.warning,/Strict .*val and valIso/);
          else assert.ok(!Object.hasOwn(details,'warning'));
          output.warnings.push({family,part,details,saved:sha(bytes)});
          if(type==='aboveAverage'){
            const parts=unzipSync(bytes);
            const xml=strFromU8(parts[part]).replace('val="'+details.val+'"','valIso="'+iso(16)+'"');
            const ambiguous=zipSync({...parts,[part]:strToU8(xml)});
            const t=open(file,ambiguous,options);
            try{
              const check=inspect(t)[0];
              assert.match(check.details.find(d=>d.key==='warning').value,/Preserve the source/);
              assert.equal(sha(t.serialize()),sha(ambiguous));
              output.warnings.push({family,part,ambiguous:sha(ambiguous),retained:check.details});
            }finally{t.close()}
          }
        }finally{reopened.close()}
      }
    }finally{s.close()}
  }
});

for(const [name,index,type] of [
  ['xlsx-89-priority-sorting-and-filters.xlsx',2,'lastMonth'],
  ['xlsx-90-strict-calendar-lexicals.xlsx',1,'today'],
  ['xlsx-90-transitional-calendar-lexicals.xlsx',1,'today'],
  ['xlsx-110-strict-element-catalog.xlsx',1,'today'],
])test('read, refresh, preserve other filters and reopen '+name,()=>{
  const path=join(fixtures,name),bytes=readFileSync(path),s=open(name,bytes,options);
  const id='workbook:sheet:'+index;
  try{
    const family=s.ast().workbook.conformance;
    const source=ws(s,id),before=source.autoFilter;
    const column=before.columns.find(c=>c.criteria?.kind==='dynamic');
    const other=filter=>filter.columns.filter(c=>c.columnId!==column.columnId&&c.criteria?.kind!=='top10');
    const current=t=>ws(t,id).autoFilter.columns.find(c=>c.columnId===column.columnId).criteria;
    assert.equal(column.criteria.type,type);
    assert.deepEqual(Buffer.from(s.serialize()),bytes);
    const original=keep(bytes,source.partPath,family,name);
    s.apply({kind:'sheet.setAutoFilterColumn',sheetId:id,reference:before.reference,columnId:column.columnId,
      criteria:{kind:'reapply',asOf:'2026-12-16'}});
    const refreshed=current(s);
    assert.notDeepEqual(refreshed,column.criteria);
    assert.equal(refreshed.type,type);
    if(family==='strict')assert.deepEqual([refreshed.valueIso,refreshed.maximumValueIso],[iso(16),iso(17)]);
    else assert.deepEqual([refreshed.value,refreshed.maximumValue],type==='today'?[46372,46373]:[46327,46357]);
    const outputs=modes.map(mode=>{
      const saved=s.compile({mode});
      if(mode==='incremental')assert.deepEqual(saved.report.unplanned,[]);
      const t=open(name,saved.bytes,options);
      try{
        assert.deepEqual(current(t),refreshed);
        assert.deepEqual(other(ws(t,id).autoFilter),other(before));
        return {mode,...keep(saved.bytes,source.partPath,family,name+' refreshed')};
      }finally{t.close()}
    });
    assert.equal(sha(readFileSync(path)),original.sha256);
    output.originals.push({name,id,family,original,before:column.criteria,refreshed,outputs});
  }finally{s.close()}
});

test('strict conversion refuses backwards intervals, roundtrips ISO precedence',()=>{
  const {s,day}=init('transitional','1900',false);
  try{
    const rule={type:'today',value:day-1,maximumValue:day,valueIso:iso(16),maximumValueIso:iso(17)};
    replace(s,rule);
    const z=unzipSync(s.serialize());
    const convert=t=>t.apply({kind:'document.setConformance',conformance:'strict'});
    for(const [label,replacement] of [['equal',iso(16)],['descending',iso(15)]]){
      const bytes=zipSync({...z,[page]:strToU8(strFromU8(z[page]).replace(iso(17),replacement))});
      const t=open(file,bytes,options);
      try{
        const ast=t.ast();
        assert.throws(()=>convert(t),/dynamicFilter.*increasing/u);
        assert.equal(t.ast(),ast);
        assert.equal(sha(t.serialize()),sha(bytes));
        output.imported.push(label);
      }finally{t.close()}
    }
    convert(s);
    round(s,'convert mixed dates',[2,5],{type:'today',valueIso:iso(16),maximumValueIso:iso(17)});
  }finally{s.close()}
});

const independent=String.raw`
from lxml import etree as E
from pathlib import Path
from copy import deepcopy
import json,sys,hashlib,xmlschema
rows=json.load(sys.stdin)
out=[]
for family,folder in [('strict','schema1'),('transitional','schema4')]:
    old,new=[Path(p)/folder/'sml.xsd' for p in sys.argv[1:3]]
    parser=E.XMLParser(resolve_entities=False,no_network=True)
    schema=E.XMLSchema(E.parse(str(old),parser))
    edition=xmlschema.XMLSchema10(str(new),validation='lax',use_fallback=False,allow='local')
    messages=[e.message for e in edition.all_errors]
    assert len(messages)==7 and sum('xml:space' in d for d in messages)==5,messages
    assert all(sum('default value '+repr(v) in d for d in messages)==1 for v in ('true','false'))
    ns=E.parse(str(old),parser).getroot().get('targetNamespace')
    digest=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
    checked={'family':family,'baseline':digest(old),'edition':digest(new),'diagnostics':messages,
             'parts':0,'partErrors':[],'valid':0,'invalid':0,'syntax':[]}
    def compare(elem,expected,key):
        one=schema.validate(elem)
        two=next(edition.iter_errors(E.tostring(elem),use_defaults=False),None)
        assert one==expected,(family,key,expected,str(schema.error_log))
        assert (two is None)==expected,(family,key,expected,str(two))
        checked['valid' if expected else 'invalid']+=1
    # Validate complete source/output parts. For unrelated failures in a host,
    # also isolate its actual autoFilter in a minimal worksheet in both editions.
    for item in rows:
        if item['family']!=family:continue
        doc=E.fromstring(item['text'].encode(),parser)
        assert E.QName(doc).namespace==ns
        checked['parts']+=1
        one=schema.validate(doc)
        two=next(edition.iter_errors(item['text'],use_defaults=False),None)
        if not one or two is not None:
            checked['partErrors'].append([item['key'],str(schema.error_log.last_error) if not one else None,
                                         two.reason if two is not None else None])
        host=doc.find('{'+ns+'}autoFilter')
        assert host is not None
        wrapper=E.fromstring(('<worksheet xmlns="'+ns+'"><sheetData/></worksheet>').encode(),parser)
        wrapper.append(deepcopy(host))
        compare(wrapper,True,item['key'])
    for label,attrs,expected in [
        ('average numeric','type="aboveAverage" val="2"',True),
        ('average ISO','type="aboveAverage" valIso="2026-12-16T00:00:00"',True),
        ('date maximum serial','type="today" val="1" maxVal="2"',family=='transitional'),
        ('invalid calendar','type="today" valIso="2025-02-29T00:00:00"',False),
        ('invalid offset','type="today" valIso="2026-12-16T00:00:00+14:01"',False),
        ('unknown type','type="M13"',False),('no type','val="2"',False)]:
        doc=E.fromstring(('<worksheet xmlns="'+ns+'"><sheetData/><autoFilter ref="A1:A5"><filterColumn colId="0">'+
                        '<dynamicFilter '+attrs+'/></filterColumn></autoFilter></worksheet>').encode(),parser)
        compare(doc,expected,label)
        checked['syntax'].append([label,attrs,expected])
    out.append(checked)
print(json.dumps(out))
`;
test('two editions and both spreadsheet families, strict limits and recorded text conflict',()=>{
  const baseline=runFiles.schema;
  const edition=runFiles.iso;
  assert.ok(baseline&&edition,'Both MOKREW_XLSX_SCHEMA_ROOT and MOKREW_XLSX_2026_SCHEMA_ROOT are required');
  assert.equal(output.rounds.length,53);
  assert.equal(output.originals.length,4);
  assert.equal(xml.length,118);
  const p=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',independent,baseline,edition],
    {input:JSON.stringify(xml),encoding:'utf8',maxBuffer:8*1024*1024});
  assert.equal(p.status,0,p.stderr);
  const diagnostics=JSON.parse(p.stdout);
  assert.deepEqual(diagnostics.map(s=>s.family),families);
  for(const item of diagnostics){
    assert.deepEqual(item.partErrors,[],item.family+' complete part validation');
    assert.equal(item.valid+item.invalid,item.parts+7);
    assert.equal(item.invalid,item.family==='strict'?5:4);
  }
  output.schemas=diagnostics;
  output.summary={rounds:output.rounds.length,originals:output.originals.length,parts:xml.length,
    rejected:output.rejected.length,conversionRejected:output.imported.length};
});
after(()=>{
  if(runFiles.reportFile&&output.schemas.length)writeFileSync(runFiles.reportFile,JSON.stringify(output,null,2)+'\n');
});
