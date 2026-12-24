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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {spawnSync} from 'node:child_process';
import { join } from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('review-extensions');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const home=runFiles.fixtures;
assert.ok(home,'Supply the fixture directory');
const python=process.env.MOKREW_XMLSCHEMA_PYTHON??'python3';
const results={sources:[],edits:[],rejected:[]},schemaInput=[];
after(()=>{writeFileSync(runFiles.reportFile,JSON.stringify(results,null,2)+'\n')});
const ns='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',xm='http://schemas.microsoft.com/office/excel/2006/main';
const x19='http://schemas.microsoft.com/office/spreadsheetml/2018/08/main';
const protectionId='{FC87AEE6-9EDD-4A0A-B7FB-166176984837}',errorId='{01252117-D84E-4E92-8308-4BE1C098FCBB}';
const inventory=String.raw`
from pathlib import Path
from xml.etree import ElementTree as et
import sys,json,zipfile
seen={k:[] for k in ['protectedRanges','ignoredErrors']}
scanned=0
for file in sorted(Path(sys.argv[1]).glob('*.xlsx')):
 if not zipfile.is_zipfile(file):continue
 with zipfile.ZipFile(file) as z:
  scanned+=1
  for path in z.namelist():
   if not path.endswith('.xml'):continue
   raw=z.read(path)
   if not any(v in raw for v in (b'protectedRanges',b'ignoredErrors',b'\xff\xfe',b'\xfe\xff')):continue
   try:root=et.fromstring(raw)
   except et.ParseError:continue
   for local in seen:
    if any(True for item in root.iter('{'+sys.argv[2]+'}'+local)):seen[local].append([file.name,path])
print(json.dumps({'scanned':scanned,'occurrences':seen}))
`;
const scan=spawnSync(python,['-c',inventory,home,ns],{encoding:'utf8'});
assert.equal(scan.status,0,scan.stderr);
results.inventory=JSON.parse(scan.stdout);
const hash=data=>createHash('sha256').update(data).digest('hex');
const page='xl/worksheets/sheet2.xml',sheetId='workbook:sheet:2',first='workbook:sheet:1',locked='xl/worksheets/locked.xml';
const input=file=>{
  const bytes=readFileSync(join(home,file));
  results.sources.push({file,sha256:hash(bytes)});
  return unzipSync(bytes);
};
const original=input('xlsx-101-harbor-linked-intake.xlsx');
const calibration=['transitional','strict'].map(family=>[family,input('xlsx-39-'+family+'-calibration-schema.xlsx')]);
const raw=pkg=>zipSync(pkg,{mtime:new Date(2026,11,16)});
const source=(t,pkg)=>{
  const s=open('review.xlsx',raw(pkg),{preview:false});t.after(()=>s.close());return s;
};
const grid=(s,id=sheetId)=>s.ast().worksheets.get(id);
const agent=(s,scope='sheet',id=sheetId)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:id}}).xlsx;
const change=(s,cell,id=sheetId)=>s.apply({kind:'sheet.setCell',sheet:id,cell,value:27});
const unprotect=s=>s.apply({kind:'sheet.setProtection',sheetId,protection:null});
const area=(n=8192,col='H')=>Array.from({length:n},(_,i)=>col+(i*2+2));
const all=area(),sqref=all.join(' ');
const names=`xmlns:v="${ns}" xmlns:rng="${xm}" xmlns:err="${x19}"`;
const known=`<x:ext uri="urn:foreign"><foreign:keep xmlns:foreign="urn:other" value="retained"/></x:ext>`;
const protect=body=>`<x:ext uri="${protectionId}"><v:protectedRanges ${names}>${body}</v:protectedRanges></x:ext>`;
const ignore=body=>`<x:ext uri="${errorId}"><v:ignoredErrors ${names}>${body}</v:ignoredErrors></x:ext>`;
const editable=(title,refs,extra='',flags='')=>`<v:protectedRange name="${title}" ${extra}><rng:sqref ${flags}>${refs}</rng:sqref></v:protectedRange>`;
const rule=(refs=sqref,flags='evalError="true"',attrs='')=>`<v:ignoredError ${flags}><rng:sqref ${attrs}>${refs}</rng:sqref></v:ignoredError>`;
const grant=editable('录入区 1','F3:G4 J1','password="0000"','adjust="1" adjusted="true" split="0" edited="true"');
const descriptor=editable('Registry','D4','securityDescriptor="D:(A;;GR;;;BU)"');
const legacy=editable('Legacy','D5','password="ABCD"');
const modern='algorithmName="SHA-512" hashValue="QUJDRA==" saltValue="U1NTUw==" spinCount="2"';
const hashed=editable('Protected','F5',modern);
const applyError=(s,errors)=>s.apply({kind:'sheet.setIgnoredErrors',sheetId,errors});
const applyProtection=(s,ranges)=>s.apply({kind:'sheet.setProtectedRanges',sheetId,ranges});
function add(body,base=original,path=page){
  return {...base,[path]:xml(text(base[path]).replace('</x:worksheet>',`<x:extLst>${body}${known}</x:extLst></x:worksheet>`))};
}
function round(s,label,check,path=page){
  check(s);
  const modes=[];
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode}),pkg=unzipSync(bytes);
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    validate(new Map(Object.entries(pkg)));
    const part=text(pkg[path]);
    schemaInput.push([label+' '+mode,part,true]);
    const reopened=open('review.xlsx',bytes,{preview:false});
    try{check(reopened,part)}finally{reopened.close()}
    modes.push({mode,partSha256:hash(pkg[path])});
  }

  results.edits.push({label,path,modes});
}
for(const [family,base] of calibration)test('S-G010 original and extended '+family,t=>{
  const native=source(t,base);
  change(native,'Z17');
  round(native,'original '+family,d=>assert.equal(grid(d,first).protectedRanges[0].name,'Calibration entries'),locked);
  const s=source(t,add(protect(grant+descriptor+legacy+hashed),base,locked));
  const g=grid(s,first);
  assert.equal(g.protectedRanges.length,5);
  const data=agent(s,'sheet',first);
  assert.ok(!JSON.stringify(data).includes('QUJDRA==')&&!JSON.stringify(data).includes('D:(A;'));
  assert.deepEqual(data.protectedRanges.items.filter(i=>i.name==='录入区 1').map(i=>[i.reference,i.requiresAuthorization]),
    [['F3:G4',false],['J1',false]]);
  const ext=agent(s,'extensions',first).items.find(i=>i.kind==='protectedRanges');
  assert.equal(ext.recordCount,4);
  for(const cell of ['D4','D5','F5','K9'])assert.throws(()=>change(s,cell,first),{code:'XLSX_PROTECTED'});
  change(s,'F3',first);assert.ok(s.undo());assert.ok(s.redo());
  round(s,'protected edits '+family,(d,part)=>{
    const model=grid(d,first),records=model.protectedRanges;
    assert.equal(model.cells.find(c=>c.reference==='F3').content.value,27);
    assert.equal(records[0].verifier.kind,family==='strict'?'modern':'legacy');
    assert.deepEqual(records[1].referenceFlags,{adjust:true,adjusted:true,split:false,edited:true});
    assert.deepEqual(records[2].securityDescriptors,['D:(A;;GR;;;BU)']);
    assert.equal(records[3].verifier.kind,'legacy');assert.equal(records[4].verifier.spinCount,2);
    if(part)assert.match(part,/value="retained"/u);
  },locked);
});
test('S-G010, S-G011 author through AST, mix baseline, update and remove',t=>{
  const s=source(t,original);
  unprotect(s);
  const create=[{name:'Native',ranges:['A2']},{name:'Registry',ranges:['D3:E4'],source:'x14',securityDescriptors:['D:(A;;GR;;;BU)']}];
  applyProtection(s,create);
  const ordinary={ranges:['B3'],formula:true,misleadingFormat:true};
  const rich={source:'x14',ranges:all,numberStoredAsText:true};
  applyError(s,[ordinary,rich]);
  round(s,'author two vocabularies',d=>{
    const gridData=grid(d);
    assert.deepEqual(gridData.protectedRanges.map(v=>v.name),['Native','Registry']);
    assert.equal(gridData.ignoredErrors[1].ranges.length,8192);
    assert.equal(gridData.ignoredErrors[1].numberStoredAsText,true);assert.equal(gridData.ignoredErrors[1].formula,false);
    assert.equal(gridData.ignoredErrors[0].misleadingFormat,true);
  });
  applyProtection(s,[create[0],{name:'Registry',ranges:['D4:E5']}]);
  applyError(s,[{...ordinary,misleadingFormat:false},{ranges:all,formulaRange:true}]);
  round(s,'update existing x14 and S-A006',d=>{
    const [a,b]=grid(d).ignoredErrors;
    assert.equal(a.misleadingFormat,false);assert.equal(b.formulaRange,true);assert.equal(b.numberStoredAsText,false);
    assert.equal(grid(d).protectedRanges[1].source,'x14');
    assert.deepEqual(grid(d).protectedRanges[1].securityDescriptors,['D:(A;;GR;;;BU)']);
    assert.deepEqual(grid(d).protectedRanges[1].ranges,['D4:E5']);
    const view=agent(d).ignoredErrors.items;
    assert.equal(view[1].source,'x14');assert.equal(view[1].formulaRange,true);
  });
  applyProtection(s,null);applyError(s,null);
  round(s,'explicit clears',d=>{
    assert.deepEqual(grid(d).protectedRanges,[]);assert.deepEqual(grid(d).ignoredErrors,[]);
  });
});

const object=(s,id,offset=0,limit=100)=>s.readWorkbookView({view:'xlsx-agent-ast',
  selector:{scope:'object',sheetId,query:id,offset,limit}}).xlsx;
const entries=pkg=>new Map(Object.entries(pkg));
const move=(s,kind,args)=>s.apply({sheetId,kind:'sheet.'+kind,...args});
function unchanged(s,run,why){
  const before={ast:s.ast(),state:s.state(),audit:s.auditTrail(),history:s.historyInfo(),bytes:s.serialize()};
  assert.throws(run,why);
  assert.equal(s.ast(),before.ast);
  assert.deepEqual(s.state(),before.state);
  assert.deepEqual(s.auditTrail(),before.audit);
  assert.deepEqual(s.historyInfo(),before.history);
  assert.deepEqual(s.serialize(),before.bytes);
}
function nativeErrors(body){
  const part=text(original[page]).replace('<x:drawing','<x:ignoredErrors>'+body+'</x:ignoredErrors><x:drawing');
  assert.ok(part.includes('<x:ignoredErrors>'));
  return {...original,[page]:xml(part)};
}
const other='<v:extLst><x:ext uri="urn:inside"><foreign:data xmlns:foreign="urn:other" value="keep"/></x:ext></v:extLst>';
const base='<x:ignoredError sqref="D3" twoDigitTextYear="1"/>';
const up=(s,range)=>move(s,'deleteCells',{range,direction:'up'});
const count=all.length;
test('S-G010 protection scope, address flags, legacy round-trip, discontiguous shifts and removal',t=>{
  const deleted=editable('_Deleted','#REF!'),empty=editable('\\Empty','');
  const s=source(t,add(protect(grant+descriptor+legacy+hashed+deleted+empty)));
  const before=grid(s).protectedRanges.filter(r=>r.source);
  assert.equal(before.length,6);
  assert.deepEqual(before[4].ranges,[]);assert.equal(before[4].deletedReference,true);
  assert.deepEqual(before[5].ranges,[]);assert.equal(before[5].deletedReference,undefined);
  unprotect(s);
  move(s,'insertRows',{beforeRow:3,count:1});
  move(s,'insertColumns',{beforeColumn:7,count:2});
  round(s,'protection after row and column insertions',(d,p)=>{
    const [g,h,l,m]=grid(d).protectedRanges.filter(r=>r.source);
    assert.deepEqual(g.ranges,['F4:I5','L1']);
    assert.deepEqual(h.ranges,['D5']);
    assert.deepEqual(l.ranges,['D6']);assert.equal(l.verifier.hash,'ABCD');
    assert.deepEqual(m.ranges,['F6']);assert.equal(m.verifier.kind,'modern');
    if(p){assert.ok(p.includes('#REF!'));assert.match(p,/value="retained"/u);}
  });
  move(s,'insertCells',{range:'G4:H4',direction:'down'});
  round(s,'split protected region',d=>{
    const a=grid(d).protectedRanges.find(r=>r.name==='录入区 1');
    assert.deepEqual(a.ranges,['F4:F5','G5:H6','I4:I5','L1']);
    assert.deepEqual(a.referenceFlags,{edited:true,split:false,adjust:true,adjusted:true});
  });
  move(s,'deleteRows',{startRow:4,count:3});
  assert.ok(s.undo());assert.deepEqual(grid(s).protectedRanges.find(r=>r.name==='Registry').ranges,['D5']);
  assert.ok(s.redo());
  round(s,'remove fully deleted scopes and retain other references',d=>{
    const left=grid(d).protectedRanges.filter(r=>r.source);
    assert.deepEqual(left.map(r=>r.name),['录入区 1','_Deleted','\\Empty']);
    assert.deepEqual(left[0].ranges,['L1']);
    assert.equal(agent(d,'extensions').items.find(e=>e.kind==='protectedRanges').recordCount,3);
    const inactive=agent(d).protectedRanges.items.filter(v=>v.reference===null);
    assert.deepEqual(inactive.map(v=>[v.name,v.deletedReference]),[['_Deleted',true],['\\Empty',undefined]]);
    for(const record of inactive)assert.equal(object(d,record.id).total,0);
    assert.equal(object(d,left[0].id).referenceFlags.adjusted,true);
  });
});
test('S-G010 and S-G011 native and extended rows track the same cell-band shift',t=>{
  const body=protect(editable('Parallel','E7:F9'))+ignore(rule());
  const s=source(t,add(body,nativeErrors(base)));
  unprotect(s);
  move(s,'insertCells',{range:'B1:E1',direction:'down'});
  round(s,'ordinary and x14 scopes shift together',d=>{
    const g=grid(d);
    assert.deepEqual(g.protectedRanges.find(r=>r.name==='Survey supervisors').ranges,['B5:C5']);
    assert.deepEqual(g.protectedRanges.find(r=>r.name==='Parallel').ranges,['E8:E10','F7:F9']);
    assert.deepEqual(g.ignoredErrors[0].ranges,['D4']);
    assert.deepEqual(g.ignoredErrors[1].ranges,all);
  });
});
test('S-G011 exact threshold, independent flags, bounded Agent view and final page',t=>{
  const flags='evalError="0" twoDigitTextYear="true" numberStoredAsText="1" formula="false" formulaRange="1" unlockedFormula="true" emptyCellReference="1" listDataValidation="0" calculatedColumn="1" err:misleadingFormat="true"';
  const s=source(t,add(ignore(rule(sqref,flags)+rule(area(8193,'K').join(' '),'')+other)));
  unprotect(s);
  change(s,'B7');
  round(s,'8192 and 8193 per rule, independent defaults and saved flags',(d,p)=>{
    const [a,b]=grid(d).ignoredErrors;
    assert.deepEqual(a.ranges,all);
    assert.equal(b.ranges.length,count+1);
    const expected={evalError:false,twoDigitTextYear:true,numberStoredAsText:true,formula:false,
      formulaRange:true,unlockedFormula:true,emptyCellReference:true,listDataValidation:false,calculatedColumn:true};
    for(const [field,value] of Object.entries(expected)){
      assert.equal(a[field],value);assert.equal(b[field],false);
    }
    assert.equal(a.misleadingFormat,true);assert.equal(b.misleadingFormat,undefined);
    const summary=agent(d).ignoredErrors;
    assert.equal(summary.items[0].truncated,true);
    assert.equal(summary.items[0].rangeCount,count);
    const id=summary.items[0].id;
    const firstPage=object(d,id,0,3),last=object(d,id,8190,3);
    assert.equal(last.kind,'ignoredError');assert.equal(last.misleadingFormat,true);
    assert.equal(firstPage.nextOffset,3);assert.equal(last.nextOffset,undefined);
    assert.equal(firstPage.total,count);assert.deepEqual(firstPage.items,all.slice(0,3));
    assert.deepEqual(last.items,all.slice(8190));
    if(p)assert.ok(p.includes('value="keep"'));
  });
});
test('S-G011 shrink to baseline on row deletion, preserving S-A006 and nested foreign data',t=>{
  const s=source(t,add(ignore(rule(sqref,'formula="true" err:misleadingFormat="false"')+other),nativeErrors(base)));
  unprotect(s);move(s,'deleteRows',{startRow:2,count:1});
  assert.ok(s.undo());assert.deepEqual(grid(s).ignoredErrors[1].ranges,all);
  assert.ok(s.redo());
  round(s,'8192 down to 8191 with existing ordinary rule',(d,p)=>{
    const [a,b]=grid(d).ignoredErrors;
    assert.deepEqual(a.ranges,['D2']);
    assert.deepEqual(b.ranges,all.slice(1).map(r=>'H'+(Number(r.slice(1))-1)));
    assert.equal(b.source,undefined);
    assert.equal(b.formula,true);assert.equal(b.misleadingFormat,false);
    assert.equal(agent(d).ignoredErrors.items[1].misleadingFormat,false);
    assert.equal(agent(d,'extensions').items.find(e=>e.kind==='ignoredErrors').recordCount,0);
    if(p){assert.ok(p.includes('value="keep"'));assert.ok(p.includes('value="retained"'));}
  });
});
test('S-G011 cell-band deletion crosses threshold exactly once, retaining final coordinate',t=>{
  const larger=area(count+1,'AZ');
  const s=source(t,add(ignore(rule(larger.join(' '),'evalError="true" err:misleadingFormat="true"'))));
  unprotect(s);
  up(s,'AZ2');
  round(s,'8193 to 8192 keeps extension',d=>{
    const [a]=grid(d).ignoredErrors;assert.equal(a.source,'x14');
    assert.equal(a.ranges.length,count);assert.equal(a.ranges.at(-1),'AZ16385');
  });
  up(s,'AZ3');
  round(s,'8192 to 8191 emits ordinary record',d=>{
    const [a]=grid(d).ignoredErrors;
    assert.equal(a.ranges.length,count-1);assert.equal(a.ranges[0],'AZ4');assert.equal(a.ranges.at(-1),'AZ16384');
    assert.equal(a.source,undefined);assert.equal(a.misleadingFormat,true);assert.equal(a.evalError,true);
    assert.ok(!agent(d,'extensions').items.some(e=>e.kind==='ignoredErrors'));
  });
  up(s,'AZ4');
  round(s,'migrated record follows later cell shifts',d=>{
    const [a]=grid(d).ignoredErrors;
    assert.equal(a.ranges.length,count-2);assert.equal(a.ranges[0],'AZ5');
    assert.equal(a.ranges.at(-1),'AZ16383');
  });
});

test('S-G010 names, maximum lengths, escaped strings, whitespace and Agent permission summaries',t=>{
  const long='名'.repeat(255);
  const cases=[
    editable(long,'$F$6:$G$7 J9','password=" 0000 "'),
    editable('\\Group _٢?.','A1<!-- comment --> B2','password="ABCD"'),
    editable('_x005F_x0041_','E8',modern.replace('spinCount="2"','spinCount="10000000"')),
    editable('Zero','F9',modern.replace('spinCount="2"','spinCount="0"')),
    descriptor,
  ];
  const s=source(t,add(protect(cases.join(''))));
  change(s,'F6');
  round(s,'protection lexical boundaries and opaque verifier handling',d=>{
    const values=grid(d).protectedRanges.filter(r=>r.source);
    assert.deepEqual(values.map(r=>r.name),[long,'\\Group _٢?.','_x0041_','Zero','Registry']);
    assert.deepEqual(values[0].ranges,['F6:G7','J9']);assert.equal(values[0].verifier,undefined);
    assert.deepEqual(values[1].ranges,['A1','B2']);
    assert.equal(values[2].verifier.spinCount,10000000);
    assert.equal(values[3].verifier.spinCount,0);
    for(const entry of values){
      const summary=object(d,entry.id,0,1);
      assert.equal(summary.name,entry.name);
      assert.equal(summary.requiresAuthorization,entry.name!==long);
      assert.equal(summary.total,entry.ranges.length);
      if(entry.ranges.length>1)assert.deepEqual(object(d,summary.id,summary.nextOffset,1).items,[entry.ranges[1]]);
      assert.doesNotMatch(JSON.stringify(summary),/ABCD|QUJDRA|D:\(|U1NTUw|securityDescriptor|hashValue|verifier/u);
    }
  });
});
test('S-G010 AST update retains existing verifier and descriptor without redisclosure',t=>{
  const s=source(t,add(protect(descriptor+legacy+hashed)));
  unprotect(s);
  const update=[{name:'Registry',ranges:['D4:E5']},{name:'Legacy',ranges:['G8']},{name:'Protected',ranges:['H8']}];
  applyProtection(s,update);
  round(s,'update x14 offsets without providing native verifiers',d=>{
    const [a,b,c]=grid(d).protectedRanges;
    assert.deepEqual(a.securityDescriptors,['D:(A;;GR;;;BU)']);
    assert.equal(b.verifier.hash,'ABCD');assert.equal(c.verifier.spinCount,2);
    assert.deepEqual([a,b,c].map(v=>v.ranges),update.map(v=>v.ranges));
  });
  unchanged(s,()=>applyProtection(s,[{...update[1],source:'x14',verifier:{kind:'legacy',hash:'AAAA'}}]),/legacy verifier/iu);
  unchanged(s,()=>applyProtection(s,[{...update[0],securityDescriptors:['a','b']}]),/securityDescriptor/u);
  unchanged(s,()=>applyProtection(s,[{...update[1],name:'3bad',source:'x14'}]),/protectedRange name/u);
});
test('S-G011 refuses losses when structural edit would drop reference history or foreign state',t=>{
  for(const [key,payload,error] of [
    ['history',rule(sqref,'formula="true"','edited="1"'),/migrate xm:sqref flags/u],
    ['foreign',rule(sqref,'xmlns:keep="urn:keep" keep:flag="opaque"'),/migrate a foreign/u],
  ]){
    const s=source(t,add(ignore(payload)));
    unprotect(s);
    unchanged(s,()=>move(s,'deleteRows',{startRow:2,count:1}),error);
    round(s,'retain '+key+' after rejected migration',(d,p)=>{
      assert.deepEqual(grid(d).ignoredErrors[0].ranges,all);
      if(p)assert.ok(p.includes(key==='history'?'edited="1"':'keep:flag="opaque"'));
    });
  }
});
test('S-G011 S-A006 survives command updates, undo, prefix shadowing and unedited foreign attributes',t=>{
  const flags='xmlns:x19="urn:foreign" x19:misleadingFormat="opaque" err:misleadingFormat="true" formula="1"';
  const s=source(t,add(ignore(rule(sqref,flags)+other)));
  unprotect(s);
  const update={ranges:all,formulaRange:true};
  applyError(s,[update]);
  assert.equal(grid(s).ignoredErrors[0].misleadingFormat,true);
  applyError(s,[{...update,misleadingFormat:false}]);
  assert.equal(grid(s).ignoredErrors[0].misleadingFormat,false);
  assert.ok(s.undo());assert.equal(grid(s).ignoredErrors[0].misleadingFormat,true);
  assert.ok(s.redo());
  round(s,'x14 write with namespaced misleadingFormat and unrelated data',(d,p)=>{
    const [a]=grid(d).ignoredErrors;
    assert.equal(a.misleadingFormat,false);assert.equal(a.formulaRange,true);
    assert.equal(agent(d).ignoredErrors.items[0].misleadingFormat,false);
    if(p){assert.ok(p.includes('x19:misleadingFormat="opaque"'));assert.ok(p.includes('value="keep"'));}
  });
  unchanged(s,()=>applyError(s,[{source:'x14',ranges:area(8191),formula:true}]),/8192/u);
  unchanged(s,()=>applyError(s,[{...update,misleadingFormat:'false'}]),/boolean/u);
  applyError(s,null);
  round(s,'clear extension rules without deleting vendor payload',(d,p)=>{
    assert.deepEqual(grid(d).ignoredErrors,[]);
    if(p){assert.ok(p.includes('value="keep"'));assert.ok(p.includes('value="retained"'));}
  });
});
test('S-G010 and S-G011 reject malformed serializations and cross-namespace confusion',()=>{
  const half=area(4096).join(' '),short=area(8191).join(' ');
  const reject=(label,body,expected,xsd=false)=>{
    const pkg=add(body);
    const originalPart=text(pkg[page]);
    assert.throws(()=>validate(entries(pkg)),e=>{
      assert.match(e.message,expected,label+' / '+e.message);
      results.rejected.push({label,reason:e.message});
      return true;
    },label);
    if(xsd)schemaInput.push([label,originalPart,false]);
  };
  for(const [label,body,expected,xsd] of [
    ['empty protectedRanges','',/protectedRanges count/,true],
    ['missing name',grant.replace(/name="[^"]+"/,''),/protectedRange name/,true],
    ['starts with digit',editable('7entry','G7'),/protectedRange name/],
    ['invalid punctuation',editable('Bad-Name','B3'),/protectedRange name/],
    ['length 256',editable('_'.repeat(256),'E4'),/protectedRange name/],
    ['sheet duplicate',editable('suRVEY Supervisors','E5'),/duplicate protectedRange/],
    ['collapsed escaped duplicate',editable('_x0041_','D7')+editable('a','D6'),/duplicate protectedRange/],
    ['short legacy password',editable('Legacy','D5','password="FFF"'),/ambiguous/,true],
    ['mixed schemes',editable('Mixed','D5',modern+' password="1234"'),/ambiguous/],
    ['orphan hash',editable('Hash','D5','hashValue="QQ=="'),/incomplete/],
    ['missing salt',hashed.replace('saltValue="U1NTUw=="',''),/incomplete/],
    ['missing spin',hashed.replace('spinCount="2"',''),/incomplete/],
    ['negative spin',hashed.replace('spinCount="2"','spinCount="-1"'),/spinCount/,true],
    ['spin maximum plus one',hashed.replace('spinCount="2"','spinCount="10000001"'),/spinCount/],
    ['malformed hash',hashed.replace('QUJDRA==','QUJDRA!'),/base64/,true],
    ['malformed padding',hashed.replace('QUJDRA==','QUJDRB=='),/base64/],
    ['bad address',editable('Name','XFE3'),/outside/],
    ['dangling reference mix',editable('Name','D3 #REF!'),/reference/],
    ['foreign address namespace',grant.replaceAll('rng:sqref','v:sqref'),/xm:sqref/,true],
    ['duplicate address',grant.replace('</v:protectedRange>','<rng:sqref>K8</rng:sqref></v:protectedRange>'),/xm:sqref/,true],
    ['unadjustable',grant.replace('adjust="1"','adjust="0"'),/requires adjust/],
    ['bad edited flag',grant.replace('edited="true"','edited="2"'),/boolean/,true],
    ['unknown attribute',grant.replace('password=','unknown='),/unexpected/,true],
    ['wrongly hosted layout flag',editable('Range','K1','err:misleadingFormat="true"'),/unexpected/],
  ])reject(label,protect(body),expected,xsd);
  for(const [label,body,expected,xsd] of [
    ['8191 references',rule(short),/8192/],
    ['two halves do not combine',rule(half)+rule(half),/8192/],
    ['one range covers more than threshold',rule('A1:A8192'),/8192/],
    ['one rule too short',rule()+rule(short),/8192/],
    ['missing address','<v:ignoredError/>',/xm:sqref/,true],
    ['invalid boolean',rule(sqref,'formulaRange="yes"'),/boolean/,true],
    ['S-A006 invalid',rule(sqref,'err:misleadingFormat="yes"'),/boolean/,true],
    ['negative coordinate',rule(sqref+' H-1'),/reference/],
    ['nested ref children',rule('<rng:ref>A1</rng:ref>'),/xm:sqref/,true],
    ['tail first',other+rule(),/ignoredErrors order/,true],
    ['duplicate tail',other+other,/ignoredErrors order/,true],
    ['foreign tail child','<v:extLst><v:wrong/></v:extLst>',/invalid ignoredErrors extLst/,true],
  ])reject(label,ignore(body),expected,xsd);
  reject('wrong review uri',protect(grant).replace(protectionId,'urn:bad'),/URI/);
  reject('wrong payload',ignore(rule()).replace(errorId,protectionId),/payload/);
  reject('duplicate review URI',protect(grant)+protect(descriptor),/Duplicate/);
});

test('MS-XLSX §§5.1, 5.4 and 5.24 plus ECMA parts 1 and 4 independent XSD checks',()=>{
  const code=String.raw`
import sys,re,hashlib,json
from collections import Counter
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
data=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in data
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',data.decode(),flags=re.S)
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
strict='http://purl.oclc.org/ooxml/spreadsheetml/main'
x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
xm='http://schemas.microsoft.com/office/excel/2006/main'
x19='http://schemas.microsoft.com/office/spreadsheetml/2018/08/main'
xs='http://www.w3.org/2001/XMLSchema'
X='{'+xs+'}'
parser=et.XMLParser(resolve_entities=False,no_network=True)
def section(ns):
 text=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(ns)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 return et.fromstring(text.encode(),parser)
# Reuse the ISO shared Xstring definition in the namespace imported as xlbasictypes.
sml=et.parse(str(base/'schema4/sml.xsd'),parser).getroot()
shared=et.parse(str(base/'schema4/shared-commonSimpleTypes.xsd'),parser)
sml.append(shared.find(X+'simpleType[@name="ST_Xstring"]'))
parts={'urn:sml':et.tostring(sml),xm:et.tostring(section(xm)).replace(b'xlbasictypes.xsd',b'urn:sml')}
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url not in parts:
   local=base/'schema4'/Path(url).name
   assert local.suffix=='.xsd' and local.is_file()
   parts[url]=local.read_bytes()
  return self.resolve_string(parts[url],ctx)
schemaParser=et.XMLParser(resolve_entities=False,no_network=True)
schemaParser.resolvers.add(Resolver())
source=section(x14)
keep={'protectedRanges','ignoredErrors','CT_ProtectedRanges','CT_ProtectedRange','CT_IgnoredErrors','CT_IgnoredError'}
for node in list(source):
 if node.get('name') not in keep:source.remove(node)
assert len(source)==len(keep)
for uri,location in ((x,'urn:sml'),(xm,xm)):
 source.insert(0,et.Element(X+'import',namespace=uri,schemaLocation=location))
fragment=et.tostring(source)
validator=et.XMLSchema(et.fromstring(fragment,schemaParser))
# The newer global attribute is not part of the prior host grammar.
probe=et.Element(X+'schema',nsmap={'xsd':xs,'a':x19},targetNamespace=x19)
probe.append(section(x19).find(X+'attribute[@name="misleadingFormat"]'))
host=et.SubElement(probe,X+'element',name='probe')
et.SubElement(et.SubElement(host,X+'complexType'),X+'attribute',ref='a:misleadingFormat',use='required')
flag=et.XMLSchema(probe)
native={}
for profile,uri in (('schema1',strict),('schema4',x)):
 doc=et.parse(str(base/profile/'sml.xsd'),parser)
 schema=doc.getroot()
 for key in ['ignoredErrors','protectedRanges']:
  et.SubElement(schema,X+'element',name=key,type='CT_'+key[0].upper()+key[1:])
 native[uri]=et.XMLSchema(schema)
stats=Counter()
skipped=Counter()
negative=[]
for label,xml,expected in json.load(sys.stdin):
 root=et.fromstring(xml.encode(),parser)
 main=et.QName(root).namespace
 failures=[]
 for area in root.xpath('//*[local-name()="protectedRanges" or local-name()="ignoredErrors"]'):
  target=et.QName(area)
  assert target.namespace in (main,x14)
  for entry in area:
   if not isinstance(entry.tag,str) or et.QName(entry).localname!='ignoredError':continue
   for key in list(entry.attrib):
    name=et.QName(key)
    if name.namespace==x19 and name.localname=='misleadingFormat':
     item=et.Element('{'+x19+'}probe')
     item.set(key,entry.attrib.pop(key))
     if not flag.validate(item):failures.append('misleadingFormat')
     elif expected:stats['misleadingFormat']+=1
    elif name.namespace in ['urn:keep','urn:foreign']:
     skipped[key]+=1
     del entry.attrib[key]
  if target.namespace==x14:
   group='x14.'+target.localname
   schema=validator
  else:
   group=('strict.' if main==strict else 'transitional.')+target.localname
   schema=native[main]
  if not schema.validate(area):
   if expected:raise AssertionError((label,group,schema.error_log))
   failures.append(group)
  elif expected:stats[group]+=1
  for refs in area.iter('{'+xm+'}sqref'):
   if not validator.validate(refs):failures.append('xm.sqref')
   elif expected:stats['xm.sqref']+=1
 assert bool(failures)!=expected,(label,failures)
 if failures:negative.append({'label':label,'types':failures})
print(json.dumps({'passed':stats,'rejected':negative,'opaqueAttributesOutsideGrammar':skipped,
 'sourceSha256':hashlib.sha256(data).hexdigest(),
 'ecmaSchemaSha256':{p:hashlib.sha256((base/p/'sml.xsd').read_bytes()).hexdigest() for p in ('schema1','schema4')},
 'x14Sha256':hashlib.sha256(fragment).hexdigest()}))
`;
  const proc=spawnSync(python,['-c',code,runFiles.schema],
    {input:JSON.stringify(schemaInput),encoding:'utf8',maxBuffer:8*1024*1024});
  assert.equal(proc.status,0,proc.stderr);
  const schema=JSON.parse(proc.stdout);
  assert.equal(schema.rejected.length,schemaInput.filter(v=>!v[2]).length);
  for(const key of ['x14.protectedRanges','x14.ignoredErrors','xm.sqref','misleadingFormat',
    'strict.protectedRanges','transitional.protectedRanges','transitional.ignoredErrors'])assert.ok(schema.passed[key]>0,key);
  results.xsd=schema;
});
