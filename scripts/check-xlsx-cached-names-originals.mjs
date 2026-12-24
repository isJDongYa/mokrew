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
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {dirname,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {readFileSync,writeFileSync} from 'node:fs';
import {Socket} from 'node:net';
import {after,test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {open,read,sha} from './xlsx-function-roundtrip.mjs';

// External test data is supplied by the caller. Keep these unmodified
// packages offline, and never follow a connection or refresh a report.
const [home,report]=process.argv.slice(2);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const {validateXlsxPackageForSave}=await import(pathToFileURL(join(tree,'spreadsheet/validation.js')));
const cases=[
  ['retail.xlsx','82f07475d5980321a1ce20b495cbd2ac2d26fe1ec13bf02ff405d7c4f704217c',10],
  ['sales.xlsx','ce2ca572d76d2725cf65da3edb08486a268b3548ef7ebaf5348b00e415f4ebcc',32],
];
const results=[];
// Independent XML walk. Resolve cache ids by their workbook relationships,
// never by assuming a cache number is equal to the part suffix.
const probe=String.raw`
import sys,zipfile,posixpath,json
from xml.etree import ElementTree as E
p=zipfile.ZipFile(sys.argv[1])
root=lambda path:E.fromstring(p.read(path))
s='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
m='{http://schemas.microsoft.com/office/spreadsheetml/2010/11/main}'
rid='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
links={e.get('Id'):posixpath.normpath(posixpath.join('xl',e.get('Target'))) for e in root('xl/_rels/workbook.xml.rels')}
fields=[]
defaulted=[]
for node in root('xl/workbook.xml').find(s+'pivotCaches'):
 k=links[node.get(rid)]
 cache=int(node.get('cacheId'))
 c=root(k)
 src=c.find(s+'cacheSource')
 assert src.get('type')=='external'
 for i,field in enumerate(c.find(s+'cacheFields')):
  ns=field.find(s+'extLst/'+s+'ext/'+m+'cachedUniqueNames')
  if ns is None:continue
  assert field.find(s+'items') is None
  values=field.find(s+'sharedItems')
  members=[]
  for n in ns:
   index=int(n.get('index'))
   value=values[index].get('v')
   assert n.get('name').endswith('.&['+value+']')
   members.append(dict(name=n.get('name'),index=index,sharedValue=value))
  assert sorted(m['index'] for m in members)==list(range(len(values)))
  reports=[]
  for part in p.namelist():
   if not (part.startswith('xl/pivotTables/pivotTable') and part.endswith('.xml')):continue
   t=root(part)
   if t.get('cacheId')!=str(cache):continue
   entries=t.find(s+'pivotFields')[i].find(s+'items')
   assert len(entries)>len(values) and entries[-1].get('x') is None
   reports.append(dict(part=part,entries=len(entries),extraItem=entries[-1].get('t')))
  assert reports
  fields.append(dict(part=k,relationshipId=node.get(rid),cacheId=cache,connectionId=int(src.get('connectionId')),fieldIndex=i,fieldName=field.get('name'),itemCount=len(values),members=members,reports=reports))
for part in p.namelist():
 if not (part.startswith('xl/pivotTables/pivotTable') and part.endswith('.xml')):continue
 for e in root(part).iter(m+'activeTabTopLevelEntity'):
  if e.get('type') is None:defaulted.append([part,e.get('name')])
print(json.dumps(dict(fields=fields,defaulted=sorted(defaulted))))
`;
function inspect(book,expected){
  const agent=[];
  for(let offset=0;;){
    const page=book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'extensions',limit:11,offset}}).xlsx;
    agent.push(...page.items);
    if(page.nextOffset===undefined)break;
    assert.ok(page.nextOffset>offset);offset=page.nextOffset;
  }
  const entities=agent.filter(r=>r.kind==='pivot-version-item'&&r.typeDefaulted);
  assert.ok(entities.length>0&&entities.every(r=>r.type===0&&r.readOnly===true));
  assert.deepEqual(entities.map(r=>[r.partPath,r.name]).sort(),expected.defaulted);
  const match=r=>r.kind==='pivot-cached-unique-name';
  const ast=book.ast().workbook.extensions.sources.items.filter(match);
  const rows=agent.filter(match).map(({readOnly,execution,network,...entry})=>{
    assert.deepEqual([readOnly,execution,network],[true,'blocked',false]);return entry;
  });
  assert.deepEqual(rows,ast);
  const reference=expected.fields.flatMap(({part,members,reports,...field})=>members.map(({index,name})=>({
    kind:'pivot-cached-unique-name',partPath:part,...field,index,name,indexSource:'sharedItems',
  })));
  const byIndex=(a,b)=>a.cacheId-b.cacheId||a.fieldIndex-b.fieldIndex||a.index-b.index;
  assert.deepEqual(rows.sort(byIndex),reference.sort(byIndex));
  return rows.length;
}
for(const [file,digest,count] of cases)test('Original cached names and model entity defaults in '+file,t=>{
  const path=join(home,file),bytes=readFileSync(path);
  assert.equal(sha(bytes),digest);
  const expected=JSON.parse(execFileSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',probe,path],{encoding:'utf8'}));
  const denied=()=>{throw Error('external connection forbidden')};
  const calls=[t.mock.method(Socket.prototype,'connect',denied),t.mock.method(globalThis,'fetch',denied)];
  const original=unzipSync(bytes);
  const keep=Object.fromEntries(Object.entries(original).filter(([name])=>
    /^xl\/(?:pivotCache\/|pivotTables\/|model\/|connections\.xml$)/u.test(name)).map(([name,data])=>[name,sha(data)]));
  assert.ok(Object.keys(keep).some(p=>p.startsWith('xl/model/')));
  const result={file,digest,count,...expected,keep,saves:[],rejected:[]};
  const book=open(file,bytes,{preview:false});
  try{
    assert.equal(inspect(book,expected),count);
    assert.equal(sha(book.serialize()),digest);
    const sheetId=book.ast().workbook.sheets.find(s=>s.name==='Info').id;
    const value=session=>read(session,'AA60',sheetId).value;
    const before=value(book);
    assert.ok(before==null);
    book.apply({kind:'sheet.setTypedCell',sheetId,cell:'AA60',content:{kind:'number',value:1861}});
    assert.equal(value(book),1861);inspect(book,expected);
    book.undo();assert.equal(value(book),before);inspect(book,expected);
    book.redo();assert.equal(value(book),1861);inspect(book,expected);
    for(const mode of ['incremental','full']){
      const saved=book.compile({mode});
      if(mode==='incremental')assert.deepEqual(saved.report.unplanned,[]);
      const target=join(dirname(report),mode+'-'+file);
      writeFileSync(target,saved.bytes);
      result.saves.push({mode,target,sha256:sha(saved.bytes)});
    }
  }finally{book.close()}
  for(const item of result.saves){
    const saved=readFileSync(item.target),parts=unzipSync(saved);
    for(const [name,hash] of Object.entries(keep)){
      // Full compilation canonicalizes the newline after the XML declaration
      // of relationship parts. No differences in the relationships themselves.
      if(item.mode==='full'&&name.endsWith('.rels'))
        assert.equal(strFromU8(parts[name]),strFromU8(original[name]).replace(/\r\n/gu,'\n'),name);
      else assert.equal(sha(parts[name]),hash,name);
    }
    const reopened=open(file,saved,{preview:false});
    try{
      const sheet=reopened.ast().workbook.sheets.find(s=>s.name==='Info');
      assert.equal(read(reopened,'AA60',sheet.id).value,1861);
      assert.equal(inspect(reopened,expected),count);
    }finally{reopened.close()}
  }
  const reject=(part,from,to,reason)=>{
    const xml=strFromU8(original[part]),updated=xml.replace(from,to);
    assert.notEqual(xml,updated);
    const parts={...original,[part]:strToU8(updated)};
    const broken=zipSync(parts,{level:0});
    assert.throws(()=>validateXlsxPackageForSave(new Map(Object.entries(parts))),reason);
    if(part.startsWith('xl/pivotCache/')){
      // An unreadable extension can be carried through untouched for repair.
      // Do not expose it as a successfully resolved model binding.
      const damaged=open(file,broken,{preview:false});
      try{
        const {items}=damaged.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics',limit:100}}).xlsx;
        assert.ok(items.some(r=>r.code==='XLSX_SOURCE_EXTENSION'&&r.partPath===part&&reason.test(r.reason)));
        assert.equal(sha(damaged.serialize()),sha(broken));
      }finally{damaged.close()}
    }else assert.throws(()=>open(file,broken,{preview:false}).close(),reason);
    result.rejected.push({part,from,to,reason:String(reason)});
  };
  const {part,itemCount}=expected.fields[0];
  // The trailing report subtotal is a valid report position, yet has no
  // corresponding cache shared item. Reject it and duplicate ordinals.
  for(const bad of [itemCount,1])
    reject(part,'cachedUniqueName index="0"','cachedUniqueName index="'+bad+'"',/invalid or duplicate cachedUniqueName index/u);
  const [table,dimension]=expected.defaulted[0];
  reject(table,'activeTabTopLevelEntity name="'+dimension+'"','activeTabTopLevelEntity name="[AbsentDimension]"',/entity type/u);
  assert.equal(sha(readFileSync(path)),digest);
  for(const mock of calls)assert.equal(mock.mock.callCount(),0);
  results.push(result);
});
after(()=>writeFileSync(report,JSON.stringify(results,null,2)+'\n'));
