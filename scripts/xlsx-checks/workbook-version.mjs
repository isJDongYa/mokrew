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
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('workbook-version');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const fixtures=runFiles.fixtures;
const output=runFiles.reportFile,path=runFiles.schema;
const read=file=>readFileSync(join(fixtures,file));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const part=z=>{
  const paths=Object.keys(z).filter(p=>p.endsWith('/workbook.xml'));
  assert.equal(paths.length,1);
  return paths[0];
};
const kind='workbook-compatibility-version',uri='{D14903EA-33C4-47F7-8F05-3474C54BE107}';
const ns='http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion';
const strict='http://purl.oclc.org/ooxml/spreadsheetml/main',main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const parse=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const data=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const report={inventory:{parts:{},nonZip:0,matches:[]},originals:[],edits:[],rejections:[]},probes=[];
const version=(attrs='',prefix='v')=>'<'+prefix+':version xmlns:'+prefix+'="'+ns+'"'+attrs+'/>';
const ext=(value,space=main,id=uri)=>'<ext xmlns="'+space+'" uri="'+id+'">'+value+'</ext>';
const inject=(z,fragment,direct=false)=>{
  const book=part(z),before=strFromU8(z[book]),space=before.includes(strict)?strict:main;
  const after=before.includes('</extLst>')?before.replace('</extLst>',fragment+'</extLst>'):
    before.replace(/<\/(?:x:)?workbook>/,(direct?fragment:'<extLst xmlns="'+space+'">'+fragment+'</extLst>')+'$&');
  assert.notEqual(after,before);
  return {...z,[book]:strToU8(after)};
};
const strictFile='xlsx-36-strict-gate-ledger.xlsx',other='xlsx-99-future-functions.xlsx',existing='xlsx-131-excel-authored-sparklines.xlsx';
test('S-G107 workbook inventory and original agent reads',()=>{
  const inv=report.inventory;
  for(const file of readdirSync(fixtures).sort().filter(f=>f.endsWith('.xlsx'))){
    const bytes=read(file);
    if(bytes[0]!==80||bytes[1]!==75){inv.nonZip++;continue}
    const z=unzipSync(bytes),p=part(z),xml=strFromU8(z[p]);
    inv.parts[p]=(inv.parts[p]??0)+1;
    if(xml.includes(ns)||xml.toUpperCase().includes(uri))inv.matches.push(file);
    if(![strictFile,other,existing].includes(file))continue;
    const s=open(file,bytes,{preview:false});
    try{
      assert.ok(!data(s,'extensions',{limit:100}).items.some(row=>row.kind===kind));
      report.originals.push({file,sha256:sha(bytes)});
    }finally{s.close()}
  }
  assert.equal(report.originals.length,3);
  assert.deepEqual(inv.matches,[]);
});
const cases=[
  [other,'implicit','',{warnBelowVersion:0,warnBelowVersionSpecified:false}],
  [strictFile,'warn only',' warnBelowVersion=" +0003 "',{warnBelowVersion:3,warnBelowVersionSpecified:true}],
  [strictFile,'equal',' warnBelowVersion="0" setVersion="-0"',{warnBelowVersion:0,warnBelowVersionSpecified:true,setVersion:0}],
  [existing,'upper',' warnBelowVersion="1" setVersion="4294967295"',{warnBelowVersion:1,warnBelowVersionSpecified:true,setVersion:4294967295}],
  [other,'set only',' setVersion="2"',{warnBelowVersion:0,warnBelowVersionSpecified:false,setVersion:2}],
  [existing,'foreign',null],
];
for(const [file,label,attrs,settings] of cases)test('S-G107 '+label,()=>{
  const z=unzipSync(read(file)),book=part(z);
  const fragment=attrs===null?
    ext('<a:private xmlns:a="urn:sample">'+version()+'</a:private>',main,'urn:vendor')+
    ext(version().replace(ns,'urn:foreign'),main,'urn:other'):
    ext(version(attrs,label==='equal'?'other':'v'),file===strictFile?strict:main,label==='upper'?uri.toLowerCase():uri);
  const parts=inject(z,fragment);
  const bytes=pack(parts),record={label,file,book,sha256:sha(bytes),settings,saves:[]};
  const s=open(file,bytes,{preview:false});
  const check=t=>{
    const full=data(t,'extensions',{limit:100}).items;
    const rows=full.filter(item=>item.kind===kind);
    const expected=settings?[{kind,uri,namespaceUri:ns,element:'version',partPath:book,relationshipId:'',...settings}]:[];
    assert.deepEqual((t.ast().workbook.extensions.sources?.items??[]).filter(row=>row.kind===kind),expected);
    assert.deepEqual(rows,expected.map(item=>({...item,network:false,execution:'blocked',readOnly:true})));
    if(settings){
      assert.ok(full.some(item=>item.kind==='namespace'&&item.namespaceUri===ns));
      assert.deepEqual(data(t,'extensions',{offset:full.indexOf(rows[0]),limit:1}).items,rows);
    }
  };
  try{
    check(s);
    assert.deepEqual(Buffer.from(s.serialize()),bytes);
    probes.push({xml:strFromU8(parts[book])});
    const sheetId='workbook:sheet:1',cell='AZ99';
    s.apply({kind:'sheet.setTypedCell',sheetId,cell,content:{kind:'number',value:44}});
    s.apply({kind:'workbook.upsertDefinedName',name:'VersionProbe',formula:'44'});
    check(s);
    assert.ok(s.undo());check(s);
    assert.ok(s.redo());check(s);
    for(const mode of ['incremental','full']){
      const result=s.compile({mode});
      if(mode==='incremental')assert.deepEqual(result.report.unplanned,[]);
      const saved=unzipSync(result.bytes),xml=strFromU8(saved[book]);
      parse(saved);
      assert.ok(xml.includes('VersionProbe')&&xml.includes(fragment));
      probes.push({xml});
      const t=open(file,result.bytes,{preview:false});
      try{
        check(t);
        assert.equal(data(t,'cell',{sheetId,cell}).cell.value,44);
        assert.ok(data(t,'names').items.some(n=>n.name==='VersionProbe'));
      }finally{t.close()}
      record.saves.push({mode,sha256:sha(result.bytes),workbookSha256:sha(saved[book])});
    }
    report.edits.push(record);
  }finally{s.close()}
});
test('S-G107 invalid value, ordering, host and cardinality',()=>{
  const source=unzipSync(read(other)),valid=ext(version());
  function reject(label,raw,reason,shape='valid',direct=false){
    const z=inject(source,raw,direct);
    const xml=strFromU8(z[part(z)]);
    assert.throws(()=>parse(z),error=>{
      assert.match(error.message,reason);
      report.rejections.push({label,reason:error.message});return true;
    });
    const s=open(other,pack(z),{preview:false});
    try{
      assert.ok(data(s,'diagnostics',{limit:100}).items.some(item=>item.code==='XLSX_SOURCE_EXTENSION'&&item.severity==='error'));
      assert.ok(!data(s,'extensions',{limit:100}).items.some(row=>row.kind===kind));
    }finally{s.close()}
    probes.push({label,xml,shape});
  }
  for(const key of ['warnBelowVersion','setVersion'])for(const word of ['-1','4294967296','','1e0','3.1','\u00a01'])
    reject(key+'='+word,ext(version(' '+key+'="'+word+'"')),/unsignedInt/,'invalid');
  reject('below threshold',ext(version(' setVersion="1" warnBelowVersion="2"')),/must not be below/);
  reject('unknown attr',ext(version(' version="1"')),/unexpected attribute/,'invalid');
  reject('qualified attr',ext(version(' v:setVersion="1"')),/unexpected attribute/,'invalid');
  reject('text',ext(version().replace('/>','>x</v:version>')),/unexpected text/,'invalid');
  reject('child',ext(version().replace('/>','><v:name/></v:version>')),/unexpected child/,'invalid');
  reject('duplicate',valid+valid,/extension host/);
  reject('missing URI',valid.replace(' uri="'+uri+'"',''),/extension host/);
  reject('wrong URI',valid.replace(uri,'urn:private'),/extension host/);
  reject('wrong namespace',valid.replace(ns,'urn:private'),/extension host/,'bad wrapper');
  reject('no payload',ext(''),/extension host/,'bad wrapper');
  reject('two children',ext(version()+version()),/extension host/,'bad wrapper');
  reject('unwrapped',version(),/extension host/,'direct',true);
  reject('missing ext',version(),/extension host/,'direct');
});
if(path)test('S-G107 §5.42 XSD and workbook extension type',()=>{
  const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',String.raw`
import hashlib,json,re,sys
from pathlib import Path
from lxml import etree as et
from copy import deepcopy
source=(Path(sys.argv[1])/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in source
ms=source.decode().replace('workbookCompatibility\nVersion','workbookCompatibilityVersion')
uri=sys.argv[2]
raw=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
parser=et.XMLParser(resolve_entities=False,no_network=True)
schema=et.fromstring(raw.encode(),parser)
single=et.XMLSchema(schema)
et.SubElement(schema,'{http://www.w3.org/2001/XMLSchema}element',name='probe',type='CT_WorkbookCompatibilityVersionExt')
wrapper=et.XMLSchema(schema)
summary={'sourceSha256':hashlib.sha256(source).hexdigest(),'global':[0,0],'wrapper':[0,0]}
for item in json.load(sys.stdin):
 wb=et.fromstring(item['xml'].encode(),parser)
 x=et.QName(wb).namespace
 shape=item.get('shape','valid')
 for ext in wb.findall('{'+x+'}extLst/{'+x+'}ext'):
  if ext.find('{'+uri+'}version') is None and shape!='bad wrapper':continue
  parent=et.Element('{'+uri+'}probe')
  for child in ext:
   parent.append(deepcopy(child))
   if child.tag=='{'+uri+'}version':
    ok=single.validate(child)
    assert ok==(shape!='invalid'),(item.get('label'),single.error_log)
    summary['global'][int(not ok)]+=1
  ok=wrapper.validate(parent)
  assert ok==(shape not in ['invalid','bad wrapper']),(item.get('label'),wrapper.error_log)
  summary['wrapper'][int(not ok)]+=1
print(json.dumps(summary))
`,path,ns],{input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  report.schema=JSON.parse(result.stdout);
  for(const key of ['global','wrapper'])assert.ok(report.schema[key].every(n=>n>0));
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
