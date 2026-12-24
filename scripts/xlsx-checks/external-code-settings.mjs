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
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {Socket} from 'node:net';
import childProcess from 'node:child_process';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('external-code-settings');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const fixtures=runFiles.fixtures;
const read=file=>readFileSync(join(fixtures,file));
const output=runFiles.reportFile;
const sheetId='workbook:sheet:1',book='xl/workbook.xml',sheet='xl/worksheets/sheet1.xml';
const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main',strict='http://purl.oclc.org/ooxml/spreadsheetml/main';
const root='http://schemas.microsoft.com/office/spreadsheetml/';
const service={id:'{FA53438D-04C0-449E-B49E-183307DE486D}',ns:root+'2023/externalCodeService',
  name:'externalCodeService',kind:'external-code-service'};
const images={id:'{197E6ECD-B69A-414C-8033-1280256DF6DC}',ns:root+'2025/externalCodeService2',
  name:'externalCodeServiceImageAsInput',kind:'external-code-service-image'};
const sources=['xlsx-97-native-worksheet-images.xlsx','xlsx-99-future-functions.xlsx','xlsx-131-excel-authored-sparklines.xlsx'];
const report={inventory:{scanned:0,encrypted:0,matches:[]},originals:[],edits:[],rejections:[],offline:[]};
const probes=[];
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const parse=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const change=(xml,a,b)=>{const result=xml.replace(a,b);assert.notEqual(xml,result,a);return result};
const get=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const feature=k=>k===service.kind||k===images.kind;
const payload=(def,attrs='',prefix='c')=>'<'+prefix+':'+def.name+' xmlns:'+prefix+'="'+def.ns+'"'+attrs+'/>';
const wrap=(def,node,sml=main)=>'<ext xmlns="'+sml+'" uri="'+def.id+'">'+node+'</ext>';
const one=(def,attrs='',sml=main)=>wrap(def,payload(def,attrs),sml);
const add=(z,items,sml=main)=>{
  const origin=strFromU8(z[book]);
  const xml=origin.includes('</extLst>')?change(origin,'</extLst>',items+'</extLst>'):
    change(origin,/<\/(?:x:)?workbook>/,'<extLst xmlns="'+sml+'">'+items+'</extLst>$&');
  return {...z,[book]:strToU8(xml)};
};
function inert(label,fn){
  test(label,t=>{
    const forbid=()=>{throw new Error('offline test forbids execution and networking')};
    const hooks=[t.mock.method(Socket.prototype,'connect',forbid),t.mock.method(globalThis,'fetch',forbid)];
    for(const key of ['spawn','spawnSync','exec','execSync','execFile','execFileSync','fork'])
      hooks.push(t.mock.method(childProcess,key,forbid));
    fn();
    const calls=hooks.reduce((n,h)=>n+h.mock.callCount(),0);
    assert.equal(calls,0);
    report.offline.push({label,calls});
  });
}
function settings(s,expected){
  const catalog=s.ast().workbook.extensions;
  const entries=(catalog.sources?.items??[]).filter(item=>feature(item.kind));
  const all=get(s,'extensions',{limit:100}).items;
  const items=all.filter(item=>feature(item.kind));
  assert.equal(entries.length,expected.length);
  assert.equal(items.length,expected.length);
  for(const [i,[def,attrs]] of expected.entries()){
    const item={kind:def.kind,element:def.name,namespaceUri:def.ns,uri:def.id,partPath:book,relationshipId:'',...attrs};
    assert.deepEqual(entries[i],item);
    assert.deepEqual(items[i],{...item,readOnly:true,execution:'blocked',network:false});
    const offset=all.indexOf(items[i]);
    assert.deepEqual(get(s,'extensions',{offset,limit:1}).items,[items[i]]);
    assert.ok(all.some(v=>v.kind==='namespace'&&v.namespaceUri===def.ns&&v.policy==='blocked-never-execute'));
  }
  assert.ok(!JSON.stringify(all).includes('LOCAL_INERT_SAMPLE'));
}
function exercise(label,bytes,expected,check=()=>{}){
  const original=unzipSync(bytes);
  const xml=strFromU8(original[book]);
  const output={label,sha256:sha(bytes),declarations:expected.map(([d,item])=>({name:d.name,...item})),saves:[]};
  const s=open('offline.xlsx',bytes,{preview:false});
  const verify=(t,z)=>{
    settings(t,expected);
    assert.equal(readCell(t,'AZ99').value,42);
    assert.ok(get(t,'names').items.some(name=>name.name==='LocalRate'));
    for(const path of Object.keys(original).filter(path=>path.startsWith('xl/media/')||path.startsWith('xl/richData/')||path.endsWith('localScripts.xml'))){
      // The full compiler canonicalizes declaration quotes and the case of UTF-8.
      if(path.endsWith('.rels')){
        const data=raw=>strFromU8(raw).replace(/^<\?xml version=["']1\.0["'] encoding=["']utf-8["']\?>/i,'');
        assert.equal(data(z[path]),data(original[path]),path);
      }else assert.deepEqual(z[path],original[path],path);
    }
    check(t,z);
  };
  try{
    settings(s,expected);
    assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(bytes));
    probes.push({label,xml});
    s.apply({kind:'sheet.setTypedCell',sheetId,cell:'AZ99',content:{kind:'number',value:42}});
    s.apply({kind:'workbook.upsertDefinedName',name:'LocalRate',formula:'42'});
    settings(s,expected);
    assert.ok(s.undo());settings(s,expected);
    assert.ok(s.redo());settings(s,expected);
    for(const mode of ['incremental','full']){
      const result=s.compile({mode});
      if(mode==='incremental')assert.deepEqual(result.report.unplanned,[]);
      const z=unzipSync(result.bytes);parse(z);
      const after=strFromU8(z[book]);
      assert.notEqual(after,xml);
      assert.ok(after.includes('LocalRate'));
      for(const [def] of expected){
        const tag=xml.match(new RegExp('<ext [^>]*uri="'+def.id+'"[^>]*>[^]*?<\\/ext>','i'))?.[0];
        assert.ok(tag&&after.includes(tag),'extension should survive workbook edits: '+def.name);
      }
      const t=open('check.xlsx',result.bytes,{preview:false});
      try{verify(t,z)}finally{t.close()}
      output.saves.push({mode,sha256:sha(result.bytes),workbookSha256:sha(z[book])});
      probes.push({label:label+' '+mode,xml:after});
    }
    report.edits.push(output);
  }finally{s.close()}
}
const readCell=(s,cell)=>get(s,'cell',{sheetId,cell}).cell;
const defaults=[service,{autoShow:1,autoShowSpecified:false}];
const imageDefaults=[images,{maxWidth:0,maxHeight:0,maxWidthSpecified:false,maxHeightSpecified:false}];
const serviceAttrs=' autoShow=" +0002 " timeout="4294967295"';
const serviceSpec=[service,{autoShow:2,autoShowSpecified:true,timeout:4294967295}];
const imageAttrs=' maxWidth="0" maxHeight="+1080"';
const imageSpec=[images,{maxWidth:0,maxHeight:1080,maxWidthSpecified:true,maxHeightSpecified:true}];
inert('S-G101 and S-G110 raw workbook inventory',()=>{
  const inv=report.inventory;
  for(const name of readdirSync(fixtures).sort().filter(name=>name.endsWith('.xlsx'))){
    const bytes=read(name);
    if(bytes[0]!==80||bytes[1]!==75){inv.encrypted++;continue}
    const z=unzipSync(bytes),paths=Object.keys(z).filter(p=>p.endsWith('/workbook.xml'));
    assert.equal(paths.length,1,name);
    const source=strFromU8(z[paths[0]]);
    inv.scanned++;
    for(const def of [service,images])if(source.includes(def.ns)||source.includes(def.id))inv.matches.push(name);
  }
  assert.deepEqual(inv.matches,[]);
  for(const file of sources){
    const bytes=read(file),s=open(file,bytes,{preview:false});
    try{settings(s,[]);report.originals.push({file,sha256:sha(bytes)})}finally{s.close()}
  }
});
inert('S-G101 read default and retain disabled PY formula in a future-functions workbook',()=>{
  exercise('99 default',pack(add(unzipSync(read(sources[1])),one(service))),[defaults],s=>{
    const warning=get(s,'diagnostics',{limit:100}).items.find(v=>v.code==='XLSX_PYTHON');
    assert.equal(warning.severity,'ignored');
    assert.equal(readCell(s,warning.cell).providers[0].status,'disabled');
  });
});
inert('S-G110 standalone image parameters leave native images intact',()=>{
  exercise('97 image limits',pack(add(unzipSync(read(sources[0])),one(images,imageAttrs))),[imageSpec]);
});
inert('S-G101 and S-G110 coexist with existing calculation features on a workbook edit',()=>{
  exercise('131 both',pack(add(unzipSync(read(sources[2])),one(images)+one(service,serviceAttrs))),[imageDefaults,serviceSpec]);
});

function sample(strictMode=false){
  const s=blank('offline.xlsx');
  try{
    if(strictMode)s.apply({kind:'document.setConformance',conformance:'strict'});
    return unzipSync(s.save());
  }finally{s.close()}
}
for(const sml of [main,strict])inert('S-G101 S-G110 '+(sml===main?'Transitional':'Strict')+' and inactive Python data',()=>{
  const z=sample(sml===strict);
  const path='xl/entries/localScripts.xml';
  const alter=(p,before,after)=>{z[p]=strToU8(change(strFromU8(z[p]),before,after))};
  alter(sheet,'<sheetData/>','<sheetData><row><c><f>_xlfn._xlws.PY(0,1)</f><v>81</v></c></row></sheetData>');
  alter('[Content_Types].xml','</Types>','<Override PartName="/'+path+'" ContentType="application/vnd.ms-excel.python+xml"/></Types>');
  alter('xl/_rels/workbook.xml.rels','</Relationships>',
    '<Relationship Id="rData" Type="http://schemas.microsoft.com/office/2023/09/relationships/Python" Target="entries/localScripts.xml"/></Relationships>');
  z[path]=strToU8('<python xmlns="'+root+'2023/python"><pythonScripts><pythonScript>'+
    '<code>LOCAL_INERT_SAMPLE</code></pythonScript></pythonScripts></python>');
  const zero=wrap({...service,id:service.id.toLowerCase()},payload(service,' timeout="-0" autoShow="0"','cfg'),sml);
  const max=wrap(images,payload(images,' maxWidth="4294967295"','photo'),sml);
  const options=[service,{autoShow:0,autoShowSpecified:true,timeout:0}];
  const limits=[images,{maxWidth:4294967295,maxHeight:0,maxWidthSpecified:true,maxHeightSpecified:false}];
  exercise('inert script '+(sml===main?'transitional':'strict'),pack(add(z,zero+max,sml)),[options,limits],s=>{
    const py=get(s,'extensions',{limit:100}).items.filter(v=>v.kind.startsWith('python-'));
    assert.equal(py.length,3);
    assert.ok(py.every(v=>v.network===false&&v.execution==='blocked'&&v.readOnly));
    assert.equal(readCell(s,'A1').providers[0].status,'disabled');
  });
});
inert('S-G101 S-G110 unrelated namespace or nested declarations never bind',()=>{
  const z=sample(),foreign={id:'urn:sample:private'};
  const opaque=wrap(foreign,'<v:holder xmlns:v="urn:sample:vendor">'+payload(service)+payload(images)+'</v:holder>');
  const alias=wrap(foreign,payload({...service,ns:'urn:foreign'}));
  exercise('opaque',pack(add(z,opaque+alias)),[],(_s,z)=>{
    assert.ok(strFromU8(z[book]).includes(opaque+alias));
  });
});
for(const def of [service,images])inert(def.name+' must use its own workbook host and unsigned attributes',()=>{
  const primary=def===service?'autoShow':'maxWidth',secondary=def===service?'timeout':'maxHeight';
  const z=sample();
  const valid=one(def);
  function reject(label,items,reason,shape='valid',direct=false){
    const input=direct==='view'?{...z,[book]:strToU8(change(strFromU8(z[book]),'<workbookView activeTab="0"/>',
      '<workbookView activeTab="0"><extLst>'+items+'</extLst></workbookView>'))}:
      direct?{...z,[book]:strToU8(change(strFromU8(z[book]),'</workbook>',items+'</workbook>'))}:add(z,items);
    const xml=strFromU8(input[book]);
    assert.throws(()=>parse(input),err=>{
      assert.match(err.message,reason);
      report.rejections.push({def:def.name,label,reason:err.message});
      return true;
    },label);
    const s=open('bad.xlsx',pack(input),{preview:false});
    try{
      assert.ok(get(s,'diagnostics',{limit:100}).items.some(v=>v.code==='XLSX_SOURCE_EXTENSION'&&v.severity==='error'));
      assert.ok(!get(s,'extensions',{limit:100}).items.some(v=>feature(v.kind)));
    }finally{s.close()}
    probes.push({label:def.name+' '+label,xml,shape,element:def.name});
  }
  for(const key of [primary,secondary]){
    for(const word of ['-1','4294967296','1.5','4e1','','\u00a01'])
      reject(key+'='+word,one(def,' '+key+'="'+word+'"'),/unsignedInt/,'invalid');
  }
  reject('unexpected attribute',one(def,' other="1"'),/unexpected attribute/,'invalid');
  reject('qualified attribute',one(def,' c:'+secondary+'="1"'),/unexpected attribute/,'invalid');
  reject('text content',wrap(def,payload(def).replace('/>','>text</c:'+def.name+'>')),/unexpected text/,'invalid');
  reject('unexpected child',wrap(def,payload(def).replace('/>','><c:other/></c:'+def.name+'>')),/unexpected child/,'invalid');
  reject('wrong URI',valid.replace(def.id,'urn:test:other'),/extension host/);
  reject('no URI',valid.replace(' uri="'+def.id+'"',''),/extension host/);
  reject('swapped URI',valid.replace(def.id,def===service?images.id:service.id),/extension host/);
  reject('empty',wrap(def,''),/extension host/,'empty');
  reject('second child',wrap(def,payload(def)+payload(def)),/extension host/,'two');
  reject('wrong namespace',valid.replace(def.ns,'urn:private'),/extension host/,'wrong-namespace');
  reject('duplicate',valid+valid,/extension host/);
  reject('duplicate lists','<extLst/>'+'<extLst>'+valid+'</extLst>',/extension host/,'valid',true);
  reject('view host',valid,/extension host/,'direct','view');
  reject('direct',payload(def),/extension host/,'direct',true);
  reject('not wrapped in ext',payload(def),/extension host/,'direct');
});

test('S-G101 §5.38 and S-G110 §5.44 declarations and single-child types',()=>{
  const code=String.raw`
import hashlib,json,re,sys
from pathlib import Path
from lxml import etree as et
from copy import deepcopy
base=Path(sys.argv[1]).resolve()
source=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in source
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',source.decode(),flags=re.S)
xsd='http://www.w3.org/2001/XMLSchema'
parser=et.XMLParser(resolve_entities=False,no_network=True)
checks={}
summary={'sourceSha256':hashlib.sha256(source).hexdigest(),'declarations':{}}
prefix='http://schemas.microsoft.com/office/spreadsheetml/'
for element,suffix in [('externalCodeService','2023/externalCodeService'),('externalCodeServiceImageAsInput','2025/externalCodeService2')]:
 uri=prefix+suffix
 raw=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 schema=et.fromstring(raw.encode(),parser)
 single=et.XMLSchema(schema)
 # CT_*Ext is a named complex type. The probe exposes it without changing its sequence.
 wrapperType='CT_'+element[0].upper()+element[1:]+'Ext'
 et.SubElement(schema,'{'+xsd+'}element',name='probe',type=wrapperType)
 checks[element]=(uri,single,et.XMLSchema(schema))
 summary['declarations'][element]={'global':{'valid':0,'invalid':0},'wrapper':{'valid':0,'invalid':0}}
for item in json.load(sys.stdin):
 wb=et.fromstring(item['xml'].encode(),parser)
 x=et.QName(wb).namespace
 exts=wb.findall('{'+x+'}extLst/{'+x+'}ext')
 target=item.get('element')
 for name,(uri,single,wrapper) in checks.items():
  if target and target!=name:continue
  shape=item.get('shape','valid')
  key='{'+uri+'}'+name
  hits=[]
  for ext in exts:
   if ext.find(key) is None and not (target and shape in ['wrong-namespace','empty']):continue
   parent=et.Element('{'+uri+'}probe')
   for child in ext:
    parent.append(deepcopy(child))
    if child.tag==key:
     ok=single.validate(child)
     assert ok==(shape!='invalid'),(item['label'],single.error_log)
     summary['declarations'][name]['global']['valid' if ok else 'invalid']+=1
   ok=wrapper.validate(parent)
   assert ok==(shape not in ['invalid','two','wrong-namespace','empty']),(item['label'],wrapper.error_log)
   summary['declarations'][name]['wrapper']['valid' if ok else 'invalid']+=1
   hits.append(ok)
  if target and shape!='direct':assert hits,item['label']
print(json.dumps(summary))
`;
  const proc=childProcess.spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',
    ['-c',code,runFiles.schema],{input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
  for(const decl of Object.values(report.schema.declarations)){
    for(const type of Object.values(decl))assert.ok(type.valid&&type.invalid);
  }
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
