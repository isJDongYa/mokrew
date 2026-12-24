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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck, xlsxReference } from '../xlsx-session.mjs';
// [MS-XLSX] §§2.2.4.6, 2.2.4.10, 2.4.20, 2.4.22, 2.6.33, 2.6.35.
// Probe published declarations independently. Build mutations only on in-memory copies.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {strFromU8 as text,unzipSync,zipSync} from 'fflate';
import {source,assembleWorkbookReport,replaceReportXml as change,reportParts,reportExtensions} from '../xlsx-workbook-report-fixture.mjs';

const runFiles=xlsxSchemaCheck('cache-table-extensions');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const fx=runFiles.fixtures,output=runFiles.reportFile,slicerDir=xlsxReference('slicers');
const schemas=runFiles.schema;
const hash=v=>createHash('sha256').update(v).digest('hex');
const pack=z=>zipSync(z,{mtime:new Date(2026,11,16)});
const check=z=>validate(new Map(Object.entries(z)));
const agent=(s,scope,props={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...props}}).xlsx;
const summary={originals:[],derived:[],saves:[],rejected:[],commands:[]},samples=[];
const copy=(t,data)=>{
  const s=open('metadata.xlsx',data instanceof Uint8Array?data:pack(data),{preview:false});
  t.after(()=>s.close());
  return s;
};
function probe(code,args,input) {
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,...args],
    {input:JSON.stringify(input),encoding:'utf8',maxBuffer:16<<20});
  assert.equal(proc.status,0,proc.stderr);
  return JSON.parse(proc.stdout);
}

const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const owner={table:'{504A1906-F514-4F6F-8877-14C23A59335A}',pivotCacheDefinition:'{725AE2AE-9491-48BE-B2B4-4EB974FC3084}'};
const shipment='xl/pivotCache/shipment-cache.xml',calendar='xl/pivotCache/calendar-cache.xml';
const harbor='xl/pivotCache/echoInkCache1.xml',soundings='xl/tables/soundings.xml';
const originalTable=unzipSync(readFileSync(resolve(fx,'xlsx-67-soundings-extension-register.xlsx')));
const originalPivot=unzipSync(readFileSync(resolve(fx,source)));
const pivotBook='xlsx-121-harbor-pivot-slicers.xlsx';
const standalone=unzipSync(readFileSync(resolve(fx,pivotBook)));
const first='workbook:sheet:1',second='workbook:sheet:2';
const flags=['slicerData','supportSubqueryNonVisual','supportSubqueryCalcMem','supportAddCalcMems'];
const alt=['altText','altTextSummary'];
const fixtureList=probe(String.raw`
import json,sys,zipfile
from pathlib import Path
from lxml import etree as et
ns=sys.argv[2]
tags=['{'+ns+'}'+k for k in ['table','pivotCacheDefinition']]
parser=et.XMLParser(resolve_entities=False,no_network=True)
hits=[]
skipped=[]
paths=sorted(Path(sys.argv[1]).glob('*.xlsx'))
for file in paths:
 if not zipfile.is_zipfile(file):
  skipped.append(file.name)
  continue
 with zipfile.ZipFile(file) as z:
  for part in z.namelist():
   if not part.endswith('.xml'):continue
   xml=z.read(part)
   if ns.encode() not in xml:continue
   doc=et.fromstring(xml,parser)
   for el in doc.iter(*tags):
    hits.append(dict(file=file.name,part=part,kind=et.QName(el).localname,attributes=dict(el.attrib)))
print(json.dumps(dict(count=len(paths),notZip=skipped,hits=hits)))
`,[fx,x14]);
summary.inventory=fixtureList;
const byName=Object.groupBy(fixtureList.hits,h=>h.file);
const assertData=(s,cell)=>{
  const {sheetId}=cell;
  assert.equal(agent(s,'cell',{sheetId,cell:'AZ99'}).cell.value,27);
};
function touch(s){
  const id=s.ast().worksheets.keys().next().value;
  assert.ok(!s.ast().worksheets.get(id).cells.some(cell=>cell.reference==='AZ99'));
  s.apply({kind:'sheet.setCell',sheet:id,cell:'AZ99',value:27});
  assertData(s,{sheetId:id});
  return t=>assertData(t,{sheetId:id});
}
function schema(z,part,tag,valid=true) {
  samples.push({part,xml:text(z[part]),tag,valid});
}
function round(s,label,parts,verify,stable={}){

  verify(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const z=unzipSync(bytes);
    check(z);
    for(const [path,before] of Object.entries(stable))assert.deepEqual(z[path],before,path);
    const reopened=open('again.xlsx',bytes,{preview:false});
    try{
      verify(reopened,z);
      for(const part of parts)schema(z,part,label+' '+mode);
      summary.saves.push({label,mode,parts:Object.fromEntries(parts.map(p=>[p,hash(z[p])]))});
    }finally{reopened.close()}
  }
}
function agentCaches(s){
  const rows=[];
  let offset=0;
  for(let i=0;i<1000;i++){
    const page=agent(s,'extensions',{limit:1,offset});
    assert.ok(page.items.length<=1);
    rows.push(...page.items);
    if(page.nextOffset===undefined)return rows.filter(r=>r.kind==='pivot-cache-extension');
    assert.ok(page.nextOffset>offset);
    offset=page.nextOffset;
  }
  assert.fail('Unbounded extension pagination');
}
function cache(s,part,extensionCacheId,active=[],base){
  const sources=s.ast().workbook.advancedData.pivotCacheDefinitions.filter(c=>c.partPath===part);
  assert.equal(sources.length,1);
  const c=sources[0];
  if(base!==undefined)assert.equal(c.cacheId,base);
  assert.equal(c.extensionCacheId,extensionCacheId);
  const rows=agentCaches(s).filter(r=>r.partPath===part);
  assert.equal(rows.length,1);
  const r=rows[0];
  assert.equal(r.cacheId,c.cacheId);
  assert.equal(r.relationshipId,c.relationshipId);
  assert.equal(r.extensionCacheId,extensionCacheId);
  assert.equal(r.readOnly,true);
  for(const key of flags){
    assert.equal(c[key],active.includes(key),part+' '+key);
    assert.equal(r[key],c[key]);
  }
  return r;
}
const model=s=>s.ast().worksheets.get(first).tables.find(t=>t.partPath===soundings);
function table(s,expected,has=true) {
  const a=model(s),b=agent(s,'tables',{sheetId:first}).items.find(t=>t.id===a.id);
  assert.equal(b.partPath,soundings);
  assert.equal(b.name,a.name);
  assert.equal(b.range,a.range);
  for(const item of [a,b])assert.equal(Boolean(item.hasAlternativeTextExtension),has);
  for(const key of alt){
    const value=expected[key];
    assert.equal(a[key],value);
    assert.equal(b[key+'Length'],value===undefined?undefined:Array.from(value).length);
    if(value!==undefined&&value.length>1024){
      assert.ok(b[key].endsWith('…')&&b[key].length<=1025);
      assert.ok(value.startsWith(b[key].slice(0,-1)));
      assert.ok(b[key].isWellFormed());
    }else assert.equal(b[key],value);
  }
}
const update=(s,fields)=>s.apply({kind:'sheet.updateTable',sheetId:first,tableId:model(s).id,...fields});
test('S-G020 and S-G022 published fixture inventory',()=>{
  const files=Object.keys(byName);
  for(const id of [63,67,71,80,101,121])assert.ok(files.some(n=>n.startsWith('xlsx-'+id+'-')));
  assert.equal(fixtureList.hits.filter(h=>h.kind==='pivotCacheDefinition').length,7);
  assert.equal(fixtureList.hits.filter(h=>h.kind==='table').length,2);
});
for(const [file,hits] of Object.entries(byName))test('Original, AST, paged agent and two saves / '+file,t=>{
  const bytes=readFileSync(resolve(fx,file)),z=unzipSync(bytes),s=copy(t,bytes);
  const stable={},parts=hits.map(h=>h.part);
  const verify=u=>{
    for(const {part,kind,attributes} of hits){
      if(kind==='table')table(u,attributes);
      else cache(u,part,Number(attributes.pivotCacheId),[],part===shipment?901:part===calendar?902:1);
    }
  };
  for(const p of parts){
    stable[p]=z[p];
    schema(z,p,file);
  }
  verify(s);
  const saved=touch(s);
  round(s,file,parts,u=>{verify(u);saved(u)},stable);
  summary.originals.push({file,sha256:hash(bytes),parts});
});
for(const file of ['M07-W-source.xlsx','M07-pivot.xlsx'])test('Archived slicer handoff / '+file,t=>{
  const bytes=readFileSync(resolve(slicerDir,file)),z=unzipSync(bytes),s=copy(t,bytes);
  const [definition]=s.ast().workbook.advancedData.pivotCacheDefinitions;
  const path=definition.partPath;
  const verify=u=>{
    cache(u,path,1,[],file==='M07-W-source.xlsx'?0:1);
    const {slicers}=u.ast().workbook.advancedData.pivotLinks;
    assert.equal(slicers.length,2);
    assert.ok(slicers.every(item=>item.extensionCacheId===1));
  };
  verify(s);
  schema(z,path,file);
  const saved=touch(s);
  round(s,file,[path],u=>{verify(u);saved(u)},{[path]:z[path]});
  summary.originals.push({file,sha256:hash(bytes),parts:[path],archived:true});
});

const extra='<ext uri="{20000000-A8F6-499F-8CEB-49923694A8F7}"><custom:record xmlns:custom="urn:opaque" value="hold">'+
  '<local:table xmlns:local="'+x14+'" altText="unrelated"/></custom:record></ext>';
const makeDerived=(name,z,parts)=>{
  check(z);
  const manifest={label:name,parts:{}};
  for(const p of parts){
    manifest.parts[p]=hash(z[p]);
    schema(z,p,name);
  }
  summary.derived.push(manifest);
  return z;
};
const marker=(attr='')=>'<ext uri=" '+owner.pivotCacheDefinition+' "><p:pivotCacheDefinition xmlns:p="'+x14+'"'+attr+'/></ext>';
function decorate(attr,privateInfo=''){
  return change(standalone,harbor,'</pivotCacheDefinition>','<extLst>'+privateInfo+marker(attr)+'</extLst></pivotCacheDefinition>');
}
for(const id of [undefined,0,1,4294967295])test('S-G020 / create slicer against optional ID '+id,t=>{
  const name='Insert slicer from '+id;
  const attr=id===undefined?'':(' pivotCacheId="'+(id===1?' +0001 ':id)+'"');
  const z=makeDerived(name,decorate(attr+' supportSubqueryCalcMem="true" supportSubqueryNonVisual="0" supportAddCalcMems=" 1 "',extra),[harbor]);
  const s=copy(t,z);
  const verify=(u,linked)=>{
    const resolved=linked?id||1:id;
    cache(u,harbor,resolved,['supportSubqueryCalcMem','supportAddCalcMems'],1);
    const {pivotLinks}=u.ast().workbook.advancedData;
    assert.equal(pivotLinks.slicers.length,linked?1:0);
    if(linked)assert.equal(pivotLinks.slicers[0].extensionCacheId,resolved);
  };
  verify(s,false);
  const {pivotId}=s.readWorkbookView({view:'pivotSlicerOptions',sheetId:second,cell:'A3'});
  assert.ok(s.apply({kind:'sheet.insertPivotSlicer',sheetId:second,pivotId,field:0,cell:'D3',caption:'Harbor location'}).changed);
  verify(s,true);
  assert.ok(s.undo());verify(s,false);
  assert.ok(s.redo());verify(s,true);
  round(s,name,[harbor],(u,parts)=>{
    verify(u,true);
    if(parts)assert.ok(text(parts[harbor]).includes('value="hold"'));
  });
});

const {olap,cube}=reportParts;
const external=assembleWorkbookReport(originalPivot);
test('S-G020 / OLAP slicer and a separate workbook report, all boolean flags',t=>{
  const label='Separate report and slicer inputs';
  const z=makeDerived(label,change(external,olap,'slicerData="1"',
    'slicerData="true" supportSubqueryCalcMem="1" supportAddCalcMems="true" supportSubqueryNonVisual="true"'),[olap,cube]);
  const s=copy(t,z);
  const verify=u=>{
    cache(u,olap,9103,flags,903);
    cache(u,cube,9104,[],904);
    const {pivotCacheDefinitions,pivotLinks}=u.ast().workbook.advancedData;
    assert.deepEqual(pivotCacheDefinitions.find(c=>c.partPath===cube).cacheIdVersion,{supported:5,created:6});
    assert.ok(pivotLinks.slicers.some(r=>r.kind==='olap'&&r.extensionCacheId===9103));
  };
  verify(s);
  const saved=touch(s);
  round(s,label,[olap,cube],u=>{verify(u);saved(u)},{[olap]:z[olap],[cube]:z[cube]});
});

const lexical='Test _x0041_ & <书> "\\字"\r\n\t\u0000\u0001 🚢';
for(const file of ['xlsx-67-soundings-extension-register.xlsx','xlsx-101-harbor-linked-intake.xlsx'])test('S-G022 / edit original, clear one or both fields, recreate / '+file,t=>{
  const s=copy(t,readFileSync(resolve(fx,file)));
  const {name,altTextSummary}=model(s);
  assert.ok(update(s,{altText:lexical}).changed);
  round(s,file+' text',[soundings],(u,z)=>{
    table(u,{altText:lexical,altTextSummary});
    if(z)for(const phrase of ['_x005F_x0041_','_x000D_','_x000A_','_x0009_','_x0000_','_x0001_'])assert.ok(text(z[soundings]).includes(phrase),phrase);
  });
  assert.ok(update(s,{altTextSummary:null}).changed);
  round(s,file+' remove summary',[soundings],u=>table(u,{altText:lexical}));
  s.undo();table(s,{altText:lexical,altTextSummary});
  s.redo();table(s,{altText:lexical});
  update(s,{altText:null});
  round(s,file+' remove both',[soundings],(u,z)=>{
    table(u,{},false);
    if(z)assert.ok(!text(z[soundings]).includes('<extLst'));
  });
  const fields={altText:'',altTextSummary:'Value & code'};
  update(s,{...fields,name:name+'Next'});
  round(s,file+' recreate and rename',[soundings],u=>{
    table(u,fields);assert.equal(model(u).name,name+'Next');
  });
});

test('S-G022 / URI case, alias, opaque neighbor and no optional attributes',t=>{
  let changed=change(originalTable,soundings,owner.table,' '+owner.table.toLowerCase()+' ');
  changed=change(changed,soundings,/<x14:table [^>]*\/>/,'<z:table xmlns:z="'+x14+'"/>');
  changed=change(changed,soundings,'<extLst>','<extLst>'+extra);
  const s=copy(t,makeDerived('Opaque sibling',changed,[soundings]));
  table(s,{});
  for(const edit of [{altText:'Visible'},{altText:null},{altTextSummary:'Recreated'}]){
    assert.ok(update(s,edit).changed);
    const clear=edit.altText===null;
    round(s,'Opaque sibling / '+JSON.stringify(edit),[soundings],(u,z)=>{
      table(u,clear?{}:edit,!clear);
      if(z){
        const body=text(z[soundings]);
        assert.ok(body.includes('value="hold"')&&body.includes('altText="unrelated"'));
        assert.equal(body.toUpperCase().split(owner.table).length,clear?1:2);
      }
    });
  }
});

test('S-G022 / 25000 and 50000 Unicode scalars, UTF-16 preview boundary, atomic rejection',t=>{
  const s=copy(t,originalTable);
  const fields={altText:'文'.repeat(1023)+'🛟'+'Z'.repeat(23976),altTextSummary:'🚢'.repeat(50000)};
  assert.ok(update(s,fields).changed);
  round(s,'Maximum alternate text lengths',[soundings],u=>table(u,fields));
  const originalState=s.state().revision;
  for(const [label,edit,reason] of [
    ['description 25001',{altText:fields.altText+'X'},/altText is too long/],
    ['summary 50001',{altText:null,altTextSummary:fields.altTextSummary+'X'},/altTextSummary is too long/],
    ['summary not a string',{altText:'Replace',altTextSummary:true},/string or null/],
    ['invalid UTF-16',{altText:'\ud800'},/UTF-16/],
    ['invalid grouped change',{name:'ChangedTable',altText:'X'.repeat(25001)},/altText is too long/],
  ]){
    assert.throws(()=>update(s,edit),reason);
    assert.equal(s.state().revision,originalState);
    assert.equal(model(s).name,'SoundingsReadings');
    table(s,fields);
    summary.commands.push({label,rejected:true});
  }
  round(s,'Failed calls preserve prior fields',[soundings],u=>table(u,fields));
});

function reject(label,z,path,reason,xsd){
  assert.throws(()=>check(z),error=>{
    assert.match(error.message,reason,label+': '+error.message);
    summary.rejected.push({label,path,reason:error.message});
    return true;
  });
  if(xsd!==undefined)schema(z,path,label,xsd);
}

for(const [key,p,z] of [['table',soundings,originalTable],['pivotCacheDefinition',shipment,originalPivot]]){
  test(key+' / exact owner, URI, payload and wrapper',()=>{
    const wrapper=text(z[p]).match(/<ext uri="[^"]+"><x14:[^>]*\/><\/ext>/u)[0];
    const node=wrapper.slice(wrapper.indexOf('>')+1,-6);
    const bad=(label,from,to,pattern=/misplaced or repeated/,xsd)=>reject(key+' '+label,change(z,p,from,to),p,pattern,xsd);
    bad('wrong URI',owner[key],'{13BD50C5-6C6D-427C-8700-5102B7E39C44}');
    bad('missing URI',' uri="'+owner[key]+'"','');
    bad('wrong namespace',x14,'urn:not-x14');
    bad('multiple payloads',node,node+node);
    bad('duplicate ext',wrapper,wrapper+wrapper);
    bad('misplaced element',wrapper,node);
    bad('wrong QName',node,node.replace('x14:'+key,'x14:other'));
    bad('unknown attribute',node,node.replace('/>',' unexpected="1"/>'),/unexpected attribute/,false);
    bad('qualified attribute',node,node.replace('/>',' x14:slicerData="1"/>'),/unexpected attribute/,false);
    bad('child',node,node.replace('/>','><extra/></x14:'+key+'>'),/unexpected child/,false);
    bad('text',node,node.replace('/>','>bad</x14:'+key+'>'),/unexpected text/,false);
    const moved=change(z,p,wrapper,'');
    const end=key==='table'?'<tableColumn id="1" name="Station"/>':'</cacheSource>';
    const nested=(key==='table'?end.slice(0,-2)+'>':'')+'<extLst>'+wrapper+'</extLst>'+(key==='table'?'</tableColumn>':end);
    reject(key+' child-owned extension',change(moved,p,end,nested),p,/misplaced or repeated/);
    bad('ext text',node,'bad'+node,/unexpected text|Character content/,'host');
    bad('ext attribute',wrapper,wrapper.replace('<ext ','<ext extra="1" '),/unexpected attribute|attribute 'extra'/,'host');
    bad('extLst text',wrapper,'bad'+wrapper,/unexpected text|Character content/,'host');
    bad('extLst attribute','<extLst>'+wrapper,'<extLst extra="1">'+wrapper,/unexpected attribute|attribute 'extra'/,'host');
  });
}
test('S-G020 / boolean lexical space, unsignedInt, cache identity and foreign keys',()=>{
  const bad=(name,value)=>reject('Invalid '+name+'='+value,decorate(' '+name+'="'+value+'"'),harbor,
    new RegExp('invalid '+name),false);
  for(const v of ['-1','4294967296','1.0','1e1',''])bad('pivotCacheId',v);
  for(const flag of flags)bad(flag,'yes');
  for(const id of [0,77,902,undefined]){
    reject('Dangling ordinary slicer '+id,change(originalPivot,shipment,'pivotCacheId="9101"',id===undefined?'':'pivotCacheId="'+id+'"'),
      shipment,/invalid pivotCacheId/);
  }
  reject('Duplicate extended cache ID',change(originalPivot,shipment,'pivotCacheId="9101"','pivotCacheId="9102"'),
    shipment,/ambiguous extension cache ID/);
  for(const value of ['slicerData="false"',''])reject('OLAP slicer requires true '+value,change(external,olap,'slicerData="1"',value),
    olap,/slicerData/);
  reject('Report group flag',change(external,cube,'slicerData="0"','slicerData="1"'),cube,/slicerData/);
  const {versions,marker}=reportExtensions;
  reject('ID version before marker',change(external,cube,marker+versions,versions+marker),cube,/must follow/);
  for(const value of ['pivotCacheId="0"',''])reject('Version requires ID '+value,change(external,cube,'pivotCacheId="9104"',value),
    cube,/must follow/);
});
test('S-G022 / enforce character limits after decoding and reject orphan surrogates',()=>{
  for(const [name,size] of [['altText',25000],['altTextSummary',50000]]){
    const from=new RegExp(name+'="[^"]*"');
    const invalid=value=>change(originalTable,soundings,from,name+'="'+value+'"');
    reject(name+' limit + 1',invalid('X'.repeat(size)+'_x0042_'),soundings,new RegExp(name+' is too long'));
    reject(name+' orphan surrogate',invalid('A_xDFFF_'),soundings,/Invalid UTF-16/);
  }
});

test('Independent ECMA-376 §A.2 hosts and MS-XLSX §5.4 extension declarations',()=>{
  summary.schema=probe(String.raw`
from pathlib import Path
from lxml import etree as et
import sys,re,json,hashlib,copy
base=Path(sys.argv[1]).resolve()
doc=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+','',doc.decode(),flags=re.S)
xs='http://www.w3.org/2001/XMLSchema'
main='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
uri=sys.argv[2]
parser=et.XMLParser(no_network=True,resolve_entities=False)
digest=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
sml=base/'schema4'/'sml.xsd'
shared=base/'schema4'/'shared-commonSimpleTypes.xsd'
host=et.XMLSchema(et.parse(str(sml),parser))
def schema(ns):
 return et.Element('{'+xs+'}schema',nsmap={'xsd':xs,None:ns,'x':main},targetNamespace=ns,elementFormDefault='qualified')
# §5.4 imports ST_Xstring via xlbasictypes.xsd in the SML namespace.
# The public ECMA archive puts that same string type in sharedTypes.
alias=schema(main)
for k in et.parse(str(shared),parser).getroot():
 if k.get('name')=='ST_Xstring':alias.append(copy.deepcopy(k))
assert len(alias)==1
class Resolver(et.Resolver):
 def resolve(self,url,pub,ctx):
  if url!='xlbasictypes.xsd':raise ValueError(url)
  return self.resolve_string(et.tostring(alias),ctx)
parser.resolvers.add(Resolver())
body=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
fragment=schema(uri)
et.SubElement(fragment,'{'+xs+'}import',namespace=main,schemaLocation='xlbasictypes.xsd')
for declaration in et.fromstring(body.encode(),parser):
 if declaration.get('name') in {'table','pivotCacheDefinition','CT_Table','CT_PivotCacheDefinition'}:
  fragment.append(copy.deepcopy(declaration))
assert len(fragment)==5
x14=et.XMLSchema(et.fromstring(et.tostring(fragment),parser))
stats={}
for case in json.load(sys.stdin):
 root=et.fromstring(case['xml'].encode(),parser)
 key=et.QName(root).localname
 assert key in ('pivotCacheDefinition','table')
 record=stats.setdefault(key,dict(hostPass=0,hostReject=0,extensionPass=0,extensionReject=0,removed=0))
 ok=host.validate(root)
 assert ok==(case['valid']!='host'),(case['part'],case['tag'],str(host.error_log))
 record['hostPass' if ok else 'hostReject']+=1
 if not ok:continue
 nodes=root.findall('{'+main+'}extLst/{'+main+'}ext/{'+uri+'}'+key)
 if not nodes:
  assert key=='table' and ('remove both' in case['tag'] or 'null' in case['tag']),case['tag']
  record['removed']+=1
  continue
 assert len(nodes)==1,case['tag']
 good=x14.validate(nodes[0])
 assert good==case['valid'],(case['tag'],str(x14.error_log))
 record['extensionPass' if good else 'extensionReject']+=1
print(json.dumps(dict(msSha256=hashlib.sha256(doc).hexdigest(),smlSha256=digest(sml),sharedSha256=digest(shared),stats=stats)))
`,[schemas,x14],samples);
  for(const kind in owner){
    const data=summary.schema.stats[kind];
    assert.ok(data.hostPass>0&&data.extensionPass>0&&data.hostReject>0&&data.extensionReject>0);
  }
});
after(()=>{writeFileSync(output,JSON.stringify(summary,null,2)+'\n')});
