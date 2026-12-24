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
// ECMA-376, P1 §18.10. Exercise paired real Strict/Transitional hosts and
// separate their package semantics from the published ECMA and ISO schemas.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {resolve} from 'node:path';
import { createXlsxDocumentSession as open, xlsxPart } from '../xlsx-session.mjs';
import {strToU8 as data,strFromU8 as text,unzipSync,zipSync} from 'fflate';

const [fx=process.env.MOKREW_XLSX_FIXTURES,output]=process.argv.slice(2);
const ecma=process.env.MOKREW_XLSX_SCHEMA_ROOT,iso=process.env.MOKREW_XLSX_2026_SCHEMA_ROOT;
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const {inspectXlsxPartTree}=await xlsxPart('opc/partTrees.js');
const {validatePivotContent,pivotAttributes}=await xlsxPart('spreadsheet/pivotContentModel.js');
const hash=b=>createHash('sha256').update(b).digest('hex');
const map=z=>new Map(Object.entries(z));
const check=z=>validate(map(z));
const page='xl/pivotTables/compact-layout.xml',cache='xl/pivotCache/shipment-cache.xml',records='xl/pivotCache/shipment-records.xml';
const parts=[cache,records,page];
const summary={inputs:[],edits:[],rejected:[],profiles:{}};
const get=(s,path)=>s.ast().workbook.advancedData[path===page?'pivotTables':'pivotCacheDefinitions'].find(e=>e.partPath===path);
const change=(z,path,from,to)=>{
  const raw=text(z[path]),next=raw.replace(from,to);
  assert.notEqual(next,raw,path+' '+String(from));
  return {...z,[path]:data(next)};
};
const legacy='<cacheSource type="worksheet"><worksheetSource sheet="Shipment source" ref="A1:D5"/></cacheSource>';
const ranges='<consolidation autoPage="false"><pages count="4">'+
  ['Region','Year','Type','Status'].map(name=>'<page count="1"><pageItem name="'+name+'"/></page>').join('')+
  '</pages><rangeSets count="1"><rangeSet sheet="Shipment source" ref="A1:D5" i1="0" i2="0" i3="0" i4="0"/></rangeSets></consolidation>';
const hierarchy='<cacheHierarchies count="2"><cacheHierarchy uniqueName="[Department]" count="1" oneField="1" memberValueDatatype="8">'+
  '<fieldsUsage count="1"><fieldUsage x="0"/></fieldsUsage><groupLevels count="1">'+
  '<groupLevel uniqueName="[Department].[Region]" caption="Region" user="1"><groups count="1">'+
  '<group name="Coastal" uniqueName="[EastCoast]" caption="Coastal" id="0"><groupMembers count="1">'+
  '<groupMember uniqueName="[East]"/></groupMembers></group></groups></groupLevel></groupLevels></cacheHierarchy>'+
  '<cacheHierarchy uniqueName="[Measures]" measures="1" count="0"/></cacheHierarchies>';
const kpi='<kpis count="1"><kpi uniqueName="[Sales target]" value="[Measures].[Amount]" goal="[Measures].[Goal]"/></kpis>';
const tuple='<tpl fld="0" hier="0" item="1"/>';
const tuples='<tpls c="1">'+tuple+'</tpls>';
const olap='<tupleCache><entries count="4"><m/><n v="2.5"/><e v="#N/A"/><s v="East"/></entries>'+
  '<sets count="1"><set count="1" maxRank="-1" setDefinition="[Department].Members" sortType="ascendingAlpha">'+
  tuples+'<sortByTuple c="1">'+tuple+'</sortByTuple></set></sets>'+
  '<queryCache count="1"><query mdx="[Department].[North]">'+tuples+'</query></queryCache>'+
  '<serverFormats count="1"><serverFormat culture="en-US" format="0.00"/></serverFormats></tupleCache>';
const calculation='<calculatedMembers count="1"><calculatedMember name="[Margin]" mdx="[Measures].[Amount]*0.15" solveOrder="2"/></calculatedMembers>';
const appearance=' bc="FFAABBCC" fc="FFCCBBAA" un="1" st="false" i="1" b="1"';
const values=['<m'+appearance+'/>','<n v="3.5E+2"'+appearance+'/>','<b v="1"/>','<e v="#N/A"'+appearance+'/>',
  '<s v="North"'+appearance+'/>','<d v="2024-02-29T12:30:00+08:00"/>'].map(item=>{
  const key=item[1];
  return item.slice(0,-2)+' u="0" f="1" cp="1" c="Caption">'+('mnes'.includes(key)?tuples:'')+'<x/></'+key+'>';
}).join('');
const advanced='<conditionalFormats count="1"><conditionalFormat priority="1" type="row" scope="field">'+
  '<pivotAreas count="1"><pivotArea field="0" type="normal"/></pivotAreas></conditionalFormat></conditionalFormats>'+
  '<chartFormats count="1"><chartFormat chart="1" format="0" series="true"><pivotArea field="2" type="data"/></chartFormat></chartFormats>'+
  '<pivotHierarchies count="2"><pivotHierarchy caption="Dept"><mps count="1"><mp name="Office" field="3" showCell="true"/></mps>'+
  '<members count="1" level="0"><member name="[East]"/></members></pivotHierarchy><pivotHierarchy/></pivotHierarchies>';
const filters='<filters count="1"><filter fld="0" type="captionEqual" evalOrder="0" id="12" stringValue1="East">'+
  '<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="East"/></filters></filterColumn></autoFilter>'+
  '</filter></filters><rowHierarchiesUsage count="1"><rowHierarchyUsage hierarchyUsage="0"/></rowHierarchiesUsage>'+
  '<colHierarchiesUsage count="1"><colHierarchyUsage hierarchyUsage="1"/></colHierarchiesUsage>';
const keyword='refreshedDateIso="2024-02-29T06:15:00Z"';
const properties='propertyName="Office" serverField="1" uniqueList="0" sqlType="-9" mappingCount="2"';
function enrich(raw,strict){
  let z=change(raw,cache,'saveData="1"',keyword+(strict?'':' refreshedDate="42000.5"')+
    ' saveData="true" createdVersion="255" optimizeMemory="1" tupleCache="1"');
  z=change(z,cache,'<cacheField name="Department">','<cacheField name="Department" '+properties+'>');
  z=change(z,cache,'</sharedItems></cacheField>','</sharedItems><mpMap/><mpMap v="3"/></cacheField>');
  z=change(z,cache,'<sharedItems count="2">','<sharedItems count="8" containsBlank="1" containsDate="1" containsMixedTypes="1" containsNumber="1">');
  z=change(z,cache,'<s v="North"/>','<s v="North"/>'+values);
  z=change(z,cache,'</cacheFields>','</cacheFields>'+hierarchy+kpi+olap);
  z=change(z,cache,'</calculatedItems>','</calculatedItems>'+calculation);
  z=change(z,page,'dataCaption="Values"','dataCaption="Values" applyFontFormats="1" autoFormatId="1" applyNumberFormats="0"');
  z=change(z,page,'</items></pivotField>','</items><autoSortScope><pivotArea field="0"/></autoSortScope></pivotField>');
  z=change(z,page,'<colItems','<colFields count="1"><field x="-2"/></colFields><colItems');
  z=change(z,page,'<dataFields','<pageFields count="1"><pageField fld="3" name="Category" cap="Group"/></pageFields><dataFields');
  z=change(z,page,'</formats>','</formats>'+advanced);
  z=change(z,page,'</pivotTableDefinition>',filters+'</pivotTableDefinition>');
  return z;
}

function round(profile,label,z,inspect,rename=false){
  const row={profile,label,source:parts.map(p=>hash(z[p])),modes:[]};
  check(z);
  const s=open('shipment.xlsx',zipSync(z),{preview:false});
  try{
    const table=get(s,page),owner=[...s.ast().worksheets.values()].find(e=>e.partPath===table.sourcePart);
    const verify=(u,edited)=>{
      const report=get(u,page),definition=get(u,cache);
      assert.equal(report.name,edited&&rename?'Totals':table.name);
      assert.equal(report.cacheId,definition.cacheId);
      assert.equal(report.properties.name,report.name);
      assert.equal(definition.execution,'blocked');
      inspect(definition,report,u);
    };
    verify(s,false);
    if(rename)s.apply({kind:'sheet.setPivotOptions',pivotId:table.id,sheetId:owner.id,name:'Totals'});
    else s.apply({kind:'sheet.setCell',sheet:owner.id,cell:'AZ99',value:37});
    assert.ok(s.undo());verify(s,false);
    assert.ok(s.redo());verify(s,true);
    for(const mode of ['incremental','full']){
      const compiled=s.compile({mode}),next=unzipSync(compiled.bytes);
      if(mode==='incremental')assert.deepEqual(compiled.report.unplanned,[]);
      check(next);
      const u=open('edited.xlsx',compiled.bytes,{preview:false});
      try{
        verify(u,true);
        assert.deepEqual(get(u,cache),get(s,cache));
        assert.deepEqual(get(u,page),get(s,page));
        if(!rename)assert.equal(u.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:owner.id,cell:'AZ99'}}).xlsx.cell.value,37);
        for(const p of parts)if(p!==page||!rename)assert.deepEqual(next[p],z[p]);
        if(rename)assert.equal(text(next[page]).replace('name="Totals"','name="ShipmentCompact"'),text(z[page]).replace(/"\s+compact=/u,'" compact='));
        if(u.ast().workbook.advancedData.pivotSelections){
          const region=bytes=>text(bytes).match(/<x:sheetViews>.*?<\/x:sheetViews>/u)?.[0];
          assert.equal(region(next[sheet]),region(z[sheet]));
        }
        row.modes.push({mode,digests:parts.map(p=>hash(next[p]))});
      }finally{u.close()}
    }
    summary.edits.push(row);
  }finally{s.close()}
}
const sheet='xl/worksheets/sheet3.xml';
const area='<x:pivotArea dataOnly="0" labelOnly="1" fieldPosition="0"><x:references count="1"><x:reference field="0" count="0"/></x:references></x:pivotArea>';
const minimal='<x:pivotSelection><x:pivotArea/></x:pivotSelection>';
const profiles=[];
for(const profile of ['strict','transitional']){
  const file='xlsx-90-'+profile+'-calendar-lexicals.xlsx',bytes=readFileSync(resolve(fx,file));
  const raw=unzipSync(bytes),strict=profile==='strict';
  summary.inputs.push({file,sha256:hash(bytes)});
  const z=enrich(raw,strict);
  const consolidate=change(z,cache,legacy,'<cacheSource type="consolidation">'+ranges+'</cacheSource>');
  const scenario=change(z,cache,legacy,'<cacheSource type="scenario"/>');
  const external=change(z,cache,legacy,'<cacheSource type="external" connectionId="11"/>');
  const rel=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const selection='<x:pivotSelection pane="bottomRight" axis="axisRow" dimension="1" showHeader="1" click="2" activeRow="4" activeCol="2" '+
    'previousRow="4" previousCol="2" xmlns:r="'+rel+'" r:id="rIdGroupedReport">'+area+'</x:pivotSelection>';
  const selected=change(raw,sheet,'<x:sheetFormatPr','<x:sheetViews><x:sheetView workbookViewId="0">'+selection+'</x:sheetView></x:sheetViews><x:sheetFormatPr');
  const four=change(selected,sheet,selection,selection+minimal.repeat(3));
  profiles.push({profile,strict,raw,z,consolidate,scenario,external,selected,four});
  test(profile+' / worksheet view, sheet-local relationship and optional unbound selection',()=>{
    for(const [doc,size] of [[selected,1],[four,4]]){
      round(profile,'selection '+size,doc,(_cache,table,s)=>{
        const items=s.ast().workbook.advancedData.pivotSelections;
        assert.equal(items.length,size);
        assert.equal(items[0].report,table.partPath);
        assert.equal(items[0].workbookViewId,0);
        assert.equal(items[0].properties.axis,'axisRow');
        assert.equal(items[0].properties.activeRow,4);
        assert.equal(items[0].properties.previousCol,2);
        assert.equal(items[0].area.attributes.labelOnly,true);
        assert.equal(items[0].area.children[0].children[0].attributes.field,0);
        if(size===4){
          assert.equal(items[1].report,undefined);
          assert.equal(items[1].properties.pane,'topLeft');
          assert.equal(items[1].properties.count,0);
        }
      },true);
    }
    for(const [label,from,to,why] of [
      ['five selections',selection,selection+minimal.repeat(4),/excess/],
      ['missing area',area,'',/pivotArea/],
      ['unknown report','rIdGroupedReport','rIdUnknown',/unbound/],
      ['misplaced normal selection',selection,selection+'<x:selection/>',/misplaced/],
      ['selection after extension',selection,'<x:extLst/>'+selection,/misplaced/],
      ['wrong id namespace',rel,strict?'http://schemas.openxmlformats.org/officeDocument/2006/relationships':'http://purl.oclc.org/ooxml/officeDocument/relationships',/relationship/],
      ['row limit','activeRow="4"','activeRow="1048576"',/outside/],
      ['column limit','activeCol="2"','activeCol="16384"',/outside/],
    ]){
      const altered=change(selected,sheet,from,to);
      assert.throws(()=>check(altered),error=>{
        assert.match(error.message,why,label);
        summary.rejected.push({profile,label,path:sheet,reason:error.message.slice(0,300)});
        return true;
      });
    }
  });
  test(profile+' / paired originals and derived OLAP metadata with both compilation modes',()=>{
    round(profile,'base',raw,(c,r)=>{
      assert.equal(c.properties.enableRefresh,true);
      assert.equal(c.lastRefresh,undefined);
      assert.deepEqual([c.fields[0].properties.sqlType,c.fields[0].properties.serverField,c.fields[0].properties.uniqueList],[0,false,true]);
      assert.equal(c.fields[0].properties.propertyName,undefined);
      assert.equal(c.fields[0].sharedItemProperties.containsString,true);
      assert.equal(c.calculatedItems[0].area.references[0].members[0],2);
      assert.equal(r.fields[0].properties.dataSourceSort,undefined);
      assert.equal(r.fields[0].numberFormatId,undefined);
      assert.equal(r.properties.applyFontFormats,undefined);
      assert.equal(r.declarations[0].children[0].children[0].attributes.type,strict?'topEnd':'topRight');
      assert.deepEqual(r.columnAxis.items[0].indexes,[0]);
    });
    round(profile,'OLAP + direct report rename',z,(c,r)=>{
      assert.equal(c.lastRefresh,'2024-02-29T06:15:00Z');
      assert.equal(c.properties.refreshedDate,strict?undefined:42000.5);
      assert.equal(c.properties.createdVersion,255);
      assert.equal(c.properties.optimizeMemory,true);
      const first=c.fields[0];
      assert.deepEqual([first.properties.sqlType,first.properties.serverField,first.properties.uniqueList],[-9,true,false]);
      assert.deepEqual(first.propertyMappings,[0,3]);
      assert.deepEqual(first.sharedItems.slice(2),[null,350,true,{kind:'error',code:'#N/A'},'North','2024-02-29T12:30:00+08:00']);
      assert.deepEqual(c.declarations.map(k=>k.name),['cacheHierarchies','kpis','tupleCache','calculatedMembers']);
      assert.equal(c.declarations[0].children[0].attributes.count,1);
      assert.equal(c.declarations[2].children[1].children[0].attributes.sortType,'ascendingAlpha');
      assert.equal(c.declarations[3].children[0].attributes.solveOrder,2);
      assert.equal(r.properties.applyFontFormats,true);
      assert.equal(r.properties.applyNumberFormats,false);
      assert.equal(r.declarations.find(k=>k.name==='filters').children[0].attributes.type,'captionEqual');
      assert.equal(r.pageFields[0].field,3);
      assert.deepEqual(r.columnAxis.fields,[-2]);
    },true);
  });
  test(profile+' / alternate cache sources and a four-page consolidation',()=>{
    round(profile,'four consolidation pages',consolidate,c=>{
      assert.equal(c.source.kind,'consolidation');
      assert.equal(c.consolidation.attributes.autoPage,false);
      assert.equal(c.consolidation.children[0].children.length,4);
      assert.equal(c.consolidation.children[1].children[0].attributes.i4,0);
    });
    round(profile,'scenario',scenario,c=>assert.equal(c.source.kind,'scenario'));
    round(profile,'offline external',external,c=>assert.equal(c.source.connectionId,11));
    if(!strict)round(profile,'serial only',change(z,cache,' '+keyword,''),c=>assert.equal(c.lastRefresh,42000.5));
  });
}
after(()=>{if(output)writeFileSync(output,JSON.stringify(summary,null,2)+'\n')});

for(const {profile,strict,z,consolidate} of profiles){
  test(profile+' / package rejection and semantic checks beyond lexical validation',()=>{
    const reject=(label,sample,path,from,to,why)=>{
      const altered=change(sample,path,from,to),before=hash(altered[path]);
      assert.throws(()=>check(altered),error=>{
        assert.match(error.message,why,label+' '+error.message);
        summary.rejected.push({profile,label,path,reason:error.message.slice(0,300)});
        return true;
      },label);
      assert.equal(hash(altered[path]),before);
    };
    const bad=(label,from,to,why)=>reject(label,z,cache,from,to,why);
    bad('member mappings','mappingCount="2"','mappingCount="1"',/mappingCount/);
    bad('member properties','cp="1"','cp="2"',/cp/);
    bad('tuple count','<tpls c="1">','<tpls c="0">',/@c/);
    bad('sort key excluded from count','<set count="1"','<set count="2"',/count/);
    bad('hierarchy count','<cacheHierarchies count="2"','<cacheHierarchies count="1"',/count/);
    bad('group member count','<groupMembers count="1"','<groupMembers count="2"',/count/);
    bad('OLAP field reference','<fieldUsage x="0"','<fieldUsage x="8"',/outside/);
    bad('tuple field reference','<tpl fld="0"','<tpl fld="8"',/outside/);
    bad('item field reference','calculatedItem field="3"','calculatedItem field="8"',/outside/);
    bad('invalid cache date',keyword,'refreshedDateIso="2023-02-29T00:00:00Z"',/refreshedDateIso/);
    bad('invalid date item','2024-02-29T12:30:00+08:00','2024-02-30T12:30:00+08:00',/pivot date|invalid @v/);
    bad('cache order',hierarchy+kpi,kpi+hierarchy,/misplaced|order/);
    bad('row without source',legacy,'<cacheSource type="consolidation"/>',/source/);
    bad('scenario with input','type="worksheet"','type="scenario"',/source/);
    bad('unresolved connection',legacy,'<cacheSource type="external" connectionId="7"/>',/connectionId/);
    bad('unknown source','type="worksheet"','type="query"',/source/i);
    if(strict){
      bad('serial in Strict',keyword,keyword+' refreshedDate="40000"',/refreshedDate/);
      reject('topRight in Strict',z,page,'type="topEnd"','type="topRight"',/@type/);
    }
    reject('range set field out of bounds',consolidate,cache,'i4="0"','i4="1"',/outside page/);
    reject('fifth consolidation page',consolidate,cache,'</pages>','<page/></pages>',/page/);
    reject('record index requires v',z,records,'<x v="0"/>','<x/>',/requires v/);
    reject('filter field',z,page,'<filter fld="0"','<filter fld="8"',/outside/);
    reject('member field',z,page,'<mp name="Office" field="3"','<mp name="Office" field="8"',/outside/);
    reject('member property count',z,page,'<mps count="1">','<mps count="0">',/count/);
    reject('invalid report version',z,page,'indent="2"','updatedVersion="256" indent="2"',/updatedVersion/);
    reject('bad sort setting',z,page,'<pivotField axis=','<pivotField sortType="Descending" axis=',/sortType/);
    reject('hidden field type',z,page,'sumSubtotal="1"','sumSubtotal="on"',/sumSubtotal/);
    const filter=filters.match(/<filter fld="0".*?<\/filter>/u)[0];
    reject('duplicate filter ID',z,page,'<filters count="1">'+filter,'<filters count="2">'+filter+filter,/duplicate filter/);
    reject('malformed filter sequence',z,page,filters,filters+filters,/misplaced/);
    reject('missing auto filter',z,page,/<autoFilter .*?<\/autoFilter>/u,'',/autoFilter/);
  });
}

// Work from the shipped schema files, independently of the TypeScript tables.
// Each mutation is applied to one concrete host inside its full part. XML
// names such as "x", "i", "filters" and "field" are not type identifiers.
const matrix=String.raw`
from lxml import etree as E
from pathlib import Path
from copy import deepcopy

import json,hashlib,sys,xmlschema
folder='schema1' if sys.argv[3]=='strict' else 'schema4'
old,new=[Path(path)/folder/'sml.xsd' for path in sys.argv[1:3]]
parser=E.XMLParser(no_network=True,resolve_entities=False)
xs='{http://www.w3.org/2001/XMLSchema}'
schema=E.XMLSchema(E.parse(str(old),parser))
edition=xmlschema.XMLSchema10(str(new),validation='lax',use_fallback=False,allow='local')
diagnostics=[error.message for error in edition.all_errors]
assert len(diagnostics)==7 and sum('xml:space' in d for d in diagnostics)==5,diagnostics
assert all(sum('default value '+repr(v) in d for d in diagnostics)==1 for v in ('true','false'))
def declarations(path):return {n.get('name'):n for n in E.parse(str(path),parser).getroot() if n.get('name')}
types=declarations(old)
def attrs(node):
 result={}
 for a in node:
  if a.tag==xs+'attributeGroup':result.update(attrs(types[a.get('ref')]))
  if a.tag==xs+'attribute' and a.get('name'):result[a.get('name')]=a
 return result
def local(n):return E.QName(n).localname
def pattern(t):return [e.get('value') for e in types[t].iter(xs+'enumeration')] if t in types else []
sources=json.load(sys.stdin)
labels={};affected={};variants=[];enumerations={}
def case(label,root,scope,result=True,engine=None,defaults=None):
 xml=E.tostring(root,encoding='unicode')
 actual=schema.validate(root)
 assert actual==result,(scope,label,result,str(schema.error_log))
 # Repeat against the 2026 attachment without injecting its defaults.
 row=labels.setdefault(scope,{'valid':0,'invalid':0,'isoValid':0,'isoInvalid':0,'defaults':0})
 row['valid' if result else 'invalid']+=1
 error=next(edition.iter_errors(xml,use_defaults=False),None)
 assert (error is None)==result,(scope,label,str(error))
 row['isoValid' if result else 'isoInvalid']+=1
 native='nativeValid' if (result if engine is None else engine) else 'nativeInvalid'
 row[native]=row.get(native,0)+1
 if defaults:row['defaults']+=len(defaults[1])
 variants.append([scope,label,xml,result if engine is None else engine,defaults])
def converted(t,v):
 if t=='xsd:boolean':return v in ('true','1')
 if t.startswith('xsd:') and t.split(':')[1] in ('unsignedInt','int','unsignedByte','unsignedShort','double'):return float(v)
 return v
def count(node):
 if local(node) not in ('cacheHierarchy','set') and 'count' in node.attrib:
  node.set('count',str(sum(local(x)!='extLst' for x in node)))
 if local(node)=='set' and 'count' in node.attrib:node.set('count',str(sum(local(x)=='tpls' for x in node)))
 if 'cp' in node.attrib:node.set('cp',str(sum(local(x)=='x' for x in node)))
 if local(node) in ('sortByTuple','tpls') and 'c' in node.attrib:node.set('c',str(len(node)))
 if 'mappingCount' in node.attrib:node.set('mappingCount',str(sum(local(x)=='mpMap' for x in node)))
def attrTests(n,t,root,address,scope):
 declared=attrs(types[t])
 # Only new defaults in 2026; no default attribute injection into old documents.
 for k,a in declared.items():
  oldDefault=a.get('default')
  isoDefault=edition.types[t].attributes[k].default
  if isoDefault!=oldDefault:affected.setdefault(scope,{})[k]=[oldDefault,isoDefault]
 restore=dict(n.attrib)
 for name in declared:
  if declared[name].get('use')!='required':n.attrib.pop(name,None)
 defaultValues={k:converted(a.get('type'),a.get('default')) if a.get('default')!=None else None
  for k,a in declared.items() if a.get('use')!='required'}
 if defaultValues:case('defaults',root,scope,defaults=[address,defaultValues])
 n.attrib.update(restore)
 explicit={
  'xsd:boolean':'true','xsd:unsignedByte':'255','xsd:unsignedShort':'65535','xsd:int':'-7',
  'xsd:double':'3.75E1','xsd:dateTime':'2024-02-29T09:30:00+08:00','ST_UnsignedIntHex':'Ff0088aA',
  'ST_Ref':'A1:B2','s:ST_Xstring':'Item'
 }
 for key,a in declared.items():
  k=a.get('type')
  if key not in n.attrib:
   n.set(key,(pattern(k) or [explicit.get(k,'0')])[0])
 count(n)
 case('explicit',root,scope)
 n.attrib.clear();n.attrib.update(restore)
 bad={'xsd:boolean':'on','xsd:unsignedByte':'256','xsd:unsignedShort':'65536','xsd:int':'-2147483649',
  'xsd:unsignedInt':'4294967296','xsd:double':'one','xsd:dateTime':'2026-02-29T10:00:00Z','ST_UnsignedIntHex':'ABCD',
  'ST_NumFmtId':'-1','ST_DxfId':'-1'}
 for key,a in declared.items():
  k=a.get('type')
  if a.get('use')=='required':
   n.attrib.pop(key)
   case('missing @'+key,root,scope,False)
   n.attrib.update(restore)
  vals=pattern(k)
  if vals:
   enumerations[k]=vals
   for v in vals:
    n.set(key,v)
    if t=='CT_CacheSource':
     saved=list(n)
     if v!='consolidation':
      del n[:]
      if v=='worksheet':E.SubElement(n,'{'+E.QName(n).namespace+'}worksheetSource',sheet='Shipment source',ref='A1:D5')
     case(key+'='+v,root,scope)
     del n[:];n.extend(saved)
    else:case(key+'='+v,root,scope)
  if vals or k in bad:
   n.set(key,bad.get(k,'UNKNOWN'))
   case('invalid @'+key,root,scope,False)
  n.attrib.clear();n.attrib.update(restore)

def visit(n,t,root,address):
 if t in ('CT_ExtensionList','CT_AutoFilter'):return
 scope=t+'/'+local(n)
 if scope in labels:
  refs={e.get('name'):e.get('type') for e in types[t].iter(xs+'element')}
  for i,child in enumerate(n):visit(child,refs[local(child)],root,address+[i])
  return
 attrTests(n,t,root,address,scope)
 old=n.text;n.text='unexpected text'
 case('text',root,scope,False)
 n.text=old
 n.set('unsupported','1');case('unknown attribute',root,scope,False);del n.attrib['unsupported']
 children=list(n);restore=dict(n.attrib)
 model=next((g for g in types[t] if g.tag in (xs+'sequence',xs+'choice')),None)
 if model is not None:
  kids={e.get('name'):e for e in model}
  mayBeEmpty=model.get('minOccurs')=='0' or (model.tag==xs+'sequence' and all(v.get('minOccurs')=='0' for v in model))
  if children:
   del n[:];count(n)
   case('without children',root,scope,mayBeEmpty,engine=mayBeEmpty and t not in ('CT_CacheSource','CT_PCDSCPage'))
   n.extend(children);n.attrib.clear();n.attrib.update(restore)
   if len(children)>1 and model.tag==xs+'sequence' and local(children[0])!=local(children[-1]):
    n.insert(0,children[-1]);case('child order',root,scope,False);n.append(children[-1])
   for item in children:
    rule=kids[local(item)]
    cap=rule.get('maxOccurs','1') if model.tag==xs+'sequence' else model.get('maxOccurs','1')
    if cap=='1':
     n.insert(n.index(item),deepcopy(item));case('repeat '+local(item),root,scope,False);del n[n.index(item)-1]
    if cap=='unbounded':
     n.insert(n.index(item),deepcopy(item));count(n);case('repeat '+local(item),root,scope,engine=t!='CT_PivotFilters')
     del n[n.index(item)-1];n.attrib.clear();n.attrib.update(restore)
    break
  if model.tag==xs+'sequence' and 'extLst' in kids:
   tail=E.SubElement(n,'{'+E.QName(n).namespace+'}extLst')
   case('extension last',root,scope)
   if children:n.insert(0,tail);case('extension first',root,scope,False)
   n.remove(tail)
  for i,child in enumerate(children):visit(child,kids[local(child)].get('type'),root,address+[i])
 E.SubElement(n,'{'+E.QName(n).namespace+'}invalidMember');case('wrong child',root,scope,False);del n[-1]

for label,xml in sources:
 root=E.fromstring(xml.encode(),parser)
 case('original' if label=='original' else 'host',root,'parts/'+local(root))
 if label=='walk':visit(root,types[local(root)].get('type'),root,[])
 if label=='selection':visit(root[0][0][0],'CT_PivotSelection',root,[])
assert len(affected)==12,affected
summary=dict(ecma=hashlib.sha256(old.read_bytes()).hexdigest(),iso2026=hashlib.sha256(new.read_bytes()).hexdigest(),
 isoDiagnostics=len(diagnostics),hosts=labels,changedDefaults=affected,enums=enumerations)
print(json.dumps([summary,variants],ensure_ascii=False))
`;
for(const {profile,strict,z,raw,consolidate,scenario,external,selected,four} of profiles){
  test(profile+' / published schema hosts, defaults, order, repetition and enum limits',{
    skip:ecma&&iso?false:'Set MOKREW_XLSX_SCHEMA_ROOT and MOKREW_XLSX_2026_SCHEMA_ROOT for independent schema validation'
  },()=>{
    const samples=[['selection',text(selected[sheet])],['host',text(four[sheet])],...parts.map(p=>['original',text(raw[p])]),...parts.map(p=>['walk',text(p===cache?consolidate[p]:z[p])]),
      ...[z,scenario,external].map(doc=>['host',text(doc[cache])]),
      ['host',text(z[page]).replace('name="ShipmentCompact"','name="Totals"').replace(/"\s+compact=/u,'" compact=')]];
    if(!strict)samples.push(['host',text(z[cache]).replace(' '+keyword,'')]);
    const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',matrix,ecma,iso,profile],
      {input:JSON.stringify(samples),encoding:'utf8',maxBuffer:96*1024*1024});
    assert.equal(proc.status,0,proc.stderr);
    const [result,tests]=JSON.parse(proc.stdout);
    for(const [scope,label,xml,accept,defaults] of tests){
      const path='part.xml';
      const document=inspectXlsxPartTree(new Map([[path,data(xml)]]),path).children.find(n=>n.kind==='element');
      const firstChild=parent=>parent.children.find(n=>n.kind==='element');
      const root=document.name.localName==='worksheet'?firstChild(firstChild(firstChild(document))):document;
      const check=()=>validatePivotContent(root,path,8);
      const context=profile+' '+scope+' '+label;
      if(accept)assert.doesNotThrow(check,context);
      else assert.throws(check,/XLSX pivot/u,context);
      if(defaults){
        const [address,values]=defaults;
        const owner=address.reduce((node,i)=>node.children.filter(n=>n.kind==='element')[i],root);
        const actual=pivotAttributes(owner);
        for(const [k,v] of Object.entries(values))assert.equal(actual[k],v??undefined,context+' @'+k);
      }
    }
    summary.profiles[profile]=result;
  });
}

// Exercise all enum tokens in complete workbooks as well as individually in
// their schema hosts. The longest list has 66 items. Rotate the shorter
// lists independently and compare the full AST before and after both saves.
// This covers file-format values without issuing OLAP queries or applying
// a new filter to a live server.
for(const {profile,z} of profiles){
  test(profile+' / write, compile and reopen every pivot enum in its host',{
    skip:ecma&&iso?false:'The input domains are read from the published schemas'
  },()=>{
    const {enums}=summary.profiles[profile];
    const seen=new Map();
    for(const [i,kind] of enums.ST_PivotFilterType.entries()){
      const pick=k=>{
        const v=enums[k][i%enums[k].length];
        if(!seen.has(k))seen.set(k,new Set());
        seen.get(k).add(v);
        return v;
      };
      const axis=pick('ST_Axis'),area=pick('ST_PivotAreaType'),ordering=pick('ST_SortType');
      const display=pick('ST_ShowDataAs'),aggregation=pick('ST_DataConsolidateFunction'),item=pick('ST_ItemType');
      const dir=pick('ST_FieldSortType'),group=pick('ST_GroupBy'),scope=pick('ST_Scope'),type=pick('ST_Type'),action=pick('ST_FormatAction');
      const table=text(z[page]).replace('type="captionEqual"','type="'+kind+'"')
        .replace('subtotal="sum"','showDataAs="'+display+'" subtotal="'+aggregation+'"')
        .replace('<item x="0"','<item t="'+item+'" x="0"')
        .replace('<pivotField axis=','<pivotField sortType="'+dir+'" axis=')
        .replace('action="blank"','action="'+action+'"')
        .replace('type="row" scope="field"','type="'+type+'" scope="'+scope+'"');
      const definition=text(z[cache]).replace('sortType="ascendingAlpha"','sortType="'+ordering+'"')
        .replace('<pivotArea field="3" axis="axisRow"', '<pivotArea field="3" type="'+area+'" axis="'+axis+'"')
        .replace('groupBy="months"','groupBy="'+(group==='range'?'months':group)+'"');
      const pkg={...z,[cache]:data(definition),[page]:data(table)};
      round(profile,'enum '+kind,pkg,(c,r)=>{
        const field=c.fields[group==='range'?5:6];
        assert.equal(field.group.range.kind,group);
        assert.equal(c.calculatedItems[0].area.axis,axis);
        assert.equal(c.calculatedItems[0].area.type,area);
        assert.equal(c.declarations[2].children[1].children[0].attributes.sortType,ordering);
        assert.equal(r.fields[0].properties.sortType,dir);
        assert.equal(r.fields[0].items[0].kind,item);
        assert.equal(r.dataFields[0].showDataAs,display);
        assert.equal(r.dataFields[0].subtotal,aggregation);
        const entry=name=>r.declarations.find(k=>k.name===name).children[0].attributes;
        assert.equal(entry('formats').action,action);
        assert.equal(entry('conditionalFormats').scope,scope);
        assert.equal(entry('conditionalFormats').type,type);
        assert.equal(entry('filters').type,kind);
      });
    }
    for(const [name,values] of seen)assert.deepEqual([...values],enums[name]);
  });
}
