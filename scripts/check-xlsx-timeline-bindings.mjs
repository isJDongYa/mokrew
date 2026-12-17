import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {test,after} from 'node:test';
import {join,resolve} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {pathToFileURL} from 'node:url';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
const {validateXlsxPackageForSave:validate}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/validation.js')));
const schemaInput=[];
const root=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES;
assert.ok(root,'Supply the fixture directory');
const originals=['xlsx-63-pivot-chart-slicers-and-timeline.xlsx','xlsx-71-pivot-display-state.xlsx',
  'xlsx-80-viewport-chart-rendering.xlsx','xlsx-121-harbor-native-timeline.xlsx'];
const harbor=originals[3],source=readFileSync(join(root,harbor));
const book='xl/workbook.xml',links='xl/_rels/workbook.xml.rels',types='[Content_Types].xml';
const cache='xl/timelineCaches/inspection-period.xml',view='xl/timelines/inspection-window.xml';
const definition='xl/pivotCache/echoInkCache1.xml',calendar='xl/pivotCache/time-source.xml';
const drawing='xl/drawings/drawing1.xml',page='xl/worksheets/sheet2.xml',report='xl/pivotTables/echoInkPivot1.xml';
const owner='workbook:sheet:2',name='HarborInspectionTimeline';
const sheetLinks='xl/worksheets/_rels/sheet2.xml.rels';
const role='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const prefix='http://schemas.microsoft.com/office/2010/relationships/';
const groupUri='{7E03D99C-DC04-49D9-9315-930204A7B6E9}';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const reportData={sources:[],replays:[],differences:[],invalid:[]};
after(()=>{if(process.argv[4])writeFileSync(process.argv[4],JSON.stringify(reportData,null,2)+'\n')});
function change(pkg,path,from,to){
  const before=text(pkg[path]),after=before.replace(from,to);
  assert.notEqual(before,after,path+' '+from);
  pkg[path]=xml(after);
}
function split(){
  // Give the timeline a distinct, workbook-declared pivot cache. Both
  // definitions share the same physical records and date field dictionary.
  const pkg=unzipSync(source);
  pkg[calendar]=pkg[definition];
  pkg['xl/pivotCache/_rels/time-source.xml.rels']=pkg['xl/pivotCache/_rels/echoInkCache1.xml.rels'];
  change(pkg,definition,'timelineData="1"','timelineData="0"');
  change(pkg,definition,'pivotCacheId="77"','pivotCacheId="76"');
  change(pkg,book,'cacheId="1" echoPivotRel:id="rId6"','cacheId="2" echoPivotRel:id="calendar"');
  change(pkg,book,'<extLst>',`<pivotCaches><pivotCache xmlns:r="${role}" cacheId="1" r:id="rId6"/></pivotCaches><extLst>`);
  change(pkg,links,'</Relationships>',`<Relationship Id="calendar" Type="${role}/pivotCacheDefinition" Target="pivotCache/time-source.xml"/></Relationships>`);
  change(pkg,types,'</Types>',`<Override PartName="/${calendar}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>`);
  return pkg;
}
function start(t,bytes){
  const doc=open('Time.xlsx',bytes);
  t.after(()=>doc.close());return doc;
}
const unrelated=b=>b.apply({kind:'sheet.setTypedCell',sheetId:[...b.ast().worksheets.keys()][0],cell:'Z31',content:{kind:'number',value:19}});
const command=(start,end,control=name)=>({kind:'sheet.filterPivotTimeline',sheetId:owner,name:control,cachePart:cache,start,end});
const details=(doc,query,offset=0,limit=100)=>{
  const sheet=[...doc.ast().worksheets.values()].find(s=>s.drawings?.some(d=>d.timelineName&&(!query||d.timelineName===query)));
  const shape=sheet.drawings.find(d=>d.timelineName&&(!query||d.timelineName===query));
  return doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'object',sheetId:sheet.id,query:shape.id,offset,limit}}).xlsx;
};
function round(doc,verify,guard=[]){
  verify(doc);
  for(const mode of ['incremental','full']){
    const saved=doc.compile({mode}).bytes;
    const pkg=unzipSync(saved);
    validate(new Map(Object.entries(pkg)));
    for(const [path,body]of Object.entries(pkg)){
      if(/^xl\/(?:timelineCaches|timelines)\/[^/]+\.xml$/u.test(path))schemaInput.push([mode+' '+path,text(body),true]);
    }
    for(const [path,digest]of guard)assert.equal(hash(pkg[path]),digest,path+' '+mode);
    const reopened=open('Time.xlsx',saved);
    try{verify(reopened)}finally{reopened.close()}
  }
  assert.equal(doc.state().legacyFallbackCount,0);
}

for(const file of originals)test('S-M07/08 source '+file,t=>{
  const original=readFileSync(join(root,file)),pkg=unzipSync(original),doc=start(t,original);
  const info=details(doc),timeline=info.timeline;
  const shared=file===harbor;
  const expected=shared?[1,1,1,1,1,1]:[0,1,1,0];
  assert.deepEqual(info.items.map(item=>Number(item.selected)),expected);
  assert.deepEqual(info.items.map(item=>item.serial),shared?[45993,46042,46055,46073,46083,46132]:[46023,46030,46055,46064]);
  assert.deepEqual([timeline.level,timeline.selectionLevel,timeline.minimalRefreshVersion,timeline.lastRefreshVersion],[2,3,6,6]);
  assert.equal(timeline.extensionCacheId,shared?77:9102);
  assert.equal(timeline.filter,shared?'unknown':'dateBetween');
  assert.equal(timeline.compatibility,shared?'XLSX_TIMELINE_SHARED_REPORT_CACHE':undefined);
  assert.equal(timeline.consumers.length,shared?1:2);
  assert.equal(timeline.selectable,shared);
  if(!shared){
    assert.deepEqual(timeline.consumers.map(t=>[t.sheetId,t.name]),[[80,'ShipmentOutline'],[119,'ShipmentTabular']]);
    assert.equal(timeline.consumers[0].groups[0].range.kind,'months');
    assert.notEqual(timeline.consumers[0].cachePart,timeline.pivotCachePart);
  }
  const paths=[...new Set([timeline.pivotCachePart,timeline.cachePart,timeline.partPath,
    ...timeline.consumers.flatMap(t=>[t.cachePart,t.reportPart])])];
  const guard=paths.map(path=>[path,hash(pkg[path])]);
  unrelated(doc);
  round(doc,copy=>{
    assert.deepEqual(details(copy).timeline,timeline);
    assert.deepEqual(details(copy).items,info.items);
    assert.deepEqual(details(copy,undefined,2,2).items,info.items.slice(2,4));
  },guard);
  reportData.sources.push({file,sha256:hash(original),timeline,series:info.items,unchanged:Object.fromEntries(guard)});
});

test('S-M07/08 distinct native cache drives filtering, clearing and undo',t=>{
  const pkg=split(),doc=start(t,zipSync(pkg));
  const initial=details(doc).timeline;
  assert.equal(initial.compatibility,undefined);
  assert.equal(initial.pivotCachePart,calendar);
  assert.equal(initial.consumers[0].cachePart,definition);
  assert.equal(initial.selectable,true);
  const guard=[calendar,view,'xl/pivotTables/echoInkPivot2.xml'].map(path=>[path,hash(pkg[path])]);
  const total=doc=>doc.readWorkbookView({view:'grid',sheet:owner,rowStart:3,columnStart:1,rowCount:9,columnCount:3}).rows
    .map(row=>row.cells.map(c=>c.value)).find(row=>row[0]==='Grand Total')?.[1];
  assert.equal(total(doc),'210');
  const before=hash(doc.serialize());
  for(const [a,b] of [['2026-02-30','2026-03-01'],['2026-03-01','2026-01-10'],['2025-12-01','2026-02-01']]){
    assert.throws(()=>doc.apply(command(a,b)));
    assert.equal(hash(doc.serialize()),before);
  }
  for(const [start,end,expected,days]of [['2026-01-01','2026-02-28','90',3],['2026-02-01','2026-04-20','160',4],
      ['2025-12-02','2026-04-20','210',6]]){
    doc.apply(command(start,end));
    assert.ok(doc.undo());assert.ok(doc.redo());
    round(doc,target=>{
      assert.equal(total(target),expected);
      assert.equal(details(target).items.filter(i=>i.selected).length,days);
      assert.equal(details(target).timeline.filter,days===6?'unknown':'dateBetween');
    },guard);
    reportData.replays.push({start,end,total:expected,selected:days});
  }
});

test('S-M08 two views with distinct years / quarters and months / days reflect one cache',t=>{
  const pkg=split(),second='YearlyReview';
  const extra=text(pkg[view]).match(/<x15:timeline [^>]+\/>/u)[0].replace(name,second)
    .replace('level="2"','level="0"').replace('selectionLevel="3"','selectionLevel="1"')
    .replace('showSelectionLabel="1"','showHeader="0" showSelectionLabel="false" showTimeLevel="0" showHorizontalScrollbar="false"');
  change(pkg,view,'</x15:timelines>',extra+'</x15:timelines>');
  const anchor=text(pkg[drawing]).match(/<xdr:oneCellAnchor>.*?<\/xdr:oneCellAnchor>/su)[0]
    .replaceAll(name,second).replace('id="1"','id="2"').replace('<xdr:row>2','<xdr:row>21');
  change(pkg,drawing,'</xdr:wsDr>',anchor+'</xdr:wsDr>');
  const doc=start(t,zipSync(pkg));
  doc.apply(command('2026-01-01','2026-02-28',second));
  round(doc,target=>{
    const a=details(target,name),b=details(target,second);
    assert.deepEqual(b.items,a.items);
    assert.deepEqual(b.timeline.selection,a.timeline.selection);
    assert.deepEqual([a.timeline.level,a.timeline.selectionLevel,b.timeline.level,b.timeline.selectionLevel],[2,3,0,1]);
    assert.equal(b.timeline.showHeader,false);
    assert.equal(b.timeline.showSelectionLabel,false);
    assert.equal(b.items.filter(i=>i.selected).length,3);
  },[[view,hash(pkg[view])],[drawing,hash(pkg[drawing])]]);
});

test('S-M07 explicit offsets follow the serial day and the workbook date system',t=>{
  const pkg=split();
  change(pkg,book,'<workbookPr/>','<workbookPr date1904="1"/>');
  for(const path of [calendar,definition]) change(pkg,path,'2026-02-02T00:00:00','2026-02-01T20:00:00-04:00');
  const doc=start(t,zipSync(pkg));
  doc.apply(command('2026-02-02','2026-02-02'));
  round(doc,target=>{
    const info=details(target);
    assert.deepEqual(info.items.filter(i=>i.selected).map(i=>i.serial),[46055-1462]);
    const body=text(unzipSync(target.serialize())[report]);
    assert.ok(body.includes('operator="greaterThanOrEqual" val="44593"'));
  });
});

test('S-M07 a noncontiguous state must not fabricate a contiguous selection or accept range updates',t=>{
  const pkg=split();
  change(pkg,cache,'filterType="unknown"','singleRangeFilterState="false" filterType="dateNotEqual"');
  change(pkg,cache,'</x15:state>','</x15:state><x15:timelinePivotFilter fld="4" id="1" useWholeDay="1"/>');
  const doc=start(t,zipSync(pkg));
  const before=hash(doc.serialize());
  assert.throws(()=>doc.apply(command('2026-02-01','2026-02-28')));
  assert.equal(hash(doc.serialize()),before);
  unrelated(doc);
  round(doc,target=>{
    const info=details(target);
    assert.equal(info.timeline.selectable,false);
    assert.ok(info.items.every(i=>i.selected===undefined));
  },[[cache,hash(pkg[cache])]]);
});

if(process.argv[3])test('B11 and B12 saved External output loses the two original Timeline relationships',()=>{
  for(const [id,files]of [['54',['a','bi','bf','a1','bi2','bf2','c','c1']],['132',['a','bi','bf','a1','id','fd']]]){
    for(const branch of files){
      const file='p'+id+branch+'.xlsx',raw=readFileSync(join(process.argv[3],file)),pkg=unzipSync(raw);
      const xml=Object.entries(pkg).filter(([key])=>key.endsWith('.rels')).map(([,data])=>text(data)).join('');
      const savedByExternal=['a1','bi2','bf2','id','fd','c1'].includes(branch);
      const counts=['TimelineCache','Timeline'].map(type=>xml.split(prefix+type+'"').length-1);
      assert.deepEqual(counts,savedByExternal?[0,0]:[1,1],file);
      reportData.differences.push({file,sha256:hash(raw),savedByExternal,cacheLinks:counts[0],viewLinks:counts[1]});
    }
  }
});


test('S-M07/08 reject invalid ownership, dates, references, filters, fields, consumers and views',()=>{
  function reject(pkg,label,pattern){
    assert.throws(()=>validate(new Map(Object.entries(pkg))),error=>{
      assert.match(error.message,pattern,label+' '+error.message);
      reportData.invalid.push({label,reason:error.message});
      return true;
    },label);
  }
  const invalid=[
    ['cache content type',types,'ms-excel.TimelineCache+xml','xml'],
    ['view content type',types,'ms-excel.Timeline+xml','xml'],
    ['wrong owner',sheetLinks,prefix+'Timeline"',prefix+'TimelineCache"'],
    ['external target',links,'Target="timelineCaches/inspection-period.xml"','TargetMode="External" Target="https://example.invalid/time.xml"'],
    ['missing target',links,'Target="timelineCaches/inspection-period.xml"','Target="timelineCaches/lost.xml"'],
    ['wrong role',links,prefix+'TimelineCache"',prefix+'timelineCache"'],
    ['cache reference URI',book,'D0CA8CA8-','D0CA8CF8-'],
    ['private pivot cache URI',book,'A2CB5862-','A2CB586F-'],
    ['private pivot marker URI',calendar,'5DA0FC9A-','5DA0FC9F-'],
    ['cache reference id',book,'r:id="rIdTimelineCache"','r:id="rId1"'],
    ['view reference URI',page,groupUri,'{00000000-0000-0000-0000-000000000000}'],
    ['duplicate view reference',page,'</x15:timelineRefs>','<x15:timelineRef/></x15:timelineRefs>'],
    ['cache namespace',cache,'2010/11/main','2010/11/other',true],
    ['view root',view,/x15:timelines/gu,'x15:views',true],
    ['empty view list',view,/<x15:timeline [^>]+\/>/u,'',true],
    ['orphan shape',drawing,name,'RenamedElsewhere'],
    ['orphan view',view,'cache="HarborInspectionPeriod"','cache="Ghost"'],
    ['level range',view,'level="2"','level="4"'],
    ['selection level range',view,'selectionLevel="3"','selectionLevel="4"'],
    ['required level',view,'level="2"','',true],
    ['invalid visibility',view,'showSelectionLabel="1"','showSelectionLabel="maybe"',true],
    ['invalid scroll position',view,'2025-12-02','2025-02-29',true],
    ['invalid built in style',view,'TimelineStyleLight2','TimelineStyleDark7'],
    ['invalid cache defined name',book,'#N/A','#REF!'],
    ['invalid calendar field',cache,'Inspected','Missing'],
    ['numeric field',cache,'Inspected','Amount'],
    ['broken report name',cache,'PortTotals','Ghost'],
    ['wrong consumer worksheet',cache,'tabId="2"','tabId="3"'],
    ['duplicate consumer',cache,'</x15:pivotTables>','<x15:pivotTable tabId="2" name="PORTTOTALS"/></x15:pivotTables>'],
    ['unsupported report version',report,'createdVersion="3"','createdVersion="2"'],
    ['consumer source mismatch',definition,'A1:E7','A1:E8'],
    ['report marked as timeline data',definition,'timelineData="0"','timelineData="1"'],
    ['state points to regular cache',cache,'pivotCacheId="77"','pivotCacheId="76"'],
    ['missing minimum version',cache,'minimalRefreshVersion="6"','',true],
    ['negative refresh version',cache,'lastRefreshVersion="6"','lastRefreshVersion="-1"',true],
    ['invalid filter type',cache,'filterType="unknown"','filterType="dateAround"',true],
    ['unexpected advanced filter',cache,'</x15:state>','</x15:state><x15:timelinePivotFilter id="0" fld="4"/>'],
    ['missing bounds',cache,/<x15:bounds [^>]+\/>/u,'',true],
    ['reversed bounds',cache,'2025-12-02','2026-05-01'],
    ['invalid day',cache,'2025-12-02','2026-02-30',true],
    ['invalid timezone',cache,'2025-12-02T00:00:00','2025-12-02T00:00:00+14:30',true],
    ['selection outside bounds',cache,'<x15:bounds','<x15:selection startDate="2025-11-21T00:00:00" endDate="2026-02-02T00:00:00"/><x15:bounds'],
    ['selection after bounds',cache,'</x15:state>','<x15:selection startDate="2026-02-01T00:00:00" endDate="2026-02-02T00:00:00"/></x15:state>',true],
    ['broken shared date',calendar,'2026-02-20T00:00:00','2026-02-30T00:00:00'],
  ];
  for(const [label,path,from,to,xsd]of invalid){
    const pkg=split();
    change(pkg,path,from,to);
    if(xsd)schemaInput.push([label,text(pkg[path]),false]);
    reject(pkg,label,/timeline|relationship|dangling/iu);
  }
  for(const [label,part,target]of [['cache','xl/timelineCaches/_rels/inspection-period.xml.rels','../timelines/inspection-window.xml'],
      ['view','xl/timelines/_rels/inspection-window.xml.rels','../timelineCaches/inspection-period.xml']]){
    const pkg=split();
    pkg[part]=xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      `<Relationship Id="rWrong" Type="${prefix}Timeline" Target="${target}"/></Relationships>`);
    reject(pkg,label+' invalid outgoing relationship',/outgoing relationship/u);
  }
  for(const [name,from,to]of [['wrong grouping type','groupBy="months"','groupBy="range"'],
      ['malformed group date','startDate="2026-01-01','startDate="2026-02-30'],
      ['reversed grouping','startDate="2026-01-01','startDate="2026-03-01']]){
    const pkg=unzipSync(readFileSync(join(root,originals[0])));
    change(pkg,'xl/pivotCache/shipment-cache.xml',from,to);
    reject(pkg,name,/timeline/iu);
  }
});


const schemas=process.env.MOKREW_XLSX_SCHEMA_ROOT;
if(schemas)test('Independent MS-XLSX section 5.3 schema for the actual timeline and cache parts',()=>{
  const code=String.raw`
import json,hashlib,re,sys
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1]).resolve()
data=(base/'ms-xlsx.txt').read_bytes()
ms=data.decode('utf-8')
assert '[MS-XLSX] - v20261118' in ms
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',ms,flags=re.S)
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'
xr='http://schemas.microsoft.com/office/spreadsheetml/2016/revision10'
def schema(name):
 return re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(name)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
section=schema(x15)
# Keep the complete timeline block and its original imported type identities.
xml=(section[:section.index('>')+1]+'<xsd:import namespace="'+x+'" schemaLocation="urn:sml"/>'+
     '<xsd:import namespace="'+xr+'" schemaLocation="urn:xr"/>'+section[section.index('<xsd:element name="timelines"'):])
legacy=et.parse(str(base/'schema4'/'sml.xsd')).getroot()
for item in et.parse(str(base/'schema4'/'shared-commonSimpleTypes.xsd')).getroot():
 if item.get('name') in ('ST_Xstring','ST_Guid'):legacy.append(item)
parts={'urn:sml':et.tostring(legacy),'urn:xr':schema(xr).replace('xlbasictypes.xsd','urn:sml').encode()}
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url not in parts:
   local=base/'schema4'/Path(url).name
   assert local.suffix=='.xsd' and local.is_file(),url
   parts[url]=local.read_bytes()
  return self.resolve_string(parts[url],ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
validator=et.XMLSchema(et.fromstring(xml.encode(),parser))
summary={'sourceSha256':hashlib.sha256(data).hexdigest(),
         'schemaSha256':hashlib.sha256(xml.encode()+b''.join(parts.values())).hexdigest(),'passed':0,'rejected':0}
for label,raw,expected in json.load(sys.stdin):
 ok=validator.validate(et.fromstring(raw.encode(),parser))
 assert ok==expected,(label,validator.error_log)
 summary['passed' if ok else 'rejected']+=1
print(json.dumps(summary))
`;
  const check=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,schemas],
    {input:JSON.stringify(schemaInput),encoding:'utf8'});
  assert.equal(check.status,0,check.stderr);
  reportData.xsd=JSON.parse(check.stdout);
  assert.equal(reportData.xsd.passed,40);
  assert.equal(reportData.xsd.rejected,schemaInput.filter(row=>row[2]===false).length);
});
