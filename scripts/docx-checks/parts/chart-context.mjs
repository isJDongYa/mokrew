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
import { input as testRoot } from './fixture.mjs';
// File-level tests of ChartML extension slots and real fallback series.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {open,act,roundtrip,at,attr,tree,sha,record,pack,sample,out,nodes,children,parsed} from './fixture.mjs';
const base=sample('docx-45-pressure-trends-during-drawdown.docx'),parts=unzipSync(base);
const part='word/charts/inspection-pressure.xml',book='word/embeddings/Microsoft_Excel_Sheet1.xlsx';
const c='http://schemas.openxmlformats.org/drawingml/2006/chart';
const c15='http://schemas.microsoft.com/office/drawing/2012/chart';
const c14='http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
const c16='http://schemas.microsoft.com/office/drawing/2014/chart';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const chart=ast=>ast.word.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId==='11').image.chart;
const cmd=removeExtension=>({kind:'word.updateChart',drawingId:'11',removeExtension});
const root=strFromU8(parts[part]).replaceAll('-2068027336','11').replaceAll('-2113994440','22')
 .replace('<c:chartSpace ','<c:chartSpace xmlns:c14="'+c14+'" xmlns:c15="'+c15+'" xmlns:c16="'+c16+'" xmlns:mc="'+mc+'" ');
const ext=(uri,body)=>'<c:ext uri="{'+uri+'}">'+body+'</c:ext>';
const list=body=>'<c:extLst>'+body+'</c:extLst>';
const alt='<mc:AlternateContent><mc:Choice Requires="c14"><c14:style val="110"/></mc:Choice>'+
 '<mc:Fallback><c:style val="10"/></mc:Fallback></mc:AlternateContent>';
const style=root.replace('<c:style val="10"/>',alt);
const option14=ext('781A3756-C4B2-4CAC-9D66-4F8BD8637D16','<c14:pivotOptions><c14:dropZoneFilter val="1"/>'+
 '<c14:dropZoneData val="0"/><c14:dropZonesVisible val="1"/></c14:pivotOptions>');
const option16=ext('E28EC0CA-F0BB-4C9C-879D-F8772B89E7AC','<c16:pivotOptions16><c16:showExpandCollapseFieldButtons val="1"/></c16:pivotOptions16>');
const pivot=ext('723BEF56-08C2-4564-9609-F4CBC75E7E54','<c15:pivotSource><c:name>PortTotals</c:name><c:fmtId val="1"/></c15:pivotSource>');
const fmt=code=>list(ext('F40574EE-89B7-4290-83BB-5DA773EAF853','<c15:numFmt formatCode="'+code+'" sourceLinked="0"/>'));
const auto=list(ext('E218EAE0-A670-482B-9A64-EF95B99D9540','<c15:autoCat val="1"/>'));
const filter='02D57815-91ED-43CB-92C2-25804820EDAC';
const pts=(pairs,n=3)=>'<c:ptCount val="'+n+'"/>'+pairs.map(([i,v])=>'<c:pt idx="'+i+'"><c:v>'+v+'</c:v></c:pt>').join('');
const labels='<c:cat><c:strLit>'+pts([[0,'1'],[2,'3']])+auto+'</c:strLit></c:cat>';
const hidden=ext(filter,'<c15:categoryFilterExceptions><c15:categoryFilterException><c15:sqref>\'Review Data\'!$B$3</c15:sqref>'+
 '<c15:invertIfNegative val="0"/></c15:categoryFilterException></c15:categoryFilterExceptions>');
const filtered=style.replace(/<c:cat>[\s\S]*?<\/c:cat>/u,labels)
 .replace('<c:pt idx="1"><c:v>39</c:v></c:pt>','').replace('</c:ser>',()=>list(hidden)+'</c:ser>');
const data=(body,workbook=parts[book])=>pack({...parts,[part]:strToU8(body),[book]:workbook});
const rows=[];
function snapshot(ast){
 const source=chart(ast).plots[0],xml=tree(ast,part);
 return {axes:source.axisIds,series:source.series.map(s=>({index:s.index,order:s.order,name:s.name,categories:s.categories,
  values:s.values,ref:s.valueFormula})),indexes:nodes(xml,'pt',c).map(n=>attr(n,'idx').value)};
}
function verifyInput(label,body,workbook){
 const bytes=data(body,workbook),session=open(label+'.docx',bytes);
 try {
  const model=chart(session.ast()),source=snapshot(session.ast());
  const slots=model.extensions??[];
  if(slots.length)assert.deepEqual(session.read({scope:'charts',id:'11',limit:50}).word.chart.extensions.items,slots);
  return {slots,bytes,source};
 }finally{session.close()}
}
// MS-XLSX §2.3.3 and §2.6.87: place the pivot on the workbook, not
// the worksheet. Keep a private, disconnected, saved cache for the test.
const xlsx=readFileSync(join(testRoot,'__echoink_document_fixtures__','xlsx','xlsx-117-shared-harbor-pivot.xlsx'));
const x=unzipSync(xlsx);
const pt='xl/pivotTables/echoInkPivot1.xml',cache='xl/pivotCache/echoInkCache1.xml';
const x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const local=(uri,body)=>'<ext uri="{'+uri+'}">'+body+'</ext>';
const pivotExt='<extLst xmlns:x15="'+x15+'" xmlns:r="'+rel+'">'+
 local('841E416B-1EF1-43b6-AB56-02D37102CBD5','<x15:pivotCaches><pivotCache cacheId="1" r:id="rId6"/></x15:pivotCaches>')+
 local('983426D0-5260-488c-9760-48F4B6AC55F4','<x15:pivotTableReferences><x15:pivotTableReference r:id="nwpt"/></x15:pivotTableReferences>')+
 '</extLst>';
const cacheExt='<extLst xmlns:x14="'+x14+'" xmlns:x15="'+x15+'">'+
 local('725AE2AE-9491-48BE-B2B4-4EB974FC3084','<x14:pivotCacheDefinition pivotCacheId="1"/>')+
 local('ABF5C744-AB39-4b91-8756-CFA1BBC848D5','<x15:pivotCacheIdVersion cacheIdSupportedVersion="6" cacheIdCreatedVersion="6"/>')+
 '</extLst>';
const wrels='xl/_rels/workbook.xml.rels';
// Remove the other pivot in this fixture variant so that the copied
// cache does not serve an unrelated worksheet.
delete x['xl/worksheets/_rels/sheet2.xml.rels'];
delete x['xl/worksheets/_rels/sheet3.xml.rels'];
delete x['xl/pivotTables/echoInkPivot2.xml'];
delete x['xl/pivotTables/_rels/echoInkPivot2.xml.rels'];
x['[Content_Types].xml']=strToU8(strFromU8(x['[Content_Types].xml']).replace(/<Override [^<>]*?echoInkPivot2.xml[^<>]*?\/>/u,''));
x[pt]=strToU8(strFromU8(x[pt]).replace('ref="A3:B6"','ref="A1:B4"'));
x[cache]=strToU8(strFromU8(x[cache]).replace(/<cacheSource[^>]*>[\s\S]*?<\/cacheSource>/u,
 '<cacheSource type="external"/>').replace('</pivotCacheDefinition>',cacheExt+'</pivotCacheDefinition>'));
x['xl/workbook.xml']=strToU8(strFromU8(x['xl/workbook.xml']).replace(/<pivotCaches>[\s\S]*?<\/pivotCaches>/u,pivotExt));
x[wrels]=strToU8(strFromU8(x[wrels]).replace('</Relationships>',
 '<Relationship Id="nwpt" Type="'+rel+'/pivotTable" Target="pivotTables/echoInkPivot1.xml"/></Relationships>'));
const nonWorksheet=pack(x);
assert.equal((Object.keys(x).filter(k=>k.endsWith('.rels')&&strFromU8(x[k]).includes('/echoInkPivot1.xml'))).join(','),wrels);
assert.equal(attr(at(parsed(strFromU8(x[pt])),'location'),'ref').value,'A1:B4');
assert.equal(attr(at(parsed(strFromU8(x[pt])),'pivotTableDefinition'),'name').value,'PortTotals');
assert.equal(attr(at(parsed(strFromU8(x[cache])),'cacheSource'),'type').value,'external');
const group='<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Sum of Amount</c:v></c:tx>'+
 '<c:cat><c:strLit>'+pts([[0,'North'],[1,'South']],2)+'</c:strLit></c:cat>'+
 '<c:val><c:numLit><c:formatCode>General</c:formatCode>'+pts([[0,80],[1,130]],2)+'</c:numLit></c:val></c:ser>';
const pivotBase=root.replace(/<c:ser>[\s\S]*?<\/c:ser>/gu,'')
 .replace('<c:grouping val="clustered"/>','<c:grouping val="clustered"/>'+group)
 .replace('val="70.0"','val="180.0"').replace('Pressure (kPa)','Sum of Amount').replace('Valve pressure by batch','Port totals');
const withSource=pivotBase.replace('</c:chartSpace>',list(pivot+option14+option16)+'</c:chartSpace>');
const withAxes=withSource.replace('</c:catAx>',fmt('0.00')+'</c:catAx>').replace('</c:valAx>',fmt('#,##0.000')+'</c:valAx>');
const dates=pack({...x,[cache]:strToU8(strFromU8(x[cache]).replace('<cacheField name="Port" numFmtId="0">','<cacheField name="Day" numFmtId="14">')
 .replace(/<sharedItems[^>]+><s v="North"\/><s v="South"\/><\/sharedItems>/u,
 '<sharedItems count="2" containsSemiMixedTypes="0" containsString="0" containsDate="1" containsNonDate="0"><d v="2026-01-02T00:00:00"/><d v="2026-01-20T00:00:00"/></sharedItems>'))});
const extraAxes=withSource.replaceAll('c:barChart','c:bar3DChart')
 .replace('</c:bar3DChart>','<c:axId val="33"/></c:bar3DChart>')
 .replace(/<c:catAx>[\s\S]*?<\/c:catAx>/u,'<c:dateAx><c:axId val="11"/><c:scaling/><c:axPos val="b"/><c:crossAx val="22"/>'+
  '<c:baseTimeUnit val="days"/>'+fmt('yyyy-mm-dd')+'</c:dateAx>')
 .replace(/<c:cat>[\s\S]*?<\/c:cat>/u,'<c:cat><c:numLit><c:formatCode>yyyy-mm-dd</c:formatCode>'+pts([[0,46024],[1,46042]],2)+'</c:numLit></c:cat>')
 .replace('</c:plotArea>','<c:serAx><c:axId val="33"/><c:scaling/><c:axPos val="r"/><c:crossAx val="11"/>'+fmt('0.0000')+'</c:serAx></c:plotArea>');
function verifyPivot(workbook,dated){
 const files=unzipSync(workbook),body=parsed(strFromU8(files['xl/workbook.xml']));
 const source=at(body,'pivotTableReference',x15);
 assert.equal(attr(source,'id',rel).value,'nwpt');
 const rels=nodes(parsed(strFromU8(files[wrels])),'Relationship');
 const target=id=>'xl/'+attr(rels.find(f=>attr(f,'Id').value===id),'Target').value;
 assert.equal(target('nwpt'),pt);
 const definition=parsed(strFromU8(files[pt])),info=parsed(strFromU8(files[cache]));
 const id=attr(at(definition,'pivotTableDefinition'),'cacheId').value;
 assert.equal(id,attr(at(info,'pivotCacheDefinition',x14),'pivotCacheId').value);
 const pointer=at(at(body,'pivotCaches',x15),'pivotCache');
 assert.equal(attr(pointer,'cacheId').value,id);assert.equal(target(attr(pointer,'id',rel).value),cache);
 const labels=children(at(info,'sharedItems')).map(c=>attr(c,'v').value);
 assert.deepEqual(labels,dated?['2026-01-02T00:00:00','2026-01-20T00:00:00']:['North','South']);
 const records=parsed(strFromU8(files[Object.keys(files).find(n=>/^xl\/pivotCache\/.*Records.*xml$/iu.test(n))]));
 const sums=[0,0];
 for(const row of nodes(records,'r')){
  const cells=children(row);
  sums[Number(attr(cells[0],'v').value)]+=Number(attr(cells[3],'v').value);
 }
 assert.deepEqual(sums,[80,130]);
 return {table:pt,cache,id,labels,sums};
}

const validate=async(bytes,name)=>{
 const s=open(name+'.docx',bytes);
 try{
  const check=await s.validateSchema(undefined,part);
  assert.equal(check.checkedParts,1);
  assert.equal(check.issueCount,0,JSON.stringify(check.issues.slice(0,2)));
 }finally{s.close()}
};
function mustReject(bytes,slot){
 const s=open('negative.docx',bytes);
 try{
   assert.ok(!chart(s.ast()).extensions?.some(f=>f.key===slot.key));
   const before=s.ast();assert.throws(()=>s.apply(cmd(slot)),/missing|stale/i);
   assert.strictEqual(s.ast(),before);
 }finally{s.close()}
}
const trimmed=body=>body.replace(alt,'<c:style val="10"/>').replace(/<c:extLst>[\s\S]*?<\/c:extLst>/gu,'');
for(const [label,body,workbook,selection] of [
 ['style',style,parts[book],['style']],['auto',filtered,parts[book],['autoCat']],
 ['format',withAxes,nonWorksheet,['numFmt','pivotOptions','pivotOptions16']],
 ['source',withSource.replace(option14+option16,''),nonWorksheet,['pivotSource']],
 ['extra',extraAxes,dates,['numFmt']],
]){
 const {slots,source,bytes}=verifyInput(label,body,workbook);
 const old=verifyInput(label+'-fallback',trimmed(body),workbook);
 assert.deepEqual(old.slots,[]);assert.deepEqual(old.source,source);
 assert.equal(slots.length,{style:1,auto:4,format:5,source:1,extra:5}[label]);
 if(label==='auto')assert.deepEqual(slots.filter(s=>s.source==='2012').map(s=>[s.name,s.cell]),[
   ['categoryFilterExceptions',"'Review Data'!$B$3"],['invertIfNegative',"'Review Data'!$B$3"]]);
 const primary=slots.filter(slot=>selection.includes(slot.name));
 assert.equal(primary.length,label==='format'?4:label==='extra'?2:1);
 await validate(bytes,label+'-input');
 await validate(old.bytes,label+'-legacy');
 for(const slot of primary){
   const name=slot.host+'-'+slot.name;
   const expected=slots.filter(item=>item.key!==slot.key);
   const expectedValue={style:'110',autoCat:'1',pivotSource:'PortTotals',pivotOptions:'dropZoneFilter=1,dropZoneData=0,dropZonesVisible=1',
     pivotOptions16:'showExpandCollapseFieldButtons=1',numFmt:({catAx:'0.00',valAx:'#,##0.000',dateAx:'yyyy-mm-dd',serAx:'0.0000'})[slot.host]};
   assert.equal(slot.value,expectedValue[slot.name]);
   if(label==='style'){
    assert.equal(slot.fallback,10);
    mustReject(data(body.replace('val="110"','val="119"')),slot);
    mustReject(data(body.replace('Requires="c14"','Requires="c15"')),slot);
   }else if(label==='auto'){
    assert.deepEqual(source.series[0].categories,['1','3']);assert.deepEqual(source.series[0].values,[42,52]);
    mustReject(data(body.replace(list(hidden),'')),slot);
    mustReject(data(body.replace('E218EAE0','E218EAE1')),slot);
   }else{
    assert.deepEqual(source.series[0].categories,label==='extra'?['46024','46042']:['North','South']);
    assert.deepEqual(source.series[0].values,[80,130]);
    const bad=body.replace({numFmt:'F40574EE',pivotSource:'723BEF56',pivotOptions:'781A3756',pivotOptions16:'E28EC0CA'}[slot.name],
       'BAD00001');
    mustReject(data(slot.name==='numFmt'?body.replace(pivot,''):bad,workbook),slot);
   }
   const result=roundtrip(name,bytes,s=>{
     const before=s.ast();
     if(['format','extra'].includes(label))assert.throws(()=>s.apply(cmd(slots.find(t=>t.name==='pivotSource'))),/dependent/);
     assert.throws(()=>s.apply(cmd({...slot,signature:'outdated'})),/stale/i);assert.strictEqual(s.ast(),before);
     act(s,cmd(slot));assert.throws(()=>s.apply(cmd(slot)),/missing/i);
     return {base:sha(base),...(workbook!==parts[book]?{inputWorkbook:sha(xlsx),pivot:verifyPivot(workbook,label==='extra')}:{}),target:slot,prior:slots,legacy:sha(old.bytes)};
   },(ast,saved,cold)=>{
     const xml=tree(ast,part),model=chart(ast);
     assert.deepEqual(snapshot(ast),source);assert.deepEqual(model.extensions??[],expected);
     if(label==='style'){
       assert.equal(nodes(xml,'AlternateContent',mc).length,0);
       assert.equal(attr(at(xml,'style',c)).value,'10');
     }
     if(label==='source')assert.equal(nodes(xml,'pivotSource',c15).length,0);
     if(label==='auto'){
       assert.equal(nodes(xml,'autoCat',c15).length,0);
       assert.equal(at(xml,'sqref',c15).children[0].value,"'Review Data'!$B$3");
     }
     if(['format','extra'].includes(label)){
       assert.equal(at(xml,'name',c).children[0].value,'PortTotals');
       assert.equal(attr(at(xml,'numFmt',c),'formatCode').value,'0');
       assert.equal(nodes(at(xml,slot.host,c),slot.name,slot.name==='pivotOptions'?c14:slot.name==='pivotOptions16'?c16:c15).length,0);
     }
     if(cold){
       const embedded=unzipSync(saved)[book];
       assert.equal(sha(embedded),sha(workbook));
       if(workbook!==parts[book])verifyPivot(embedded,label==='extra');
     }
     return {source,remaining:expected.map(x=>x.key),workbook:sha(workbook)};
   });
   for(const mode of ['incremental','full'])await validate(readFileSync(join(out,name+'-'+mode+'.docx')),name+'-'+mode);
   rows.push(result);console.log(name);
 }
}
if(rows.length)record('chart-context',rows);
