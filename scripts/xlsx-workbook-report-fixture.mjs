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
// In-memory workbook-only reports and OLAP slicer on the xlsx-63 fixture.
import assert from 'node:assert/strict';
import {strFromU8 as text,strToU8 as bytes} from 'fflate';
const x='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const r='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels='http://schemas.openxmlformats.org/package/2006/relationships';
const source='xlsx-63-pivot-chart-slicers-and-timeline.xlsx';
const wb='xl/workbook.xml',links='xl/_rels/workbook.xml.rels',types='[Content_Types].xml';
const olap='xl/pivotCache/slicer-only.xml',cube='xl/pivotCache/for-chart.xml',conn='xl/connections.xml';
const sheetPivot='xl/pivotTables/outline-layout.xml',cache='xl/slicerCaches/shipping-categories.xml',view='xl/slicers/shipping-views.xml';
const report='xl/pivotTables/chart-only.xml', second='xl/pivotTables/chart-second.xml';
const group=(guid,content)=>'<x:ext xmlns:x="'+x+'" xmlns:x14="'+x14+'" xmlns:x15="'+x15+'" xmlns:r="'+r+'" uri="{'+guid+'}">'+content+'</x:ext>';
const relation=(role,id,target)=>'<Relationship Type="'+r+'/'+role+'" Id="'+id+'" Target="'+target+'"/>';
function change(z,path,from,to){
  const xml=text(z[path]),after=xml.replace(from,to);
  assert.notEqual(after,xml,path+' '+from);
  return {...z,[path]:bytes(after)};
}
const pivotMarker='725AE2AE-9491-48BE-B2B4-4EB974FC3084',version='ABF5C744-AB39-4B91-8756-CFA1BBC848D5';
const marker=group(pivotMarker,'<x14:pivotCacheDefinition pivotCacheId="9104" slicerData="0"/>');
const versions=group(version,'<x15:pivotCacheIdVersion cacheIdSupportedVersion="5" cacheIdCreatedVersion="6"/>');
const common='<pivotCacheDefinition xmlns="'+x+'" saveData="0" recordCount="0" createdVersion="6">'+
  '<cacheSource type="external" connectionId="24"/><cacheFields count="1"><cacheField name="Region"/></cacheFields>'+
  '<cacheHierarchies count="1"><cacheHierarchy uniqueName="[Shipment].[Region]" count="2" allUniqueName="[Region].[All]"/></cacheHierarchies><extLst>';
const reportValues=group('44433962-1CF7-4059-B4EE-95C3D5FFCF73',
  '<x15:pivotTableData cacheId="9104" rowCount="2" columnCount="3">'+
  '<x15:pivotRow r="0" count="3"><x15:c i="0"><x15:v>42.5</x15:v><x15:x in="0" bc="FFEEFF00" fc="FF111111" b="1"/></x15:c>'+
  '<x15:c t="str"><x15:v>North_x0020_East</x15:v></x15:c><x15:c t="b"><x15:v>true</x15:v></x15:c></x15:pivotRow>'+
  '<x15:pivotRow count="3"><x15:c t="e"><x15:v>#N/A</x15:v></x15:c><x15:c t="bl"><x15:v/></x15:c>'+
  '<x15:c t="d"><x15:v>2026-02-28T13:05:07Z</x15:v></x15:c></x15:pivotRow></x15:pivotTableData>');
const server=group('C510F80B-63DE-4267-81D5-13C33094786E',
  '<x15:pivotTableServerFormats count="1"><x15:serverFormat culture="en-US" format="0.00"/></x15:pivotTableServerFormats>');
const reportPart=name=>'<pivotTableDefinition xmlns="'+x+'" cacheId="904" name="'+name+'" dataCaption="Metrics" createdVersion="6">'+
  '<location ref="A1:C2" firstHeaderRow="0" firstDataRow="0" firstDataCol="0"/>'+
  '<rowItems count="2"><i><x/></i><i><x/></i></rowItems><colItems count="3"><i><x/></i><i><x/></i><i><x/></i></colItems>'+
  '<extLst>'+group('962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2','<x14:pivotTableDefinition enableEdit="0"/>')+reportValues+server+'</extLst></pivotTableDefinition>';
function assemble(original){
  const extras=[[olap,'pivotCacheDefinition','SlicerOnly'],[cube,'pivotCacheDefinition','CubeReport'],
    [conn,'connections','Connection'],[report,'pivotTable','ChartTable'],[second,'pivotTable','Another']];
  let z=change(original,links,'</Relationships>',extras.map(([part,role,id])=>relation(role,id,part.slice(3))).join('')+'</Relationships>');
  z=change(z,types,'</Types>',extras.map(([path,role])=>
    '<Override PartName="/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.'+role+'+xml"/>').join('')+'</Types>');
  z=change(z,wb,'</x:extLst>',
    group('876F7934-8845-4945-9796-88D515C7AA90','<x14:pivotCaches><x:pivotCache cacheId="903" r:id="SlicerOnly"/></x14:pivotCaches>')+
    group('841E416B-1EF1-43B6-AB56-02D37102CBD5','<x15:pivotCaches><x:pivotCache cacheId="904" r:id="CubeReport"/></x15:pivotCaches>')+
    group('983426D0-5260-488C-9760-48F4B6AC55F4','<x15:pivotTableReferences><x15:pivotTableReference r:id="ChartTable"/><x15:pivotTableReference r:id="Another"/></x15:pivotTableReferences>')+'</x:extLst>');
  z[conn]=bytes('<connections xmlns="'+x+'"><connection id="24" name="Offline cube" type="5" refreshedVersion="6">'+
    '<dbPr connection="Provider=MSOLAP;Initial Catalog=Offline" command="Metrics" commandType="1"/><olapPr/></connection></connections>');
  z[olap]=bytes(common+group(pivotMarker,'<x14:pivotCacheDefinition pivotCacheId="9103" slicerData="1"/>')+'</extLst></pivotCacheDefinition>');
  z[cube]=bytes(common+marker+versions+'</extLst></pivotCacheDefinition>');
  z[report]=bytes(reportPart('ChartTotals'));
  z[second]=bytes(reportPart('ChartDetail'));
  for(const part of [report,second])z[part.replace('pivotTables/','pivotTables/_rels/')+'.rels']=bytes(
    '<Relationships xmlns="'+rels+'">'+relation('pivotCacheDefinition','cache','../pivotCache/for-chart.xml')+'</Relationships>');
  z[cache]=bytes('<x14:slicerCacheDefinition xmlns:x14="'+x14+'" name="ShippingDepartment" sourceName="[Shipment].[Region]">'+
    '<x14:data><x14:olap pivotCacheId="9103"><x14:levels count="2"><x14:level uniqueName="[Region].[All]" count="1"/>'+
    '<x14:level uniqueName="[Region].[Area]" count="2"><x14:ranges><x14:range startItem="0">'+
    '<x14:i n="[Area].[East]" nd="1"/><x14:i n="[Area].[North]"/></x14:range></x14:ranges></x14:level></x14:levels>'+
    '<x14:selections count="1"><x14:selection n="[Area].[North]"/></x14:selections></x14:olap></x14:data><x14:extLst>'+
    group('03082B11-2C62-411C-B77F-237D8FCFBE4C','<x15:slicerCachePivotTables><x14:pivotTable tabId="4294967295" name="ChartTotals"/>'+
      '<x14:pivotTable tabId="0" name="ChartDetail"/></x15:slicerCachePivotTables>')+
    group('470722E0-AACD-4C17-9CDC-17EF765DBC7E','<x15:slicerCacheHideItemsWithNoData count="1">'+
      '<x15:slicerCacheOlapLevelName uniqueName="[Region].[Area]" count="1"/></x15:slicerCacheHideItemsWithNoData>')+
    '</x14:extLst></x14:slicerCacheDefinition>');
  return change(z,view,'rowHeight=','level="1" rowHeight=');
}

export {source,assemble as assembleWorkbookReport,change as replaceReportXml};
export const reportParts={wb,links,olap,cube,conn,sheetPivot,cache,report,second};
export const reportExtensions={x15,versions,marker,server,reportValues};
