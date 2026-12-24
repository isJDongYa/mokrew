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
import { tree } from './document-check.mjs';
// MS-XLSX §§2.3.3, 2.3.4 and MS-ODRAWXML §§2.6, 2.7, 2.22.
// Build an offline non-worksheet PivotTable. The embedded worksheet is only the
// chart fallback. The pivot itself is reached from x15:pivotTableReferences.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive:unpack,writeOoxmlArchive:pack}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const file=join(fixtures,'pptx-07-tables-and-charts.pptx'),source=readFileSync(file);
const x='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const book='xl/workbook.xml',table='xl/pivotTables/overview.xml',cache='xl/pivotCache/definition.xml';
const fmt='{F40574EE-89B7-4290-83BB-5DA773EAF853}';
const xml=(entries,path)=>Buffer.from(entries.get(path)).toString();
const put=(entries,path,markup)=>entries.set(path,Buffer.from(markup));
function replace(entries,path,search,value){
  const before=xml(entries,path),changed=before.replace(search,value);
  assert.notEqual(changed,before,path);put(entries,path,changed);
}
const relationship=(id,kind,target)=>'<Relationship Id="'+id+'" Type="'+rel+'/'+kind+'" Target="'+target+'"/>';
const ext=(uri,body)=>'<ext uri="'+uri+'">'+body+'</ext>';
const series=[{name:'East',categories:['A','B'],values:[9,12]},{name:'West',categories:['A','B'],values:[15,16]}];
function embedded(input) {
  const entries=unpack(input);
  replace(entries,'[Content_Types].xml','</Types>',[[table,'pivotTable'],[cache,'pivotCacheDefinition'],['xl/connections.xml','connections']]
    .map(([part,kind])=>'<Override PartName="/'+part+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.'+kind+'+xml"/>').join('')+'</Types>');
  replace(entries,'xl/_rels/workbook.xml.rels','</Relationships>',relationship('rTable','pivotTable','pivotTables/overview.xml')+
    relationship('rCache','pivotCacheDefinition','pivotCache/definition.xml')+relationship('rConn','connections','connections.xml')+'</Relationships>');
  put(entries,'xl/pivotTables/_rels/overview.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    relationship('rCacheSource','pivotCacheDefinition','../pivotCache/definition.xml')+'</Relationships>');
  replace(entries,book,'</workbook>','<extLst xmlns:x15="'+x15+'">'+
    ext('{841E416B-1EF1-43B6-AB56-02D37102CBD5}','<x15:pivotCaches><pivotCache cacheId="7" r:id="rCache"/></x15:pivotCaches>')+
    ext('{983426D0-5260-488c-9760-48F4B6AC55F4}','<x15:pivotTableReferences><x15:pivotTableReference r:id="rTable"/></x15:pivotTableReferences>')+
    '</extLst></workbook>');
  put(entries,'xl/connections.xml','<connections xmlns="'+x+'"><connection id="1" name="Offline audit" type="5" refreshedVersion="6" '+
    'refreshOnLoad="0" background="0" savePassword="0" saveData="1"><dbPr connection="Provider=MSOLAP;Data Source=$Embedded$" '+
    'command="Audit" commandType="1"/><olapPr local="1"/></connection></connections>');
  put(entries,cache,'<pivotCacheDefinition xmlns="'+x+'" xmlns:x14="'+x14+'" xmlns:x15="'+x15+'" refreshOnLoad="0" enableRefresh="0" saveData="0">'+
    '<cacheSource type="external" connectionId="1"/><cacheFields count="3">'+
    '<cacheField name="[Region].[Name]" hierarchy="0"><sharedItems count="2"><s v="A"/><s v="B"/></sharedItems></cacheField>'+
    '<cacheField name="[Measures].[East]" hierarchy="1" databaseField="0"/><cacheField name="[Measures].[West]" hierarchy="2" databaseField="0"/></cacheFields>'+
    '<cacheHierarchies count="3">'+['[Region].[Name]','[Measures].[East]','[Measures].[West]'].map((name,i)=>
      '<cacheHierarchy uniqueName="'+name+'" measure="'+Number(i>0)+'" count="1"><fieldsUsage count="1"><fieldUsage x="'+i+'"/></fieldsUsage></cacheHierarchy>').join('')+
    '</cacheHierarchies><extLst>'+ext('{725AE2AE-9491-48BE-B2B4-4EB974FC3084}','<x14:pivotCacheDefinition pivotCacheId="21"/>')+
    ext('{ABF5C744-AB39-4b91-8756-CFA1BBC848D5}','<x15:pivotCacheIdVersion cacheIdSupportedVersion="6" cacheIdCreatedVersion="6"/>')+
    '</extLst></pivotCacheDefinition>');
  const data='<x15:pivotTableData rowCount="2" columnCount="2" cacheId="21">'+[0,1].map(row=>
    '<x15:pivotRow count="2">'+series.map(s=>'<x15:c><x15:v>'+s.values[row]+'</x15:v></x15:c>').join('')+'</x15:pivotRow>').join('')+'</x15:pivotTableData>';
  put(entries,table,'<pivotTableDefinition xmlns="'+x+'" xmlns:x15="'+x15+'" name="PivotAudit" cacheId="7" dataCaption="Values" rowGrandTotals="0" colGrandTotals="0">'+
    '<location ref="A1:C3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3">'+
    '<pivotField axis="axisRow"><items count="2"><item x="0"/><item x="1"/></items></pivotField><pivotField dataField="1"/><pivotField dataField="1"/></pivotFields>'+
    '<rowFields count="1"><field x="0"/></rowFields><rowItems count="2"><i><x/></i><i><x v="1"/></i></rowItems>'+
    '<colFields count="1"><field x="-2"/></colFields><colItems count="2"><i><x/></i><i i="1"><x v="1"/></i></colItems>'+
    '<dataFields count="2"><dataField name="East" fld="1"/><dataField name="West" fld="2"/></dataFields>'+
    '<extLst>'+ext('{44433962-1CF7-4059-B4EE-95C3D5FFCF73}',data)+'</extLst></pivotTableDefinition>');
  return pack(entries);
}
const chart=doc=>doc.ast().presentation.slides[0].elements.find(shape=>shape.id==='9001');
const target={slideId:'256',shapeId:'9001'};
const read=doc=>doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',...target,seriesIndex:0}}).pptx.chart;
function seed(){
  const doc=open(file,source);
  try{
    const created=doc.apply({kind:'presentation.addChart',...target,title:'Pivot audit',chartType:'bar',series,
      bounds:{x:400000,y:700000,width:5400000,height:2800000}});
    assert.ok(created.changed);
    const part=chart(doc).partPath,workbook=chart(doc).sourceWorkbook.partPath,entries=unpack(doc.serialize());
    entries.set(workbook,embedded(entries.get(workbook)));
    const content='<c:name>Sheet1!PivotAudit</c:name><c:fmtId val="1"/>';
    const chartExt=(uri,body)=>'<c:ext uri="'+uri+'">'+body+'</c:ext>';
    replace(entries,part,'<c:chartSpace ','<c:chartSpace xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart" '+
      'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart" ');
    replace(entries,part,'<c:chart>','<c:pivotSource>'+content+'</c:pivotSource><c:chart>');
    replace(entries,part,'<c:axPos val="l"/>','<c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="1"/>');
    replace(entries,part,'</c:valAx>','<c:extLst>'+chartExt(fmt,'<c15:numFmt formatCode="#,##0.00" sourceLinked="0"/>')+'</c:extLst></c:valAx>');
    replace(entries,part,'</c:chartSpace>','<c:extLst>'+
      chartExt('{723BEF56-08C2-4564-9609-F4CBC75E7E54}','<c15:pivotSource>'+content+'</c15:pivotSource>')+
      chartExt('{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}','<c14:pivotOptions><c14:dropZoneFilter val="0"/><c14:dropZoneData val="1"/><c14:dropZonesVisible val="1"/></c14:pivotOptions>')+
      chartExt('{E28EC0CA-F0BB-4C9C-879D-F8772B89E7AC}','<c16:pivotOptions16><c16:showExpandCollapseFieldButtons val="1"/></c16:pivotOptions16>')+
      '</c:extLst></c:chartSpace>');
    return {part,workbook,entries};
  }finally{doc.close()}
}
const field=(doc,key)=>chart(doc).chartFields?.find(field=>field.name===key);
mkdirSync(out,{recursive:true});
test('Non-worksheet PivotTable binding, legacy fallback and independent extension removal',()=>{
  const {entries,part,workbook}=seed();
  const input=pack(entries),path=join(out,'pivot-source.pptx');
  writeFileSync(path,input);
  const log={source:sha(source),input:sha(input),part,workbook,bookHash:sha(entries.get(workbook)),steps:[],negative:[]};
  const doc=open(path,readFileSync(path));
  try{
    const base=chart(doc);
    log.fields=base.chartFields;
    assert.deepEqual(read(doc).chartFields.items,base.chartFields);
    assert.equal(field(doc,'pivotSource').reference,'Sheet1!PivotAudit');
    assert.deepEqual(field(doc,'pivotSource').pivot,{status:'resolved',part:table,cachePart:cache,cacheId:'7',rowCount:2,columnCount:2});
    assert.deepEqual(field(doc,'pivotOptions').flags,{dropZoneFilter:false,dropZoneData:true,dropZonesVisible:true});
    assert.deepEqual(field(doc,'pivotOptions16').flags,{showExpandCollapseFieldButtons:true});
    assert.equal(field(doc,'numFmt').axisId,'100002');
    assert.equal(field(doc,'numFmt').value,'#,##0.00');
    const cmd=name=>({kind:'presentation.setChartExtension',...target,fieldId:field(doc,name).id,action:'remove'});
    const initial=doc.ast();
    assert.throws(()=>doc.apply(cmd('pivotSource')),/references the pivot source/u);
    assert.strictEqual(doc.ast(),initial);
    for(const name of ['pivotOptions16','pivotOptions','numFmt','pivotSource']) {
      const command=cmd(name),before=doc.ast(),fields=chart(doc).chartFields;
      assert.ok(doc.preflight(command).changed);
      assert.strictEqual(doc.ast(),before);
      const result=doc.apply(command);
      assert.deepEqual(result.changedParts,[part]);
      const after=doc.ast();
      assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
      assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
      const expected=fields.filter(item=>item.name!==name);
      const step={name,writes:[]};
      for(const archiveMode of ['full','incremental']){
        const filename='pivot-remove-'+name+'-'+archiveMode+'.pptx',saved=join(out,filename);
        writeFileSync(saved,doc.serialize({archiveMode}));
        const bytes=readFileSync(saved),actual=unpack(bytes),other=open(saved,bytes);
        try{
          assert.deepEqual([...actual.keys()].sort(),[...entries.keys()].sort());
          assert.deepEqual([...actual.keys()].filter(key=>sha(actual.get(key))!==sha(entries.get(key))),[part]);
          assert.deepEqual(chart(other).series,base.series);
          assert.deepEqual(chart(other).chartFields??[],expected);
          assert.deepEqual(read(other).chartFields?.items??[],expected);
          const markup=xml(actual,part);
          assert.match(markup,/<c:pivotSource><c:name>Sheet1!PivotAudit<\/c:name><c:fmtId val="1"\/><\/c:pivotSource>/u);
          assert.match(markup,/<c:numFmt formatCode="General"/u);
          const schema=validateOoxmlSchema(actual,[{path:part,contentType:'application/xml'}],'transitional');
          assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues.slice(0,2)));
          assert.equal(schema.checkedParts,1);
          step.writes.push({file:filename,sha256:sha(bytes),chartHash:sha(actual.get(part))});
        }finally{other.close()}
      }
      log.steps.push(step);
    }
  }finally{doc.close()}
  for(const [key,path,find,value] of [
    ['wrong-owner',book,'r:id="rTable"','r:id="rCache"'],['wrong-name',table,'PivotAudit','AnotherTable'],
    ['wrong-id',cache,'pivotCacheId="21"','pivotCacheId="23"'],['no-version',cache,'x15:pivotCacheIdVersion','x15:unknown'],
    ['range',table,'ref="A1:C3"','ref="C3:E5"'],['size',table,'rowCount="2"','rowCount="3"'],
  ]) {
    const changed=new Map(entries),nested=unpack(entries.get(workbook));
    replace(nested,path,find,value);changed.set(workbook,pack(nested));
    const data=pack(changed),other=open(key+'.pptx',data);
    try{
      assert.equal(field(other,'pivotSource').pivot.status,'unresolved');
      assert.deepEqual(other.serialize(),data);
      log.negative.push({key,sha256:sha(data)});
    }finally{other.close()}
  }
  assert.deepEqual(readFileSync(file),source);
  writeFileSync(join(out,'standard-chart-pivot.json'),JSON.stringify(log,null,2)+'\n');
});
