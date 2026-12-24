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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'data-bindings');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const dir=checkFiles.fixtures;
const names=readdirSync(dir).filter(file=>file.endsWith('.xlsx')).sort();
const bytes=file=>readFileSync(join(dir,file));
const read=id=>unzipSync(bytes(names.find(name=>name.startsWith('xlsx-'+id+'-'))));
const open=parts=>createXlsxDocumentSession('copy.xlsx',parts instanceof Uint8Array?parts:zipSync(parts),{preview:false});
const workbook='xl/workbook.xml', conn='xl/station-connections.xml', query='xl/cached-query.xml', table='xl/tables/soundings.xml';
const book='xl/externalLinks/upstream.xml', dde='xl/externalLinks/dde.xml', ole='xl/externalLinks/ole.xml';
const info='xl/sounding-maps.xml', single='xl/worksheet-soundings.xml', mapped='xl/tables/mapped-notes.xml';
const relationships='xl/_rels/workbook.xml.rels', sheetLinks='xl/worksheets/_rels/sheet1.xml.rels';
const report=doc=>doc.inspectPackage({view:'workbook-package',section:'data-sources'}).rows;
const sheetId='workbook:sheet:1';
function edit(parts,part,from,to) {
  const value=strFromU8(parts[part]);
  const next=value.replace(from,to);
  assert.notEqual(value,next,part+' '+from);
  return {...parts,[part]:strToU8(next)};
}
function rejected(parts,pattern) {
  assert.throws(()=>{
    const doc=open(parts);
    try { doc.compile({mode:'full'}); } finally { doc.close() }
  },pattern);
}
function round(doc,check) {
  for (const mode of ['incremental','full']) {
    const out=doc.compile({mode}).bytes;
    const after=open(out);
    try { check(after,unzipSync(out)); } finally { after.close() }
  }
}

// Each example is validated inside its actual global host. Exercise both schemas
// separately, including the distinction between a bad field and a missing import.
const connection='<connection name="Archive" id="1" refreshedVersion="1"/>';
const sources='<connections>'+connection+'</connections>';
const field='<queryTableField id="1"/>';
const fields='<queryTableFields>'+field+'</queryTableFields>';
const gone='<queryTableDeletedFields count="1"><deletedField name="old"/></queryTableDeletedFields>';
const refresh='<queryTableRefresh>'+fields+gone+'</queryTableRefresh>';
const queryXml='<queryTable name="Q" connectionId="1">'+refresh+'</queryTable>';
const ref='<externalReference r:id="a"/>';
const refs='<externalReferences>'+ref+'</externalReferences>';
const host='<workbook><sheets><sheet name="S" sheetId="1" r:id="s"/></sheets>'+refs+'</workbook>';
const link=xml=>'<externalLink>'+xml+'</externalLink>';
const labels='<sheetNames><sheetName val="S"/></sheetNames>';
const named='<definedNames><definedName name="N" sheetId="0"/></definedNames>';
const row='<row r="2"><cell r="B2"><v>2</v></cell></row>';
const cache='<sheetDataSet><sheetData sheetId="0">'+row+'</sheetData></sheetDataSet>';
const external=link('<externalBook r:id="b">'+labels+named+cache+'</externalBook>');
const values='<values><value><val>1</val></value></values>';
const ddeXml=link('<ddeLink ddeService="S" ddeTopic="T"><ddeItems><ddeItem>'+values+'</ddeItem></ddeItems></ddeLink>');
const oleXml=link('<oleLink progId="P" r:id="o"><oleItems><oleItem name="O"/></oleItems></oleLink>');
const schema='<Schema ID="s"><xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema"><xs:element name="x" type="xs:int"/></xs:schema></Schema>';
const map='<Map ID="1" Name="M" RootElement="x" SchemaID="s" ShowImportExportValidationErrors="0" AutoFit="1" Append="0" PreserveSortAFLayout="0" PreserveFormat="1"/>';
const mapXml='<MapInfo SelectionNamespaces="">'+schema+map+'</MapInfo>';
const bindingData='<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema"/>';
const dataBinding='<DataBinding DataBindingLoadMode="0">'+bindingData+'</DataBinding>';
const boundMapXml=mapXml.replace(map,map.slice(0,-2)+'>'+dataBinding+'</Map>');
const xmlPr=' mapId="1" xpath="/x" xmlDataType="int"/>';
const singleXml='<singleXmlCells><singleXmlCell id="1" connectionId="1" r="A1"><xmlCellPr id="1"><xmlPr'+xmlPr+'</xmlCellPr></singleXmlCell></singleXmlCells>';
const column='<table id="1" displayName="T" ref="A1:A3" tableType="xml"><tableColumns count="1"><tableColumn id="1" name="Col"><xmlColumnPr'+xmlPr+'</tableColumn></tableColumns></table>';
const dataRef='<dataRef ref="A1:A2" sheet="S"/>';
const dataRefs='<dataRefs count="1">'+dataRef+'</dataRefs>';
const consolidation='<worksheet><sheetData/><dataConsolidate>'+dataRefs+'</dataConsolidate></worksheet>';
const withSource=child=>sources.replace('/></connections>','>'+child+'</connection></connections>');
const dbPr='<dbPr connection="Test"/>';
const param='<parameter/>';
const params='<parameters>'+param+'</parameters>';
const selectedTables='<m/><s v="Daily"/><x v="2"/>';
const htmlTables='<tables count="3">'+selectedTables+'</tables>';
const webSource='<webPr>'+htmlTables+'</webPr>';
const textFields='<textFields><textField/></textFields>';
const textSource='<textPr>'+textFields+'</textPr>';
const formats=['general','text','MDY','DMY','YMD','MYD','DYM','YDM','skip','EMD'];
const qualifiers=['doubleQuote','singleQuote','none'];
const systems=['mac','win','dos','lin','other'];
const html=['none','rtf','all'];
const cases=[
  ['CT_DataConsolidate',consolidation,dataRefs,dataRefs+dataRefs,''],
  ['CT_DataRefs',consolidation,dataRefs,'<dataRefs><bad/></dataRefs>','<dataRefs count="0"/>'],
  ['CT_DataRef',consolidation,dataRef,'<dataRef id="a"/>','<dataRef r:id="a" name="Report"/>'],
  ['CT_DbPr',withSource(dbPr),'connection="Test"','','connection="Test" command="?" commandType="2" serverCommand="Test"'],
  ['CT_OlapPr',withSource('<olapPr/>'),'<olapPr/>','<olapPr rowDrillCount="-1"/>','<olapPr local="0" localRefresh="1" sendLocale="0" serverFill="1" serverNumberFormat="1" serverFont="1" serverFontColor="1"/>'],
  ['CT_Parameters',withSource(params),params,'<parameters/>','<parameters count="2"><parameter/><parameter/></parameters>'],
  ['CT_Parameter',withSource(params),param,'<parameter integer="2147483648"/>','<parameter sqlType="0" parameterType="prompt" refreshOnChange="0"/>'],
  ['CT_WebPr',withSource(webSource),webSource,'<webPr>'+htmlTables+htmlTables+'</webPr>','<webPr xml="0" sourceData="0" parsePre="0" consecutive="0" firstRow="0" xl97="0" textDates="0" xl2000="0" htmlTables="0" htmlFormat="none"/>'],
  ['CT_Tables',withSource(webSource),htmlTables,'<tables/>','<tables><x v="1"/></tables>'],
  ['CT_TableMissing',withSource(webSource),'<m/>','<m v="1"/>','<m></m>'],
  ['CT_XStringElement',withSource(webSource),'<s v="Daily"/>','<s/>','<s v="Data"/>'],
  ['CT_TextFields',withSource(textSource),textFields,'<textFields/>','<textFields count="1"><textField/></textFields>'],
  ['CT_TextField',withSource(textSource),'<textField/>','<textField position="-1"/>','<textField position="0" type="general"/>'],
  ['CT_Connections',sources,connection,'',connection+connection.replace('id="1"','id="2"').replace('Archive','Report')],
  ['CT_Connection',sources,'refreshedVersion="1"','refreshedVersion="256"','refreshedVersion="255" keepAlive="false" interval="0" reconnectionMethod="1" minRefreshableVersion="0" savePassword="0" new="0" deleted="0" onlyUseConnectionFile="0" saveData="false" background="false" refreshOnLoad="false" credentials="integrated"'],
  ['CT_QueryTable',queryXml,' name="Q"','',' name="Q" backgroundRefresh="true" refreshOnLoad="0" headers="1" rowNumbers="0" disableRefresh="0" firstBackgroundRefresh="0" growShrinkType="insertDelete" fillFormulas="false" removeDataOnSave="false" disableEdit="0" preserveFormatting="true" adjustColumnWidth="1" intermediate="false"'],
  ['CT_QueryTableRefresh',queryXml,fields+gone,gone+fields,fields],
  ['CT_QueryTableFields',queryXml,field,'<deletedField name="bad"/>',''],
  ['CT_QueryTableField',queryXml,' id="1"','',' id="1" name="Price" tableColumnId="0" dataBound="1" rowNumbers="0" clipped="0" fillFormulas="false"'],
  ['CT_QueryTableDeletedFields',queryXml,gone,'<queryTableDeletedFields count="0"/>','<queryTableDeletedFields count="2"><deletedField name="x"/><deletedField name="y"/></queryTableDeletedFields>'],
  ['CT_DeletedField',queryXml,'name="old"','','name="new"'],
  ['CT_ExternalReferences',host,ref,'',ref+'<externalReference r:id="b"/>'],
  ['CT_ExternalReference',host,'r:id="a"','id="a"','r:id="b"'],
  ['CT_ExternalLink',external,'</externalBook>','</externalBook><ddeLink ddeService="S" ddeTopic="T"/>','</externalBook><extLst/>'],
  ['CT_ExternalBook',external,labels+named+cache,cache+labels,''],
  ['CT_ExternalSheetNames',external,'<sheetName val="S"/>','','<sheetName/><sheetName val="S"/>'],
  ['CT_ExternalSheetName',external,'val="S"','bad="S"',''],
  ['CT_ExternalDefinedNames',external,'<definedName name="N" sheetId="0"/>','<sheetName/>',''],
  ['CT_ExternalDefinedName',external,'name="N" sheetId="0"','sheetId="0"','name="N" refersTo="S!A1"'],
  ['CT_ExternalSheetDataSet',external,'<sheetData sheetId="0">'+row+'</sheetData>','','<sheetData sheetId="0" refreshError="false"/>'],
  ['CT_ExternalSheetData',external,'<sheetData sheetId="0">','<sheetData>','<sheetData sheetId="0" refreshError="1">'],
  ['CT_ExternalRow',external,row,'<row/>','<row r="2"/>'],
  ['CT_ExternalCell',external,'r="B2"','t="bad"','t="n" vm="0"'],
  ['CT_DdeLink',ddeXml,'ddeTopic="T"','','ddeTopic="new"'],
  ['CT_DdeItems',ddeXml,'<ddeItem>'+values+'</ddeItem>','<oleItem name="x"/>',''],
  ['CT_DdeItem',ddeXml,values,values+values,''],
  ['CT_DdeValues',ddeXml,'<value><val>1</val></value>','','<value t="n"><val>1</val></value>'],
  ['CT_DdeValue',ddeXml,'<val>1</val>','<val/><val/>','<val/>'],
  ['CT_OleLink',oleXml,'r:id="o"','id="o"','r:id="p"'],
  ['CT_OleItems',oleXml,'<oleItem name="O"/>','<ddeItem/>',''],
  ['CT_OleItem',oleXml,'name="O"','','name="O" icon="false" advise="0" preferPic="false"'],
  ['CT_DataBinding',boundMapXml,'DataBindingLoadMode="0"','','DataBindingLoadMode="4" FileBinding="false" DataBindingName="Reporting" FileBindingName="Archive"'],
  ['CT_MapInfo',mapXml,schema+map,map+schema,schema+map+map.replace('ID="1"','ID="2"').replace('Name="M"','Name="N"')],
  ['CT_Schema',mapXml,'<xs:element name="x" type="xs:int"/>','<xs:invalid/>','<xs:element name="x"/>'],
  ['CT_Map',mapXml,'Append="0"','','Append="true"'],
  ['CT_SingleXmlCells',singleXml,/<singleXmlCell .*<\/singleXmlCell>/u,'','<singleXmlCell id="2" connectionId="2" r="C1"><xmlCellPr id="2"><xmlPr'+xmlPr+'</xmlCellPr></singleXmlCell>'],
  ['CT_SingleXmlCell',singleXml,'r="A1"','','r="C4"'],
  ['CT_XmlCellPr',singleXml,'<xmlCellPr id="1">','<xmlCellPr>','<xmlCellPr id="1" uniqueName="v">'],
  ['CT_XmlPr',singleXml,'mapId="1"','','mapId="4"'],
  ['CT_XmlColumnPr',column,'xpath="/x"','','xpath="/x" denormalized="0"'],
];
for (const family of ['strict','transitional']) test('P1 / P4 data grammar in actual hosts, '+family,()=>{
  const strict=family==='strict';
  const ns=strict?'http://purl.oclc.org/ooxml/spreadsheetml/main':'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const path='case.xml';
  const check=(label,value,pass=true)=>{
    const xml=value.replace(/^<(\w+)/u,'<$1 xmlns="'+ns+'" xmlns:r="'+rel+'"');
    const result=validateOoxmlSchema(new Map([[path,strToU8(xml)]]),[{path,contentType:'application/xml'}],family);
    assert.equal(result.checkedParts,1,label);
    assert.equal(result.invalidParts,pass?0:1,label+' '+value+' '+JSON.stringify(result.issues));
  };
  for (const [label,xml,from,invalid,alt] of cases) {
    check(label,xml);
    assert.notEqual(xml.replace(from,invalid),xml,label);
    check(label,xml.replace(from,invalid),false);
    assert.notEqual(xml.replace(from,alt),xml,label);
    check(label,xml.replace(from,alt));
  }
  const variants=[
    ['ST_DataConsolidateFunction',consolidation,'<dataConsolidate>','<dataConsolidate function="VALUE">',['average','count','countNums','max','min','product','stdDev','stdDevp','sum','var','varp']],
    ['ST_ParameterType',withSource(params),param,'<parameter parameterType="VALUE"/>',['prompt','value','cell']],
    ['ST_FileType',withSource(textSource),'<textPr>','<textPr fileType="VALUE">',systems],
    ['ST_Qualifier',withSource(textSource),'<textPr>','<textPr qualifier="VALUE">',qualifiers],
    ['ST_HtmlFmt',withSource(webSource),'<webPr>','<webPr htmlFormat="VALUE">',html],
    ['ST_ExternalConnectionType',withSource(textSource),'<textField/>','<textField type="VALUE"/>',formats],
    ['ST_DdeValueType',ddeXml,'<value>','<value t="VALUE">',['nil','b','n','e','str']],
    ['ST_GrowShrinkType',queryXml,'name="Q"','name="Q" growShrinkType="VALUE"',['insertDelete','insertClear','overwriteClear']],
    ['ST_CredMethod',sources,'name="Archive"','name="Archive" credentials="VALUE"',['integrated','none','stored','prompt']],
  ];
  for (const [label,xml,from,replace,choices] of variants) {
    for (const v of [...choices,'unknown']) check(label,xml.replace(from,replace.replace('VALUE',v)),choices.includes(v));
  }
  check('leftLabels is Transitional only',consolidation.replace('<dataConsolidate>','<dataConsolidate leftLabels="1">'),!strict);
  check('codePage is Transitional only',withSource('<textPr codePage="1252"/>'),!strict);
  const db='<dbPr connection="Report"/>';
  const connectionXml=children=>sources.replace('/></connections>','>'+children+'</connection></connections>');
  check('connection order',connectionXml(db+'<extLst/>'));
  check('connection order',connectionXml('<extLst/>'+db),false);
  check('connection child count',connectionXml(db+db),false);
  check('file binding child required',boundMapXml.replace(bindingData,''),false);
  check('file binding single child',boundMapXml.replace(bindingData,bindingData+bindingData),false);
  check('single binding per map',boundMapXml.replace(dataBinding,dataBinding+dataBinding),false);
  check('empty refresh fields',queryXml.replace(fields,'<queryTableFields count="0"/>'));
  check('external cell without cached v',external.replace('<v>2</v>',''));
  check('external cell single v',external.replace('<v>2</v>','<v>2</v><v/>'),false);
  check('DDE explicit defaults',ddeXml.replace('<ddeItem>','<ddeItem name="0" advise="0" ole="0" preferPic="0">')
    .replace('<values>','<values rows="1" cols="1">'));
  check('query refresh defaults',queryXml.replace('<queryTableRefresh>','<queryTableRefresh nextId="1" minimumVersion="0" headersInLastRefresh="1" fieldIdWrapped="0" preserveSortFilterLayout="1" unboundColumnsLeft="0" unboundColumnsRight="0">'));
  check('schema child required',mapXml.replace(schema,'<Schema ID="s"/>'),false);
  check('multiple query refreshes',queryXml.replace(refresh,refresh+refresh),false);
});

test('S-P04,06,09,14,19 · package ownership, explicit references, counts and missing parts',()=>{
  const base=read(70);
  const roles=[
    ['connections',conn,relationships,'rHarborConnection'],
    ['xmlMaps',info,relationships,'rMapDefinitions'],
    ['queryTable',query,'xl/tables/_rels/soundings.xml.rels','rSavedQuery'],
    ['tableSingleCells',single,sheetLinks,'rIndividualCells'],
    ['externalLink',book,relationships,'rArchivedReadings'],
  ];
  for (const [role,path,source,id] of roles) {
    const tag=strFromU8(base[source]).match(new RegExp('<Relationship Id="'+id+'"[^>]+/>','u'))[0];
    const mimeTag=strFromU8(base['[Content_Types].xml']).match(/<Override [^>]+\/>/gu)
      .find(item=>item.includes('"/'+path+'"'));
    const bad=edit(base,source,tag,tag.replace('Target=','TargetMode="External" Target='));
    rejected(bad,/internal|target|external|source/ui);
    rejected(edit(base,source,tag,tag+tag.replace(id,id+'2')),/duplicate|multiple/ui);
    const wrongOwner=source===relationships?sheetLinks:relationships;
    const misbound=edit(edit(base,source,tag,''),wrongOwner,'</Relationships>',tag.replace(/Target="[^"]+"/u,'Target="/'+path+'"')+'</Relationships>');
    rejected(misbound,/owner|duplicate|relationship|unbound|target/ui);
    const missing={...base};
    delete missing[path];
    rejected(missing,/internal|missing|not found|target|read/ui);
    rejected(edit(base,'[Content_Types].xml',mimeTag,mimeTag.replace(/ContentType="[^"]+"/u,'ContentType="application/other+xml"')),/content type|invalid|unsupported/ui);
    const local=role==='tableSingleCells'?'singleXmlCells':role==='xmlMaps'?'MapInfo':role;
    const wrongRoot=edit(edit(base,path,'<'+local+' ','<wrong '),path,'</'+local+'>','</wrong>');
    rejected(wrongRoot,/root|invalid|expected/ui);
    const out=path.replace(/\/([^/]+)$/u,'/_rels/$1.rels');
    const extra='<Relationship Id="outside" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" TargetMode="External" Target="https://example.invalid/"/>';
    const created='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+extra+'</Relationships>';
    rejected(out in base?edit(base,out,'</Relationships>',extra+'</Relationships>'):{...base,[out]:strToU8(created)},/outgoing/u);
  }
  rejected(edit(base,workbook,'<x:externalReference r:id="rArchivedDde"/>',''),/Unbound XLSX externalLink/u);
});

test('S-39 · field references and active connection names cannot dangle after editing',()=>{
  const base=read(70);
  for (const [p,a,b,pattern] of [
    [single,'connectionId="19"','connectionId="9"',/connectionId 9/u],
    [query,'connectionId="19"','connectionId="9"',/connectionId 9/u],
    [table,'connectionId="19"','connectionId="9"',/connectionId 9/u],
    [conn,'id="19"','deleted="true" id="19"',/connectionId 19/u],
    [query,'name="North gate"','name="Station"',/query field name/u],
    [query,'id="2"','id="1"',/query field id/u],
    [query,'count="2"','count="3"',/count/u],
    [query,'tableColumnId="2"','tableColumnId="3"',/tableColumnId/u],
    [table,'id="2"','queryTableFieldId="8" id="2"',/query field/u],
    [table,'id="2"','id="1"',/column id|table column/ui],
    [query,'</queryTableFields>','</queryTableFields>'+gone.replace('count="1"','count="2"'),/count/u],
    [table,'ref="A4:B8"','ref="A4:C8"',/range|columns|width/ui],
  ]) rejected(edit(base,p,a,b),pattern);
  const doc=open(base);
  try {
    const before=doc.state();
    assert.throws(()=>doc.apply({kind:'workbook.removeConnection',connectionId:19}),error=>
      [query,table,single].every(path=>error.message.includes(path)));
    assert.deepEqual(doc.state(),before);
    const cmd={kind:'sheet.setQueryTableRange',sheetId,part:query,range:'A4:B7'};
    assert.throws(()=>doc.apply({...cmd,range:'A4:C8'}),/columns/u);
    assert.deepEqual(doc.state(),before);
    doc.apply(cmd);
    doc.apply({kind:'workbook.setConnection',connectionId:19,background:false});
    round(doc,(after,out)=>{
      const rows=report(after);
      const q=rows.find(item=>item.kind==='query');
      assert.deepEqual([q.reference,q.connection,q.detail],['A4:B7','19',['Station · 1','North gate · 2']]);
      assert.equal(after.ast().workbook.connections[0].background,false);
      for (const key of [single,query,book,ole,dde]) assert.deepEqual(out[key],base[key],key);
    });
  } finally { doc.close() }
  const unused=open(read(110));
  try {
    unused.apply({kind:'workbook.removeConnection',connectionId:11});
    assert.equal(unused.ast().workbook.connections.length,0);
    assert.ok(unused.undo());
    assert.equal(unused.ast().workbook.connections.length,1);
    assert.ok(unused.redo());
    round(unused,(after,out)=>{
      assert.equal(after.ast().workbook.connections.length,0);
      assert(!('xl/calibration-connections.xml' in out));
      assert(!strFromU8(out[relationships]).includes('/connections"'));
    });
  } finally { unused.close() }
  const cubes=names.filter(name=>name.startsWith('xlsx-125-'));
  assert.equal(cubes.length,2);
  for (const file of cubes) {
    for (const name of ['Finance2','Sales']) {
      const parts=edit(unzipSync(bytes(file)),'xl/cube-connections.xml','name="Finance"','name="'+name+'"');
      const original=Buffer.from(zipSync(parts));
      const source=open(original);
      try {
        assert.deepEqual(source.serialize(),original);
        if (name==='Sales') assert.throws(()=>source.compile({mode:'full'}),/duplicate.*connection name Sales.*cube-connections.xml#2/ui);
        source.apply({kind:'workbook.setConnection',connectionId:2,background:false});
        if (name==='Sales') assert.throws(()=>source.compile({mode:'full'}),/duplicate.*connection name/ui);
        else round(source,after=>assert.equal(after.ast().workbook.connections[1].name,name));
      } finally { source.close() }
    }
  }
});

test('S-39 · offline external paths, unnamed sheets, scoped names, DDE and sparse cache addresses',()=>{
  const base=read(70);
  for (const [part,from,to,issue] of [
    [book,'r:id="rNorthBook"','r:id="wrong"',/wrong/u],
    [ole,'r:id="rArchivedObjectPath"','r:id="wrong"',/wrong/u],
    ['xl/externalLinks/_rels/upstream.xml.rels','/externalLinkPath"','/hyperlink"',/relationship/u],
    ['xl/externalLinks/_rels/ole.xml.rels','TargetMode="External"','TargetMode="Internal"',/external|target/ui],
    [book,'sheetId="0"','sheetId="8"',/sheetId/u],
    [book,'sheetId="1"','sheetId="8"',/sheetId/u],
    [book,'sheetId="1"','sheetId="0"',/duplicate.*sheetId/u],
    [book,'r="B5"','r="B4"',/external cell/u],
    [book,'r="B5"','r="A5"',/external cell/u],
    [book,'r="B5"','r="XFE5"',/external cell/u],
    [book,'t="str"','t="inlineStr"',/inlineStr/u],
    [dde,'rows="2"','rows="3"',/DDE value count/u],
  ]) rejected(edit(base,part,from,to),issue);
  const uncached=open(edit(base,book,/<sheetDataSet>[^]*?<\/sheetDataSet>/u,''));
  try {
    round(uncached,after=>{
      assert.equal(after.ast().workbook.externalReferences[0].cache.values,0);
      assert.equal(report(after).filter(item=>item.kind==='external-cell').length,0);
    });
  } finally { uncached.close() }
  const blankName=open(edit(base,book,' val="North Station"',''));
  try {
    assert.deepEqual(blankName.ast().workbook.externalReferences[0].sheetNames,['','Harbor History']);
    round(blankName,after=>assert.equal(report(after).find(r=>r.reference==='A2'&&r.kind==='external-cell').sheet,'Harbor History'));
  } finally { blankName.close() }
  const target=join(dir,'xlsx-87-authorized-metrology.xlsx');
  const withSource=edit(base,'xl/externalLinks/_rels/upstream.xml.rels',/Target="[^"]+"/u,'Target="'+pathToFileURL(target).href+'"');
  const missing=edit(withSource,book,' r="B5"','');
  const original=Buffer.from(zipSync(missing));
  const doc=open(original);
  try {
    const before=doc.state();
    const refs=doc.ast().workbook.externalReferences;
    assert.deepEqual(refs.map(item=>item.kind),['externalBook','ddeLink','oleLink']);
    assert.deepEqual(refs[0].cache,{values:5,unresolvedCells:1,definedNames:[
      {name:'ObservedDepth',refersTo:"'North Station'!$A$5",sheetId:0},
    ]});
    assert.deepEqual(report(doc).filter(item=>item.kind==='external-cell').map(item=>item.reference),['A5',undefined,'C5','D5','A2']);
    assert.throws(()=>doc.apply({kind:'workbook.refreshLinkedWorkbook',part:book,path:target,base64:readFileSync(target).toString('base64')}),/without a cell address/u);
    assert.deepEqual(doc.state(),before);
    assert.deepEqual(doc.serialize(),original);
    // CT_ExternalCell/@r is optional in ECMA-376. Preserve the omission
    // without guessing the column or redirecting a refresh.
    round(doc,(after,output)=>{
      assert.equal(after.ast().workbook.externalReferences[0].cache.unresolvedCells,1);
      assert.deepEqual(output[book],missing[book]);
    });
  } finally { doc.close() }
});

test('S-P06 / S-P19 · schema, map, XPath, namespace, repetition and single-cell targets',async()=>{
  const base=read(81);
  for (const [p,a,b,pattern] of [
    [info,'SchemaID="ArchiveRecordSchema"','SchemaID="none"',/SchemaID .*none/u],
    [info,'<Schema ID="ArchiveRecordSchema"','<Schema ID="HarborSoundingSchema"',/duplicate XML Schema ID/u],
    [info,'<Map ID="2"','<Map ID="01"',/Duplicate XML mapping ID/u],
    [info,'RootElement="archive"','RootElement="missing"',/RootElement/u],
    [info,'Namespace="urn:harbor:archive"','Namespace="urn:harbor:wrong"',/namespace mismatch/u],
    [info,'<xs:element name="depth"','<xs:bad name="depth"',/sounding-maps.xml/u],
    [single,'r="A11"','r="B5"',/target/u],
    [single,'r="B5"','r="XFE1"',/singleXmlCell/u],
    [single,'<singleXmlCell id="2"','<singleXmlCell id="1"',/singleXmlCell id/u],
    [single,'mapId="2"','mapId="3"',/mapId 3/u],
    [single,'/a:archive','/unknown:archive',/prefix/u],
    [single,'/a:archive','/h:archive',/root/u],
    [single,'/h:depth','/a:depth',/field namespace/u],
    [single,'/h:station/h:depth','/h:observation/h:verified',/Repeated XML field/u],
    [mapped,'id="2" name="SoundingXmlMap"','id="1" name="SoundingXmlMap"',/Duplicate XLSX table id/u],
    [mapped,'displayName="SoundingXmlMap"','displayName="SoundingsReadings"',/Duplicate XLSX table displayName/u],
    [mapped,'name="Observation"','name="ID"',/Duplicate XLSX table column name/u],
    [mapped,'mapId="1"','mapId="9"',/mapId 9/u],
    [mapped,'/h:verified','/h:missing',/Undeclared XML mapping field/u],
    [mapped,'/@id','/@missing',/Undeclared XML mapping attribute/u],
    [mapped,'/@id','/@h:id',/attribute namespace/u],
    [mapped,'@form =','@wrong =',/Undeclared XML mapping attribute/u],
    [mapped,'@form =','@h:form =',/attribute namespace/u],
    [mapped,'/h:verified','/h:verified/@bad/x',/final XML binding step/u],
    [mapped,'/h:verified','/z:verified',/prefix/u],
  ]) rejected(edit(base,p,a,b),pattern);
  const bound=edit(base,info,'PreserveFormat="1"/>','PreserveFormat="1"><DataBinding FileBinding="true" ConnectionID="19" DataBindingLoadMode="1"><xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema"/></DataBinding></Map>');
  rejected(edit(bound,info,'DataBindingLoadMode="1"','DataBindingLoadMode="5"'),/DataBindingLoadMode/u);
  for (const key of ['DataBindingName','FileBindingName']) {
    const named=edit(bound,info,'<DataBinding ','<DataBinding '+key+'="Reports" ');
    const another=edit(named,info,'PreserveFormat="1"/>','PreserveFormat="1"><DataBinding '+key+'="Reports" DataBindingLoadMode="4"><xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema"/></DataBinding></Map>');
    rejected(another,new RegExp(key));
  }
  rejected(edit(bound,info,' ConnectionID="19"',''),/Invalid XLSX ConnectionID/u);
  rejected(edit(bound,info,'ConnectionID="19"','ConnectionID="8"'),/connectionId 8/u);
  const extra=open(bound);
  try {
    assert.throws(()=>extra.apply({kind:'workbook.removeConnection',connectionId:19}),/sounding-maps.xml/u);
    extra.compile({mode:'full'});
  } finally { extra.close() }
  const doc=open(base);
  try {
    const before=await doc.readWorkbookView({view:'xmlMap'});
    assert.deepEqual(before.maps.map(item=>item.bindings.length),[4,1]);
    const action={kind:'sheet.updateTable',sheetId:'workbook:sheet:2',tableId:'workbook:sheet:2:table:'+mapped,name:'RenamedArchive'};
    doc.apply(action);
    for (const mode of ['incremental','full']) {
      const out=doc.compile({mode}).bytes;
      const after=open(out);
      try {
        assert.deepEqual((await after.readWorkbookView({view:'xmlMap'})).maps,before.maps);
        const serialized=unzipSync(out);
        assert.match(strFromU8(serialized[mapped]),/displayName="RenamedArchive"/u);
        assert.deepEqual(serialized[info],base[info]);
        assert.deepEqual(serialized[single],base[single]);
      } finally { after.close() }
    }
  } finally { doc.close() }
});

test('S-39 · omitted optional fields, explicit query defaults, deleted names and both conformance classes',()=>{
  const base=read(70);
  let p=edit(base,query,' name="Station"','');
  p=edit(p,query,'</queryTableFields>','</queryTableFields>'+gone);
  p=edit(p,query,' backgroundRefresh="0"','');
  p=edit(p,query,'id="2"','id="2" dataBound="true" clipped="false" fillFormulas="0" rowNumbers="0"');
  p=edit(p,book,'r="A5" t="n"','r="A5"');
  p=edit(p,dde,/<ddeItem .*<values rows="2" cols="2">[^]*?<\/values>/u,'<ddeItem>'+values);
  p=edit(p,ole,'icon="1"','icon="false" advise="0" preferPic="false"');
  const doc=open(p);
  try {
    for(const family of ['strict','transitional']) {
      doc.apply({kind:'document.setConformance',conformance:family});
      round(doc,after=>{
        const model=after.ast().workbook;
        assert.equal(model.conformance,family);
        assert.deepEqual(model.externalReferences.map(item=>item.pathRelationshipId),['rNorthBook',undefined,'rArchivedObjectPath']);
        const [q]=model.advancedData.queryTables;
        assert.deepEqual([q.deletedFields,q.backgroundRefresh,q.disableRefresh,q.fields[0].name],[['old'],true,true,undefined]);
        assert.deepEqual(q.fields.map(f=>[f.dataBound,f.rowNumbers,f.fillFormulas,f.clipped]),[[true,false,false,false],[true,false,false,false]]);
        const rows=report(after);
        const matrix=rows.find(r=>r.kind==='dde');
        assert.deepEqual([matrix.title,matrix.rows,matrix.columns],['0',1,1]);
        assert.equal(rows.find(r=>r.kind==='dde-value').dataType,'n');
        assert.equal(rows.find(r=>r.kind==='external-cell'&&r.reference==='A5').dataType,'n');
      });
    }
  } finally { doc.close() }
});

test('Data binding load modes and every credential, query growth and DDE type survive both modes and families',()=>{
  const credentials=['integrated','none','stored','prompt'];
  const growth=['insertDelete','insertClear','overwriteClear'];
  const typed=[['nil',''],['b','1'],['n','2.5'],['e','#REF!'],['str','River']];
  for (const [load,[type,value]] of typed.entries()) {
    const cred=credentials[load%credentials.length];
    const grow=growth[load%growth.length];
    const binding='<DataBinding DataBindingLoadMode="'+load+'"'+(load===0?'':' FileBinding="false"')+'>'+bindingData+'</DataBinding>';
    let parts=edit(read(70),info,'PreserveFormat="1"/>','PreserveFormat="1">'+binding+'</Map>');
    if (cred!=='stored') parts=edit(parts,conn,'credentials="stored"','credentials="'+cred+'"');
    parts=edit(parts,query,'name="SurveyImport"','name="SurveyImport" growShrinkType="'+grow+'"');
    parts=edit(parts,dde,'<value t="n"><val>21.25</val>','<value t="'+type+'"><val>'+value+'</val>');
    const doc=open(parts);
    try {
      for (const family of ['strict','transitional']) {
        doc.apply({kind:'document.setConformance',conformance:family});
        round(doc,(after,out)=>{
          assert.equal(after.ast().workbook.conformance,family);
          assert.equal(report(after).find(item=>item.kind==='dde-value').dataType,type);
          assert.ok(strFromU8(out[conn]).includes('credentials="'+cred+'"'));
          assert.ok(strFromU8(out[query]).includes('growShrinkType="'+grow+'"'));
          assert.ok(strFromU8(out[info]).includes('DataBindingLoadMode="'+load+'"'));
          assert.equal(strFromU8(out[info]).includes('FileBinding="false"'),load!==0);
        });
      }
    } finally { doc.close() }
  }
});

test('P1 18.13 · connection subtypes, parameter payloads, text columns, HTML table names and missing entries',()=>{
  const allParameters='<parameters count="6"><parameter prompt="Kind"/><parameter parameterType="cell" cell="A1"/>'+
    ['integer="1"','boolean="false"','string="a"','double="1.5"'].map(attr=>'<parameter parameterType="value" '+attr+'/>').join('')+
    '</parameters>';
  const fieldList=formats.map((type,i)=>'<textField type="'+type+'" position="'+i+'"/>').join('');
  const record=(id,body)=>'<connection id="'+id+'" name="Source '+id+'" refreshedVersion="1">'+body+'</connection>';
  const records=record(20,dbPr+'<olapPr local="0" serverFont="true"/>'+allParameters)
    +html.map((key,i)=>record(21+i,webSource.replace('<webPr>','<webPr htmlFormat="'+key+'">'))).join('')
    +systems.map((key,i)=>record(24+i,'<textPr fileType="'+key+'" qualifier="'+qualifiers[i%3]+'"><textFields count="10">'+fieldList+'</textFields></textPr>')).join('');
  const parts=edit(read(70),conn,'</connections>',records+'</connections>');
  for (const [from,to,pattern] of [
    ['parameters count="6"','parameters count="7"',/parameters count/u],
    ['tables count="3"','tables count="2"',/tables count/u],
    ['textFields count="10"','textFields count="1"',/textFields count/u],
    ['integer="1"','integer="1" string="x"',/parameter payload/u],
    ['integer="1"','',/parameter payload/u],
    ['cell="A1"','prompt="Kind"',/parameter payload/u],
    ['prompt="Kind"','boolean="true"',/parameter payload/u],
  ]) rejected(edit(parts,conn,from,to),pattern);
  const doc=open(parts);
  try {
    for (const family of ['strict','transitional']) {
      doc.apply({kind:'document.setConformance',conformance:family});
      round(doc,(after,out)=>{
        const data=after.ast().workbook.connections;
        assert.equal(data.length,10);
        assert.equal(data[1].source.commandType,2);
        assert.ok(data.every(item=>item.policy==='inert-no-auto-refresh'));
        assert.ok(data.every(item=>item.conflictingTextEncodings===undefined));
        const xml=strFromU8(out[conn]);
        for (const key of [...formats,...systems,...qualifiers,...html]) assert.ok(xml.includes('="'+key+'"'),key);
        assert.ok(xml.includes('serverFont="true"'));
        assert.ok(xml.includes('<m/><s v="Daily"/><x v="2"/>'));
        assert.ok(xml.includes(allParameters));
      });
    }
  } finally { doc.close() }
  const conflicts=names.filter(name=>/^xlsx-(90-|110-strict-)/u.test(name));
  assert.equal(conflicts.length,3);
  for (const name of conflicts) {
    const data=open(bytes(name));
    try {
      const expected=name.includes('transitional')?['fileType','characterSet','codePage']:['fileType','characterSet'];
      round(data,after=>assert.deepEqual(after.ast().workbook.connections[0].conflictingTextEncodings,expected));
    } finally { data.close() }
  }
});

test('Real data parts, source and full output · all relationships, 14 removed names and 6 sparse caches',()=>{
  // Keep the named fixture checks stable when other round trips add files.
  const intake = ['connections', 'queryTable', 'tableSingleCells', 'xmlMaps'];
  const expected = new Map([
    ['10',['externalLink']], ['133',['externalLink']],
    ...['62','67','73','81','101'].map(id => [id, intake]),
    ...['110','125-harbor-detached','125-harbor-in-workbook','90-strict','90-transitional'].map(id => [id,['connections']]),
    ...['70','77','87','94'].map(id => [id, [...intake, ...Array(['70','94'].includes(id) ? 3 : 4).fill('externalLink')].sort()]),
  ]);
  const checked = [];
  const sparse = new Set(['10','133','70','77','87','94']);
  for(const name of names) {
    const data=bytes(name);
    if (data[0]!==0x50) continue;
    const parts=unzipSync(data);
    const selected=[];
    for(const [key,content] of Object.entries(parts)) {
      if (!key.endsWith('.rels')) continue;
      for(const tag of strFromU8(content).matchAll(/<(?:\w+:)?Relationship\s[^>]+>/gu)) {
        const role=/\bType="[^"]+\/(connections|xmlMaps|externalLink|queryTable|tableSingleCells)"/u.exec(tag[0])?.[1];
        if (!role) continue;
        const target=/\bTarget="([^"]+)"/u.exec(tag[0])[1];
        const owner=key.replace('/_rels/','/').slice(0,-5);
        const path=new URL(target,'file:///'+owner).pathname.slice(1);
        assert.ok(parts[path],name+' '+path);
        selected.push({path,role,contentType:'application/xml'});
      }
    }
    if (!selected.length) continue;
    const id = [...expected.keys()].find(key => name.startsWith('xlsx-' + key + '-'));
    const roles = selected.map(p => p.role).sort();
    if (id) {
      assert.deepEqual(roles, expected.get(id), name);
      expected.delete(id);
    }
    const doc=open(data);
    try {
      const family=doc.ast().workbook.conformance;
      const output=unzipSync(doc.compile({mode:'full'}).bytes);
      const after=open(output);
      try {
        assert.deepEqual(after.ast().workbook.externalReferences,doc.ast().workbook.externalReferences,name);
        assert.deepEqual(after.ast().workbook.connections,doc.ast().workbook.connections,name);
        assert.deepEqual(after.ast().workbook.advancedData.queryTables,doc.ast().workbook.advancedData.queryTables,name);
        for(const p of [parts,output]) {
          const result=validateOoxmlSchema(new Map(Object.entries(p)),selected,family);
          assert.equal(result.checkedParts,selected.length,name);
          assert.deepEqual(result.issues,[],name);
        }
      } finally { after.close() }
    } finally { doc.close() }
    const connection=selected.find(p=>p.role==='connections');
    if (connection) {
      rejected(edit(parts,connection.path,/\sname="[^"]+"/u,''),/connection name is missing/u);
    }
    const cache=selected.find(p=>p.role==='externalLink'&&/<(?:\w+:)?cell\s/u.test(strFromU8(parts[p.path])));
    if (cache) {
      const partial=edit(parts,cache.path,/(<(?:\w+:)?cell\s[^>]*?)\br="[^"]+"/u,'$1');
      const input=Buffer.from(zipSync(partial));
      const copy=open(input);
      try {
        assert.deepEqual(copy.serialize(),input);
        assert.equal(copy.ast().workbook.externalReferences.find(item=>item.partPath===cache.path).cache.unresolvedCells,1);
        copy.apply({kind:'sheet.setCell',sheet:sheetId,cell:'XFD21',value:4});
        round(copy,(after,output)=>{
          assert.equal(after.ast().workbook.externalReferences.find(item=>item.partPath===cache.path).cache.unresolvedCells,1);
          assert.deepEqual(output[cache.path],partial[cache.path]);
        });
      } finally { copy.close() }
      sparse.delete(id);
    }
    checked.push({ name, roles, removedName: Boolean(connection), sparseCache: Boolean(cache) });
  }
  assert.deepEqual([...expected.keys()], [], 'missing data bindings');
  assert.deepEqual([...sparse], [], 'missing sparse cache checks');
  writeFileSync(join(checkFiles.output, 'bindings.json'), JSON.stringify(checked, null, 2) + '\n');
  console.log('Checked data relationships for', checked.length, 'workbooks');
});
