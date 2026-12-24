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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('shared-xml', { iso: true });
const { childOoxmlElements,parseOoxmlXml,decodeOoxmlXmlSource } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { validateXlsxPackageForSave } = await xlsxPart('spreadsheet/validation.js');

const fixtures=runFiles.fixtures;
const read=id=>unzipSync(readFileSync(join(fixtures,readdirSync(fixtures).find(f=>f.startsWith('xlsx-'+id+'-')&&f.endsWith('.xlsx')&&(![87,101].includes(id)||f.includes('harbor'))))));
const rel='http://schemas.openxmlformats.org/package/2006/relationships';
const tr='http://schemas.openxmlformats.org/officeDocument/2006';
const sr='http://purl.oclc.org/ooxml/officeDocument';
const types='[Content_Types].xml',bookRels='xl/_rels/workbook.xml.rels';
const propType='application/vnd.openxmlformats-officedocument.customXmlProperties+xml';
const external='https://xml.example.invalid/offline-only';
const property='metadata/survey.properties';
const binding='metadata/_rels/survey.data.rels';
const ident='{C2CC5861-836B-404B-B41F-7F1F190EB855}';
const readAgent=(book,scope,extra={})=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const catalog=book=>readAgent(book,'extensions',{limit:100}).items;
const verify=parts=>validateXlsxPackageForSave(new Map(Object.entries(parts)));
const append=(parts,path,token,addition)=>change(parts,path,token,addition+token);
function change(parts,path,from,to){
  const before=strFromU8(parts[path]),after=before.replace(from,to);
  assert.notEqual(before,after,path);
  parts[path]=strToU8(after);
}
function link(base,id,role,target){
  return '<Relationship Id="'+id+'" Type="'+base+'/relationships/'+role+'" Target="'+target+'"/>';
}
function build(family){
  const book=blank('SharedXml.xlsx');
  if(family==='strict')book.apply({kind:'document.setConformance',conformance:family});
  const parts=unzipSync(book.serialize());
  book.close();
  const base=family==='strict'?sr:tr;
  append(parts,bookRels,'</Relationships>',
    link(base,'data','customXml','../metadata/survey.data')+
    link(base,'caps','customXml','../metadata/producer.xml')+
    link(base,'bib','customXml','../metadata/books.xml'));
  append(parts,types,'</Types>','<Override PartName="/metadata/survey.data" ContentType="application/xml"/>'+
    '<Override PartName="/'+property+'" ContentType="'+propType+'"/>');
  parts['metadata/survey.data']=strToU8('<station xmlns="urn:example:reading"><name>private-raw-value</name></station>');
  parts['metadata/producer.xml']=strToU8('<additionalCharacteristics xmlns="'+base+'/characteristics">'+
    '<characteristic name="numColumns" relation="le" val="10000"/></additionalCharacteristics>');
  parts['metadata/books.xml']=strToU8('<b:Sources xmlns:b="'+base+'/bibliography"><b:Source><b:Tag>Harbor</b:Tag>'+
    '<b:SourceType>Book</b:SourceType><b:Title>Channel depths</b:Title></b:Source></b:Sources>');
  parts[property]=strToU8('<p:datastoreItem xmlns:p="'+base+'/customXml" p:itemID="'+ident+'">'+
    '<p:schemaRefs><p:schemaRef p:uri="urn:example:reading"/><p:schemaRef p:uri="'+external+'"/></p:schemaRefs></p:datastoreItem>');
  parts[binding]=strToU8('<Relationships xmlns="'+rel+'">'+link(base,'props','customXmlProps','survey.properties')+'</Relationships>');
  return parts;
}
const inspect=(book,family)=>{
  const entries=catalog(book);
  const data=entries.find(item=>item.relationshipId==='data');
  assert.equal(data.kind,'customXml');
  assert.equal(data.itemID,ident);
  assert.equal(data.rootName,'station');
  assert.equal(data.rootNamespace,'urn:example:reading');
  assert.equal(data.partPath,'metadata/survey.data');
  assert.equal(data.propertiesRelationshipId,'props');
  assert.equal(data.propertiesPart,property);
  assert.deepEqual(data.schemaRefs,['urn:example:reading',external]);
  assert.equal(data.readOnly,true);
  assert.equal(data.policy,'preserve-payload');
  assert.equal(JSON.stringify(entries).includes('private-raw-value'),false);
  assert.equal(readAgent(book,'package',{part:property}).part.access,'read-only');
  assert.equal(readAgent(book,'package',{part:'metadata/survey.data'}).part.access,'read-only');
  assert.equal(entries.find(row=>row.kind==='bibliography').rootNamespace,(family==='strict'?sr:tr)+'/bibliography');
  assert.equal(entries.find(row=>row.kind==='additionalCharacteristics').rootNamespace,(family==='strict'?sr:tr)+'/characteristics');
  const start=readAgent(book,'extensions',{limit:1});
  assert.equal(start.nextOffset,1);
  assert.deepEqual(entries.map((_,offset)=>readAgent(book,'extensions',{offset,limit:1}).items[0]),entries);
};
for(const family of ['transitional','strict']) {
  for (const [edition,key] of [['ECMA','MOKREW_XLSX_SCHEMA_ROOT'],['2026','MOKREW_XLSX_2026_SCHEMA_ROOT']]){
    const root=process.env[key];
    if (!root)continue;
    test('S-49 '+family+' independently checks all shared vocabularies against '+edition+' XSD',()=>{
      const parts=build(family);
      for(const [name,schema,attr] of [[property,'customXmlDataProperties','p:itemID'],
        ['metadata/books.xml','bibliography','b:SourceType'],['metadata/producer.xml','additionalCharacteristics','relation']]){
        const file=join(root,family==='strict'?'schema1':'schema4','shared-'+schema+'.xsd');
        const validate=input=>spawnSync('xmllint',['--nonet','--noout','--schema',file,'-'],{input});
        const good=validate(parts[name]);
        assert.equal(good.status,0,String(good.stderr));
        const bad=validate(strFromU8(parts[name]).replaceAll(attr,attr+'Invalid'));
        assert.equal(bad.status,3,String(bad.stderr));
      }
    });
  }

  test('S-49 '+family+' resolves shared vocabularies and business XML through declared roles, including non-XML suffixes',()=>{
    const parts=build(family);
    verify(parts);
    const book=open('storage.xlsx',zipSync(parts),{preview:false});
    try {
      inspect(book,family);
      book.apply({kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'C3',value:'edited'});
      for(const mode of ['incremental','full']){
        const copy=book.compile({mode}).bytes;
        const after=unzipSync(copy);
        for(const key of Object.keys(parts).filter(path=>path.startsWith('metadata/')||path===bookRels))assert.deepEqual(after[key],parts[key],key);
        const loaded=open('copy.xlsx',copy);
        try{inspect(loaded,family)}finally{loaded.close()}
      }
      for(const target of [family==='strict'?'transitional':'strict',family]){
        book.apply({kind:'document.setConformance',conformance:target});
        const saved=book.compile({mode:'full'}).bytes;
        const after=unzipSync(saved);
        assert.deepEqual(after['metadata/survey.data'],parts['metadata/survey.data']);
        verify(after);
        const copy=open('class.xlsx',saved);
        try{inspect(copy,target)}finally{copy.close()}
      }
    } finally {book.close()}
  });

  test('S-49 '+family+' rejects invalid relationship sources, targets, types and schema fields',()=>{
    const base=family==='strict'?sr:tr;
    const sheetRels='xl/worksheets/_rels/sheet1.xml.rels';
    const bad=(mutate,reason)=>{
      const parts=build(family);
      mutate(parts);
      assert.throws(()=>verify(parts),reason);
    };
    bad(p=>p[sheetRels]=strToU8('<Relationships xmlns="'+rel+'">'+link(base,'bad','customXml','../../metadata/books.xml')+'</Relationships>'),/originate at the workbook/u);
    bad(p=>append(p,bookRels,'</Relationships>',link(base,'wrong','customXmlProps','../metadata/survey.properties')),/originate at an XML store/u);
    bad(p=>change(p,binding,'Target="survey.properties"','TargetMode="External" Target="'+external+'"'),/internal customXmlProps/u);
    bad(p=>change(p,bookRels,'Target="../metadata/books.xml"','TargetMode="External" Target="'+external+'"'),/internal customXml/u);
    bad(p=>change(p,types,propType,'application/xml'),/customXmlProperties/u);
    bad(p=>{
      change(p,bookRels,/Type="[^"]+\/customXml"/gu,'Type="urn:example:unknown"');
      change(p,binding,/Type="[^"]+\/customXmlProps"/u,'Type="urn:example:unknown-properties"');
    },/Missing customXmlProps/u);
    bad(p=>change(p,types,'survey.data" ContentType="application/xml"','survey.data" ContentType="text/xml"'),/Expected application\/xml/u);
    bad(p=>change(p,property,/datastoreItem/gu,'datastoreOther'),/datastore/u);
    bad(p=>change(p,property,ident,'MISSING'),/itemID/u);
    bad(p=>change(p,property,'p:itemID','itemID'),/itemID/u);
    bad(p=>change(p,property,'p:uri','uri'),/schemaRef uri/u);
    bad(p=>change(p,property,'p:schemaRef p:uri','p:badRef p:uri'),/survey.properties/u);
    bad(p=>change(p,'metadata/books.xml','<b:Source>','<b:Source bad="1">'),/books.xml/u);
    bad(p=>change(p,'metadata/producer.xml','relation="le"','relation="bogus"'),/producer.xml/u);
    bad(p=>change(p,'metadata/books.xml',base+'/bibliography',(base===sr?tr:sr)+'/bibliography'),/Unexpected bibliography/u);
    bad(p=>append(p,binding,'</Relationships>',link(base,'child','customXmlProps','survey.properties')),/Duplicate customXmlProps/u);
    bad(p=>append(p,binding,'</Relationships>',link(base,'child','theme','books.xml')),/outgoing XML storage/u);
    bad(p=>p['metadata/_rels/survey.properties.rels']=strToU8('<Relationships xmlns="'+rel+'">'+link(base,'child','theme','books.xml')+'</Relationships>'),/outgoing XML property/u);
    for(const [file,role] of [['books','bibliography'],['producer','additionalCharacteristics']])bad(p=>{
      p['metadata/other.xml']=p['metadata/'+file+'.xml'];
      append(p,bookRels,'</Relationships>',link(base,'other','customXml','../metadata/other.xml'));
    },new RegExp('Duplicate '+role));
    bad(p=>{
      p['metadata/other.properties']=p[property];
      p['metadata/_rels/books.xml.rels']=strToU8('<Relationships xmlns="'+rel+'">'+link(base,'child','customXmlProps','other.properties')+'</Relationships>');
      append(p,types,'</Types>','<Override PartName="/metadata/other.properties" ContentType="'+propType+'"/>');
    },/Duplicate custom XML itemID/u);
  });
}

test('S-49 workbook, package and unrelated custom parts stay distinct on real workbooks',t=>{
  for (const id of [54,62,64,67,70,73,77,81,87,94,101]){
    const parts=read(id);
    const book=open('sample.xlsx',zipSync(parts),{preview:false});
    try {
      const entries=catalog(book).filter(r=>r.kind==='customXml');
      const problems=readAgent(book,'diagnostics',{limit:100}).items.filter(row=>row.code==='XLSX_XML_STORAGE');
      if(id===64){
        assert.deepEqual(entries,[]);
        assert.deepEqual(problems.map(v=>[v.relationshipId,v.outsideWorkbook]),[['rCurrentSurvey',true]]);
      }else if(id===54){
        assert.deepEqual(entries.map(v=>[v.partPath,v.rootName]),[['customXml/estuary-notes.data','worksheet']]);
        assert.deepEqual(problems,[]);
      }else{
        assert.equal(entries.length,id===73||id===81?2:1);
        const source=entries.find(row=>row.rootName==='station');
        assert.equal(source.itemID,ident);
        assert.deepEqual(source.schemaRefs,['urn:harbor:sounding']);
        assert.deepEqual(problems,[]);
      }
      const sheet=book.ast().workbook.sheets[0].id;
      book.apply({kind:'sheet.setCell',sheet,cell:'AA2',value:id});
      for(const mode of ['incremental','full']){
        const bytes=book.compile({mode}).bytes;
        const output=unzipSync(bytes);
        for(const name of Object.keys(parts).filter(path=>path.startsWith('customXml/')))
          assert.deepEqual(output[name],parts[name],id+':'+name);
        const copy=open('copy.xlsx',bytes,{preview:false});
        try {
          assert.deepEqual(catalog(copy).filter(r=>r.kind==='customXml'),entries);
          assert.equal(readAgent(copy,'cell',{sheetId:sheet,cell:'AA2'}).cell.value,id);
        } finally {copy.close()}
      }
      t.diagnostic('sample '+id+' XML stores '+entries.length+', outside-workbook records '+problems.length);
    }finally{book.close()}
  }
});

function relationships(source,path){
  const root=childOoxmlElements(parseOoxmlXml(decodeOoxmlXmlSource(source[path]),path))[0];
  assert.equal(root.name.namespaceUri,rel);
  return childOoxmlElements(root,rel,'Relationship')
    .map(row=>Object.fromEntries(row.attributes.map(attr=>[attr.name.qualifiedName,attr.value])))
    .filter(row=>path!==bookRels||row.Type!==tr+'/relationships/calcChain');
}

function withHistory(){
  const parts=read(81),history=read(55);
  const xml=key=>strFromU8(history[key]);
  for(const name of Object.keys(history).filter(path=>path.startsWith('xl/revisions/')))parts[name]=history[name];
  const rels=xml(bookRels).match(/<Relationship [^>]*Target="revisions\/[^>]+>/gu);
  const definitions=xml(types).match(/<Override PartName="\/xl\/revisions\/[^>]+>/gu);
  assert.equal(rels.length,2);
  assert.equal(definitions.length,4);
  append(parts,types,'</Types>',definitions.join(''));
  append(parts,bookRels,'</Relationships>',rels.join(''));
  // Use the identities of the two active worksheets in the last history
  // batch. Historical sheet 12 was deleted and must not acquire a new target.
  change(parts,'xl/workbook.xml','sheetId="1"','sheetId="42"');
  change(parts,'xl/workbook.xml','sheetId="2"','sheetId="7"');
  change(parts,'xl/volatile-readings.xml','s="1"','s="42"');
  change(parts,'xl/inspection-order.xml',/ i="1"/gu,' i="42"');
  return parts;
}

for(const history of [false,true])test('C-097 mapped edits, typed import, unrelated edits, XML export and undo with history='+history,async()=>{
  const parts=history?withHistory():read(81);
  const input=readFileSync(join(fixtures,'xlsx-81-harbor-xml-import.xml'));
  const book=open('source.xlsx',zipSync(parts));
  const view=(doc,action)=>doc.readWorkbookView({view:'xmlMap',...action});
  const source=await view(book);
  const [one,two]=book.ast().workbook.sheets.map(s=>s.id);
  const metadata=catalog(book).filter(r=>r.kind==='xml-map'||r.kind==='xml-binding');
  const revision=catalog(book).filter(r=>r.kind.startsWith('revision-'));
  const urls=['xl/sounding-maps.xml','xl/worksheet-soundings.xml','xl/tables/mapped-notes.xml'];
  const untouched=Object.keys(parts).filter(name=>urls.includes(name)||(name.endsWith('.rels')&&name!==bookRels)||
    name.startsWith('customXml/')||name.startsWith('xl/revisions/'));
  const readCell=(doc,sheetId,cell)=>readAgent(doc,'cell',{sheetId,cell}).cell.value;
  const xml=doc=>view(doc,{action:'export',mapId:'1'}).then(r=>r.xml);
  const compare=async(doc)=>{
    assert.deepEqual(await view(doc),source);
    const items=catalog(doc);
    assert.deepEqual(items.filter(r=>r.kind==='xml-map'||r.kind==='xml-binding'),metadata);
    assert.deepEqual(items.filter(r=>r.kind.startsWith('revision-')),revision);
    assert.deepEqual(doc.ast().workbook.revisionHistory,book.ast().workbook.revisionHistory);
    assert.equal(readCell(doc,two,'B4'),'New <value> & review');
    assert.equal(readCell(doc,two,'A4'),'0007');
    assert.equal(readCell(doc,one,'B5'),27.625);
    assert.equal(readCell(doc,one,'AA2'),822);
    const output=await xml(doc);
    assert.match(output,/New &lt;value&gt; &amp; review/u);
    assert.match(output,/id="0007"/u);
    assert.match(output,/<h:depth>27\.625<\/h:depth>/u);
    assert.equal(output.includes('822'),false);
  };
  try {
    assert.equal(source.maps.length,2);
    const headers=metadata.filter(row=>row.kind==='xml-map');
    assert.deepEqual(headers.map(row=>[row.mapId,row.schemaId,row.bindings]),[['1','HarborSoundingSchema',4],['2','ArchiveRecordSchema',1]]);
    const fields=metadata.filter(row=>row.kind==='xml-binding');
    assert.deepEqual(fields.map(row=>[row.mapId,row.xpath,row.sheetId,row.first,row.last,row.type,row.readOnly]),
      source.maps.flatMap(map=>map.bindings.map(row=>[map.id,row.xpath,row.sheetId,row.first,row.last,row.type,true])));
    assert.ok(fields.every(row=>row.cellAccess==='per-cell'));
    assert.equal(fields.filter(row=>row.target==='single-cell').length,2);
    assert.equal(fields.filter(row=>row.target==='table-column').length,3);
    if(history){
      assert.deepEqual(revision.map(row=>row.kind),['revision-headers','revision-log','revision-log','revision-users']);
      assert.equal(revision[0].issues,0);
      assert.deepEqual(revision.filter(r=>r.kind==='revision-log').map(r=>[r.minRevisionId,r.maxRevisionId,r.sheetIds]),[[1,5,[7,42,12]],[6,12,[42,7]]]);
      assert.equal(revision[3].count,2);
      assert.ok(!JSON.stringify(revision).includes('Ana Li'));
      for(const name of ['xl/revisions/header.xml','xl/revisions/users.xml','xl/revisions/operations-a.xml'])
        assert.equal(readAgent(book,'package',{part:name}).part.access,'read-only');
    }
    for(const name of urls.slice(0,2))assert.equal(readAgent(book,'package',{part:name}).part.access,'read-only');
    const before=readCell(book,two,'B4');
    const plan=await view(book,{action:'import',mapId:'1',base64:input.toString('base64')});
    assert.equal(plan.commands.length,7);
    assert.equal(readCell(book,two,'B4'),before);
    assert.ok(book.apply({kind:'document.batch',commands:plan.commands}).changed);
    assert.equal(readCell(book,two,'B4'),'North & East Gates');
    assert.ok(book.undo());
    assert.equal(readCell(book,two,'B4'),before);
    assert.ok(book.redo());
    const change=book.apply({kind:'sheet.setCell',sheet:two,cell:'B4',value:'New <value> & review'});
    assert.ok(change.changedParts.every(name=>!untouched.includes(name)));
    book.apply({kind:'sheet.setCell',sheet:one,cell:'AA2',value:822});
    await compare(book);
    for(const mode of ['incremental','full']){
      const data=book.compile({mode}).bytes;
      const zipped=unzipSync(data);
      for(const name of untouched){
        // A full compile can normalize encoding declarations, BOMs and empty
        // element whitespace in relationship parts. Compare every attribute.
        if(name.endsWith('.rels')&&mode==='full')assert.deepEqual(relationships(zipped,name),relationships(parts,name),name);
        else assert.deepEqual(zipped[name],parts[name],name);
      }
      // Editing mapped cell values invalidates the calculation chain alone.
      assert.deepEqual(relationships(zipped,bookRels),relationships(parts,bookRels));
      const copy=open('out.xlsx',data,{preview:false});
      try{await compare(copy)}finally{copy.close()}
    }
  }finally{book.close()}
});

test('S-49 explicit drawing customXml in retained MC choice owns the InkML content, not a workbook XML store',()=>{
  const name='xlsx-59-harbor-archive-objects.xlsm',drawing='xl/drawings/archive.xml',ink='xl/ink/field-mark.ink';
  const bytes=readFileSync(join(fixtures,name)),original=unzipSync(bytes);
  const book=open(name,bytes,{preview:false});
  const check=doc=>{
    const contents=catalog(doc).filter(item=>item.kind==='contentPart'||item.kind==='customXml');
    assert.deepEqual(contents.map(item=>[item.kind,item.sourcePart,item.relationshipId,item.partPath,item.rootNamespace,item.rootName]),
      [['contentPart',drawing,'rFieldInk',ink,'http://www.w3.org/2003/InkML','ink']]);
    assert.ok(!readAgent(doc,'diagnostics',{limit:100}).items.some(row=>row.code==='XLSX_XML_STORAGE'));
  };
  try{
    check(book);
    book.apply({kind:'sheet.setPrintSettings',sheetId:book.ast().workbook.sheets[0].id,printOptions:{gridLines:true}});
    for(const mode of ['incremental','full']){
      const saved=book.compile({mode}).bytes,parts=unzipSync(saved);
      for(const key of [ink,'xl/media/ink-fallback.png',drawing])assert.deepEqual(parts[key],original[key],key);
      const reopened=open(name,saved,{preview:false});
      try{check(reopened)}finally{reopened.close()}
    }
  }finally{book.close()}
  const missing=unzipSync(bytes);
  change(missing,drawing,'r:id="rFieldInk"','r:id="notTheInk"');
  assert.throws(()=>verify(missing),/explicit contentPart/u);
  const wrong=unzipSync(bytes);
  change(wrong,types,'application/inkml+xml','application/octet-stream');
  assert.throws(()=>verify(wrong),/contentPart must target XML/u);
  const outgoing=unzipSync(bytes);
  outgoing['xl/ink/_rels/field-mark.ink.rels']=strToU8('<Relationships xmlns="'+rel+'">'+
    link(tr,'picture','image','../media/ink-fallback.png')+'</Relationships>');
  assert.throws(()=>verify(outgoing),/outgoing drawing content relationship/u);
});
