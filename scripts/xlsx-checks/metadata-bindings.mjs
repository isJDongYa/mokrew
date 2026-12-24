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
import {test} from 'node:test';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as session } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'metadata-bindings');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const dir=checkFiles.fixtures;
const role='http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata';
const mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const types='[Content_Types].xml',rels='xl/_rels/workbook.xml.rels',sheet='xl/worksheets/sheet1.xml',part='xl/cache/metadata.xml';
const sid='workbook:sheet:1';
const open=bytes=>session('metadata.xlsx',bytes instanceof Uint8Array?bytes:zipSync(bytes),{preview:false});
const catalog=doc=>doc.ast().metadataCatalog;
const cell=(doc,ref)=>doc.ast().worksheets.get(sid).cells.find(c=>c.reference===ref);
const set=(doc,cell,value)=>doc.apply({kind:'sheet.setCell',sheet:sid,cell,value});
const agent=(doc,sheetId,cell)=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
function round(doc,check){
  for(const mode of ['incremental','full']){
    const {bytes,report}=doc.compile({mode});
    if(mode==='incremental') assert.deepEqual(report.unplanned,[]);
    const copy=open(bytes);
    try {check(copy,unzipSync(bytes),mode)} finally {copy.close()}
  }
}
function replace(parts,path,from,to){
  const input=strFromU8(parts[path]);
  const out=input.replace(from,to);
  assert.notEqual(out,input,path+' '+from);
  return {...parts,[path]:strToU8(out)};
}
function schema(parts,path,family,valid=true){
  const report=validateOoxmlSchema(new Map(Object.entries(parts)),[{path,contentType:mime}],family);
  assert.equal(report.checkedParts,1);
  assert.equal(report.invalidParts,valid?0:1,JSON.stringify(report.issues));
}
const link='<Relationship Id="rMetadata" Type="'+role+'" Target="cache/metadata.xml"/>';
const store=['Offline','[City]','[Region]','_x005F_x0041_','[Count]','0.00','_x0009_',''];
const orders=['u','a','d','aa','ad','na','nd'];
const properties=['v','g','s','t','w','m'];
const records=[
  ['m','<t c="2" si="5" bc="00223344" fc="00FF8800" i="1" u="true" b="1" st="1"><n x="1"/><n x="2" s="1"/></t>'],
  ['v','<t fi="42" c="1"><n x="1"/></t>'],['r','<t ct="zh-CN"/>'],
  ['p','<p n="1" np="2"/>'],['c','<ms ns="3"/>'],
  ...orders.map(o=>['s','<ms ns="3" c="1" o="'+o+'"><n x="1"/></ms>']),
  ...properties.map(p=>['k','<k n="1" np="4" p="'+p+'"/>']),
];
const strings='<metadataStrings count="'+store.length+'">'+store.map(s=>'<s v="'+s+'"/>').join('')+'</metadataStrings>';
const mdx='<mdxMetadata count="'+records.length+'">'+records.map(([f,child])=>'<mdx n="0" f="'+f+'">'+child+'</mdx>').join('')+'</mdxMetadata>';
const future='<futureMetadata name="Mark_x0009_1" count="2"><bk/><bk><extLst><ext uri="urn:test">'
  +'<q:stamp xmlns:q="urn:local">retained</q:stamp></ext></extLst></bk></futureMetadata>';
const template='<metadata xmlns="'+ns+'"><metadataTypes count="2">'
  +'<metadataType name="Mark_x0009_1" minSupportedVersion="0" cellMeta="1" copy="1" pasteAll="1" edit="1"/>'
  +'<metadataType name="XLMDX" minSupportedVersion="120000" copy="true" pasteValues="1"/>'
  +'</metadataTypes>'+strings+mdx+future
  +'<cellMetadata count="1"><bk><rc t="1" v="1"/></bk></cellMetadata>'
  +'<valueMetadata count="2"><bk><rc t="2" v="0"/></bk><bk><rc t="2" v="17"/></bk></valueMetadata></metadata>';
function seed(){
  const doc=blank('seed.xlsx',{preview:false});
  set(doc,'A1',42);set(doc,'B1',17);
  let parts=unzipSync(doc.serialize());
  doc.close();
  parts[part]=strToU8(template);
  parts=replace(parts,rels,'</Relationships>',link+'</Relationships>');
  parts=replace(parts,types,'</Types>','<Override PartName="/'+part+'" ContentType="'+mime+'"/></Types>');
  parts=replace(parts,sheet,'r="A1"','r="A1" cm="1" vm="1"');
  return replace(parts,sheet,'r="B1"','r="B1" vm="2"');
}
const migrate=(doc,conformance)=>doc.apply({kind:'document.setConformance',conformance});
function bindings(doc) {
  const model=catalog(doc), found=[];
  for(const ws of doc.ast().worksheets.values()) for(const c of ws.cells) {
    if(c.cellMetadataIndex===undefined&&c.valueMetadataIndex===undefined) continue;
    const byAgent=agent(doc,ws.id,c.reference);
    for(const [field,kind] of [['cell','cellMetadata'],['value','valueMetadata']]){
      const id=c[kind+'Index'];
      if(id===undefined) continue;
      assert.equal(byAgent[kind+'Index'],id);
      const block=model[kind][id-model.indexBase];
      assert.deepEqual(c.metadata[field],block);
      for(const record of block.records){
        const type=model.types[record.typeIndex-1];
        assert.deepEqual(record.type,type);
        assert.equal(type.behaviors.cellMetadata,field==='cell');
        const info=type.name==='XLMDX'?model.mdxMetadata[record.valueIndex]
          :model.futureMetadata.find(f=>f.name===type.name).blocks[record.valueIndex];
        assert.ok(info);
        if(type.name==='XLRICHVALUE') assert.deepEqual(c.metadata.richValue,model.richValues.values[info.richValueIndex]);
        found.push([ws.id,c.reference,kind,id,record.typeIndex,type.name,record.valueIndex,info.index]);
      }
    }
  }
  return found;
}

const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
test('S-P10 S-36 trace original cm/vm chains, selected type and future or rich value on each real sheet',()=>{
  const samples=[];
  const expected = new Map([
    [15,17], [17,10], [18,19], [21,16], [26,30], [45,1], [67,1], [69,7],
    [76,10], [97,1], [101,1], [129,1], [130,1], [136,1],
  ]);
  for(const name of readdirSync(dir).filter(n=>n.endsWith('.xlsx')).sort()){
    const bytes=readFileSync(join(dir,name));
    if(!bytes.includes('workbook.xml.rels')) continue;
    const links=unzipSync(bytes,{filter:entry=>entry.name.endsWith('workbook.xml.rels')});
    if(!Object.values(links).some(raw=>strFromU8(raw).includes('/sheetMetadata'))) continue;
    const doc=open(bytes);
    const model=catalog(doc);
    if(!model){doc.close();continue}
    const source=unzipSync(bytes);
    schema(source,model.partPath,'transitional');
    const before=bindings(doc);
    const number = Number(/^xlsx-(\d+)-/u.exec(name)?.[1]);
    if (expected.has(number)) {
      assert.equal(before.length, expected.get(number), name);
      expected.delete(number);
    }
    const result={name,sha256:hash(bytes),part:model.partPath,originalPart:hash(source[model.partPath]),
      types:model.types.map(t=>t.name),cellBlocks:model.cellMetadata.length,valueBlocks:model.valueMetadata.length,resolutions:before};
    samples.push(result);
    set(doc,'Z42',101);
    round(doc,(copy,out,mode)=>{
      schema(out,model.partPath,'transitional');
      result[mode]=hash(out[model.partPath]);
      assert.deepEqual(bindings(copy),before);
      if(mode==='incremental') assert.deepEqual(out[model.partPath],source[model.partPath],name);
    });
    doc.close();
  }
  assert.deepEqual([...expected.keys()], [], 'missing reference workbooks');
  const references = samples.reduce((count, sample) => count + sample.resolutions.length, 0);
  writeFileSync(checkFiles.output + '/report.json',JSON.stringify({columns:['sheetId','reference','collection','blockIndex','typeIndex','typeName','recordValueIndex','resolvedBlockIndex'],samples},null,2)+'\n');
  console.log('Metadata workbooks',samples.length,'resolved records',references);
});

test('S-P10 S-36 XLMDX, independent cm/vm, future records and every MDX enum survive both families',()=>{
  const doc=open(seed());
  const check=(copy,base)=>{
    const model=catalog(copy);
    assert.equal(model.indexBase,base);
    assert.deepEqual(model.metadataStrings,['Offline','[City]','[Region]','_x0041_','[Count]','0.00','\t','']);
    assert.deepEqual(model.mdxMetadata.map(m=>m.functionType),records.map(r=>r[0]));
    assert.ok(model.mdxMetadata.every(m=>m.connection.value==='Offline'));
    const details=model.mdxMetadata.map(m=>m.details);
    assert.deepEqual(details[0],{kind:'tuple',members:[{index:1,value:'[City]',isSet:false},{index:2,value:'[Region]',isSet:true}],
      format:{index:5,value:'0.00'},background:'00223344',foreground:'00FF8800',italic:true,underline:true,strike:true,bold:true});
    assert.equal(details[1].formatId,42);assert.equal(details[1].bold,false);
    assert.equal(details[2].currencyCulture,'zh-CN');
    assert.deepEqual(details[3],{kind:'memberProperty',member:{index:1,value:'[City]'},name:{index:2,value:'[Region]'}});
    assert.equal(details[4].order,'u');
    assert.deepEqual(details.slice(5,12).map(d=>d.order),orders);
    assert.deepEqual(details.slice(12).map(d=>d.property),properties);
    assert.equal(details[17].name.value,'[Count]');
    assert.deepEqual(bindings(copy),[[sid,'A1','cellMetadata',base,1,'Mark\t1',1,1],
      [sid,'A1','valueMetadata',base,2,'XLMDX',0,0],[sid,'B1','valueMetadata',base+1,2,'XLMDX',17,17]]);
  };
  check(doc,1);
  for(const [family,base] of [['strict',0],['transitional',1]]){
    migrate(doc,family);
    check(doc,base);
    round(doc,(copy,out,mode)=>{
      check(copy,base);
      schema(out,part,family);
      assert.ok(strFromU8(out[part]).includes('>retained</q:stamp>'));
    });
  }
  doc.close();
});

function rejected(parts,pattern){
  let doc;
  try {assert.throws(()=>{doc=open(parts);doc.compile({mode:'full'})},pattern)} finally {doc?.close()}
}
function familySeed(family){
  const parts=seed();
  if(family==='transitional')return parts;
  const doc=open(parts);
  migrate(doc,family);
  const out=unzipSync(doc.serialize());
  doc.close();
  return out;
}
for(const family of ['strict','transitional']) {
  test('S-P10 '+family+' metadata and MDX XSD violations and unresolved cross-node references',()=>{
    const parts=familySeed(family);
    const invalid=[
      ['<metadataTypes count="2">','<metadataTypes count="2"/><metadataTypes count="2">'],
      [' name="XLMDX"',''],[' minSupportedVersion="0"',''],[' copy="true"',' copy="other"'],
      ['<futureMetadata name="Mark_x0009_1"','<futureMetadata'],['<bk/>','<bk><rc t="1" v="0"/></bk>'],
      ['<cellMetadata count="1"><bk><rc t="1" v="1"/></bk>','<cellMetadata/>'],
      ['<bk><rc t="1" v="1"/></bk>','<bk/>'],['<rc t="1" v="1"/>','<rc v="1"/>'],['<rc t="2" v="0"/>','<rc t="2"/>'],
      [/<metadataStrings .+<\/metadataStrings>/u,'<metadataStrings/>'],['<s v="Offline"/>','<s/>'],
      [/<mdxMetadata .+<\/mdxMetadata>/u,'<mdxMetadata/>'],['<mdx n="0" f="m">','<mdx f="m">'],
      [' f="m"',' f="bad"'],[' f="m"',''],['<t ct="zh-CN"/>','<t/><ms ns="1"/>'],
      ['<n x="1"/>','<n/>'],[' s="1"',' s="bad"'],[' bc="00223344"',' bc="FF"'],
      ['<ms ns="3"/>','<ms/>'],[' o="u"',' o="bad"'],
      ['<p n="1" np="2"/>','<p n="1"/>'],['<p n="1" np="2"/>','<p np="2"/>'],
      ['<k n="1" np="4" p="v"/>','<k n="1" np="4"/>'],[' p="v"',' p="bad"'],
      ['</metadata>','<metadataTypes count="1"><metadataType name="extra" minSupportedVersion="0"/></metadataTypes></metadata>'],
    ];
    for(const [from,to] of invalid) {
      const broken=replace(parts,part,from,to);
      schema(broken,part,family,false);
      rejected(broken,/metadata|mdx|Metadata/iu);
    }
    const brokenLinks=[
      ['metadataTypes count="2"','metadataTypes count="1"',/count/u],
      [' name="XLMDX"',' name="Mark_x0009_1"',/duplicated/u],
      [' cellMeta="1"',' cellMeta="0"',/value metadata type/u],
      [' copy="true"',' copy="false"',/copy behavior/u],
      [' edit="1"',' edit="1" delete="1"',/clearContents/u],
      ['<futureMetadata name="Mark_x0009_1"','<futureMetadata name="absent"',/not declared/u],
      [/<futureMetadata .+<\/futureMetadata>/u,'',/future metadata index/u],
      ['<rc t="1" v="1"/>','<rc t="1" v="2"/>',/future metadata index/u],
      ['<rc t="1" v="1"/>','<rc t="1" v="1"/><rc t="1" v="0"/>',/duplicates metadata type/u],
      ['<rc t="2" v="0"/>','<rc t="0" v="0"/>',/metadata type index/u],
      ['<rc t="2" v="0"/>','<rc t="3" v="0"/>',/metadata type index/u],
      ['<rc t="2" v="17"/>','<rc t="2" v="18"/>',/XLMDX metadata index/u],
      ['valueMetadata count="2"','valueMetadata count="3"',/count/u],
      ['metadataStrings count="8"','metadataStrings count="7"',/MDX metadata/u],
      ['mdxMetadata count="18"','mdxMetadata count="10"',/MDX metadata/u],
      ['mdx n="0"','mdx n="8"',/mdx\/@n/u],
      ['<n x="1"/>','<n x="8"/>',/n\/@x/u],
      [' si="5"',' si="8"',/t\/@si/u],
      ['<t c="2"','<t c="1"',/t\/@c/u],
      ['<ms ns="3"/>','<ms ns="8"/>',/ms\/@ns/u],
      ['<ms ns="3" c="1"','<ms ns="3" c="0"',/ms\/@c/u],
      ['<p n="1" np="2"/>','<p n="8" np="2"/>',/p\/@n/u],
      ['<k n="1" np="4"','<k n="1" np="8"',/k\/@np/u],
    ];
    for(const [from,to,issue] of brokenLinks){
      const broken=replace(parts,part,from,to);
      schema(broken,part,family,true);
      rejected(broken,issue);
    }
    for(const key of ['cm','vm']){
      const broken=replace(parts,sheet,new RegExp(' '+key+'="[0-9]+"','u'),' '+key+'="99"');
      rejected(broken,/metadata index is out of range/u);
    }
    console.log(family,invalid.length,'invalid XML',brokenLinks.length,'invalid bindings');
  });
}

test('S-P10 reject duplicate, wrong owner, orphan, external and mislabeled metadata parts',()=>{
  const data=seed();
  rejected(replace(data,rels,link,link+link.replace('rMetadata','rDuplicate')),/multiple sheetMetadata/u);
  rejected(replace(data,types,mime,'application/xml'),/content type/u);
  rejected(replace(data,rels,link,link.replace('Target=','TargetMode="External" Target=')),/internal/u);
  rejected(replace(data,rels,'Target="cache/metadata.xml"','Target="cache/missing.xml"'),/missing/u);
  rejected({...data,[part]:strToU8('<wrong xmlns="'+ns+'"/>')},/metadata/iu);
  const simple=replace(replace(data,sheet,' cm="1" vm="1"',''),sheet,' vm="2"','');
  const orphan=replace(simple,rels,link,'');
  rejected(orphan,/unreferenced/u);
  const relsXml=link=>strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+link+'</Relationships>');
  rejected({...orphan,'xl/worksheets/_rels/sheet1.xml.rels':relsXml(link.replace('cache/metadata.xml','../cache/metadata.xml'))},/owner must be the workbook/u);
  rejected({...data,'xl/cache/_rels/metadata.xml.rels':relsXml(
    '<Relationship Id="rInvalid" Type="'+role.replace('sheetMetadata','hyperlink')+'" TargetMode="External" Target="https://example.invalid/"/>')},/Unexpected outgoing/u);
});

test('S-36 MS-XLSX extension URI, namespace, future block and rich index must resolve',()=>{
  for(const [id,edits] of [[26,[
    ['3E2802C4','00000000'],['/2017/richdata','/2017/notRichData'],['rvb i="0"','rvb i="99"'],
  ]],[76,[
    ['BDBB8CDC','00000000'],['/2017/dynamicarray','/2017/notDynamic'],['fCollapsed="0"','fCollapsed="1"'],
  ]]]){
    const data=unzipSync(readFileSync(join(dir,readdirSync(dir).find(n=>n.startsWith('xlsx-'+id+'-')))));
    for(const [from,to] of edits) rejected(replace(data,'xl/metadata.xml',from,to),/XLRICHVALUE|rich value|XLDAPR|fCollapsed/iu);
  }
});

test('S-36 removing the final cell and value bindings omits both optional containers',()=>{
  const doc=open(seed());
  doc.apply({kind:'sheet.deleteRows',sheetId:sid,startRow:1,count:1});
  round(doc,(copy,out)=>{
    schema(out,part,'transitional');
    assert.deepEqual(bindings(copy),[]);
    assert.ok(!/<(?:cell|value)Metadata\b/u.test(strFromU8(out[part])));
  });
  doc.close();
});

test('S-36 supported XLDAPR and XLRICHVALUE extensions remain readable when declared ignorable',()=>{
  const in26=readFileSync(join(dir,readdirSync(dir).find(n=>n.startsWith('xlsx-26-'))));
  const reference=open(in26), expected=bindings(reference);
  reference.close();
  const main='xl/metadata.xml';
  const parts=replace(unzipSync(in26),main,'<metadata xmlns=',
    '<metadata xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xlrd xda" xmlns=');
  const doc=open(parts);
  assert.deepEqual(bindings(doc),expected);
  set(doc,'Z42',109);
  round(doc,(copy,out)=>{
    assert.deepEqual(bindings(copy),expected);
    schema(out,main,'transitional');
    assert.ok(strFromU8(out[main]).includes('mc:Ignorable="xlrd xda"'));
  });
  doc.close();
});

test('S-P10 type switches, optional counts, order and an inactive zero metadata reference',()=>{
  const keys=['ghostRow','ghostCol','edit','delete','copy','pasteAll','pasteFormulas','pasteValues','pasteFormats',
    'pasteComments','pasteDataValidation','pasteBorders','pasteColWidths','pasteNumberFormats','merge','splitFirst',
    'splitAll','rowColShift','clearAll','clearFormats','clearContents','clearComments','assign','coerce','adjust','cellMeta'];
  let data=replace(seed(),part,'cellMeta="1" copy="1" pasteAll="1" edit="1"',keys.map(k=>k+'="1"').join(' '));
  data=replace(data,part,' copy="true" pasteValues="1"','');
  data=replace(data,part,/ count="[0-9]+"/gu,'');
  const doc=open(data);
  for(const family of ['strict','transitional']){
    migrate(doc,family);
    round(doc,(copy,out)=>{
      schema(out,part,family);
      const [a,b]=catalog(copy).types;
      assert.deepEqual(Object.values(a.behaviors),keys.map(()=>true));
      assert.deepEqual(Object.values(b.behaviors),keys.map(()=>false));
      assert.ok(!strFromU8(out[part]).includes(' count="'));
    });
  }
  doc.close();
  const withChoice=replace(seed(),sheet,/<sheetData>(.*?)<\/sheetData>/su,
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:other="urn:test">'
    +'<mc:Choice Requires="other"><sheetData><row r="1"><c r="A1" cm="0"/></row></sheetData></mc:Choice>'
    +'<mc:Fallback><sheetData>$1</sheetData></mc:Fallback></mc:AlternateContent>');
  const selected=open(withChoice);
  assert.equal(catalog(selected).indexBase,1);
  assert.equal(cell(selected,'A1').metadata.cell.blockIndex,1);
  assert.equal(cell(selected,'A1').metadata.value.blockIndex,1);
  selected.close();
});

test('A rich row ordinal cannot replace an absent cell-to-value binding',()=>{
  for(const n of [45,97]){
    const parts=unzipSync(readFileSync(join(dir,readdirSync(dir).find(f=>f.startsWith('xlsx-'+n+'-')))));
    const source=open(parts);
    try{
      const model=catalog(source);
      assert.equal(model.futureMetadata.find(f=>f.name==='XLRICHVALUE').blocks[0].richValueIndex,0);
      assert.equal(model.valueMetadata[0].records[0].valueIndex,0);
      assert.equal(bindings(source).length,1);
    }finally{source.close()}
    const broken=replace(parts,'xl/metadata.xml',/<(?:x:)?futureMetadata name="XLRICHVALUE"[\s\S]*?<\/(?:x:)?futureMetadata>/u,'');
    rejected(broken,/XLRICHVALUE requires a future metadata binding/u);
  }
});
