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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('rich-images');
const {readXlsxPackageGraph}=await xlsxPart('opc/partTrees.js');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');

const fixtures=runFiles.fixtures,output=runFiles.reportFile;
const sheetId='workbook:sheet:1',base='xl/richData/',web=base+'offline.xml',
  webRels=base+'_rels/offline.xml.rels',data=base+'station-values.xml',structure=base+'station-structures.xml',
  local=base+'station-images.xml',dataRels=base+'_rels/station-values.xml.rels',localRels=base+'_rels/station-images.xml.rels',
  types='[Content_Types].xml',cache='xl/media/test-cache.png',
  png=readFileSync(join(fixtures,'xlsx-97-new-cell.png')),
  localMedia='xl/media/station-reference-cell.png',
  office='http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  webType='http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage',
  webNS='http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage';
const files=readdirSync(fixtures);
const name=n=>files.find(f=>f.startsWith('xlsx-'+n+'-')&&f.endsWith('.xlsx'));
const read=n=>readFileSync(join(fixtures,name(n)));
const sha=b=>createHash('sha256').update(b).digest('hex');
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const results={inputs:[],rejected:[]},xsdCases=[];
const catalog=s=>s.ast().metadataCatalog.richValues;
const byCell=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const touch=s=>s.apply({kind:'sheet.setTypedCell',sheetId,cell:'AZ99',content:{kind:'number',value:5}});
function change(z,key,from,to){
  const before=strFromU8(z[key]),after=before.replace(from,to);
  assert.notEqual(before,after,key+' '+from);
  z[key]=strToU8(after);
}
function links(z,key){
  const graph=readXlsxPackageGraph(new Map(Object.entries(z)));
  const source=key.replace('/_rels/','/').slice(0,-5);
  const set=graph.relationshipSets.find(rels=>rels.sourcePart===source);
  assert.ok(set?.relationships.length);
  return set.relationships.map(({id,type,targetMode,target,resolvedTarget})=>({id,type,targetMode,target,resolvedTarget}));
}
function verify(s,file,original,parts,check){
  const record={file,parts:{},outputs:{},normalizedRelationships:[]};
  for(const key of parts)record.parts[key]=sha(original[key]);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    record.outputs[mode]=sha(bytes);
    const z=unzipSync(bytes),next=open('after.xlsx',bytes);
    try{
      assert.deepEqual(catalog(next),catalog(s));
      check(next);
      for(const key of parts){
        if(key.endsWith('.rels') && mode==='full'){
          const values=links(z,key);
          assert.deepEqual(values,links(original,key));
          if(sha(z[key])!==record.parts[key])record.normalizedRelationships.push({key,sha256:sha(z[key]),values});
        } else assert.equal(sha(z[key]),record.parts[key],file+' '+key);
        if(key===web||key===catalog(s).parts.relations)xsdCases.push([file+' '+key,strFromU8(z[key]),true]);
      }
    }finally{next.close()}
  }
  results.inputs.push(record);
}
for(const [n,cell] of [[45,'B11'],[97,'B2'],[136,'B2']])test('native image, local slot and package bytes '+n,()=>{
  const source=read(n),z=unzipSync(source),s=open(name(n),source);
  try{
    const part=catalog(s).parts.relations;
    const [{relationshipId,picture}]=catalog(s).imageRelations;
    assert.equal(relationshipId,n===45?'rIdAsset':'rOriginal');
    assert.equal(picture.partPath,n===45?'xl/media/gauge.png':localMedia);
    function check(session){
      const v=byCell(session,cell);
      assert.equal(v.cellImage.relationshipId,relationshipId);
      assert.equal(v.cellImage.partPath,picture.partPath);
      assert.equal(v.cellImage.storage,'richValue');
      assert.equal(sha(session.readPreviewResource(picture.partPath).bytes),sha(z[picture.partPath]));
    }
    check(s);
    touch(s);
    verify(s,name(n),z,[part,part.replace(/([^/]+)$/,'_rels/$1.rels'),picture.partPath],check);
  }finally{s.close()}
});
function derived(mode){
  const z=unzipSync(read(97));
  change(z,dataRels,'</Relationships>','<Relationship Id="rWeb" Type="'+webType+'" Target="offline.xml"/></Relationships>');
  change(z,types,'</Types>','<Override PartName="/'+web+'" ContentType="application/vnd.ms-excel.rdrichvaluewebimage+xml"/>'+
    (mode==='cache'?'<Override PartName="/'+cache+'" ContentType="image/png"/>':'')+'</Types>');
  change(z,structure,'<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/></s>',
    '<s t="_webimage"><k n="WebImageIdentifier" t="i"/><k n="Text" t="s"/><k n="ComputedImage" t="b"/>'+
    '<k n="ImageSizing" t="i"/><k n="ImageHeight" t="d"/><k n="ImageWidth" t="d"/><k n="CalcOrigin" t="i"/></s>');
  change(z,data,'<v>0</v>','<v>1</v><v>样图</v><v>1</v><v>3</v><v>48</v><v>92.5</v><v>1</v>');
  z[web]=strToU8('<webImagesSrd xmlns="'+webNS+'" xmlns:h="'+office+'">'+
    '<webImageSrd><address h:id="h0"/></webImageSrd><webImageSrd><address h:id="h8"/><moreImagesAddress h:id="h2"/>'+
    (mode==='none'?'':'<blip h:id="b9"/>')+'</webImageSrd></webImagesSrd>');
  const external=(id,role='hyperlink')=>'<Relationship Id="'+id+'" Type="'+office+'/'+role+'" TargetMode="External" Target="https://offline.invalid/'+id+'"/>';
  const image=mode==='cache'?'<Relationship Id="b9" Type="'+office+'/image" Target="../media/test-cache.png"/>':
    mode==='link'?external('b9','image'):'';
  z[webRels]=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    image+external('h2')+external('h8')+external('h0')+'</Relationships>');
  if(mode==='cache')z[cache]=png;
  return z;
}
for(const mode of ['none','link','cache'])test('web image offline '+mode,()=>{
  const z=derived(mode),originalFetch=globalThis.fetch;
  let calls=0;
  globalThis.fetch=()=>{calls++;throw new Error('unexpected fetch')};
  try{
    const s=open('offline.xlsx',pack(z));
    function check(session){
      const rich=catalog(session),v=byCell(session,'B2');
      assert.equal(rich.webImages[1].address.target,'https://offline.invalid/h8');
      assert.equal(rich.webImages[1].externalBlip?.relationshipId,mode==='link'?'b9':undefined);
      assert.equal(v.webImage.index,1);
      assert.equal(v.webImage.addressId,'h8');
      assert.equal(v.webImage.moreImagesId,'h2');
      assert.equal(v.webImage.hasCache,mode==='cache');
      assert.equal(v.webImage.computed,true);
      assert.equal(v.webImage.sizing,3);
      assert.equal(v.webImage.width,92.5);
      assert.equal(v.webImage.height,48);
      assert.equal(v.webImage.alt,'样图');
      assert.doesNotMatch(JSON.stringify(v),/https:/);
      if(mode==='cache'){
        assert.equal(v.cellImage.storage,'webImageCache');
        assert.equal(sha(session.readPreviewResource(cache).bytes),sha(png));
      }else{
        assert.equal(v.cellImage,undefined);
        assert.throws(()=>session.readPreviewResource(cache));
      }
    }
    try{
      check(s);
      s.apply({kind:'sheet.copyCell',sourceSheetId:sheetId,destinationSheetId:sheetId,sourceCell:'B2',destinationCell:'B6',paste:'all'});
      assert.deepEqual(byCell(s,'B6').webImage,byCell(s,'B2').webImage);
      s.undo();assert.equal(byCell(s,'B6').webImage,undefined);
      s.redo();assert.deepEqual(byCell(s,'B6').webImage,byCell(s,'B2').webImage);
      verify(s,'web '+mode,z,[web,webRels,...(mode==='cache'?[cache]:[])],next=>{
        check(next);
        assert.deepEqual(byCell(next,'B6').webImage,byCell(next,'B2').webImage);
      });
    }finally{s.close()}
  }finally{globalThis.fetch=originalFetch}
  assert.equal(calls,0);
});

test('slot index follows XML order, same relationship may be referenced by multiple slots',()=>{
  const z=unzipSync(read(97));
  change(z,local,'<rel im:id="rOriginal"/>','<rel im:id="rSecond"/><rel im:id="rOriginal"/><rel im:id="rOriginal"/>');
  change(z,localRels,'</Relationships>','<Relationship Id="rSecond" Type="'+office+'/image" Target="../media/station-reference-floating.png"/></Relationships>');
  change(z,data,'<v>0</v>','<v>2</v>');
  const s=open('multiple.xlsx',pack(z));
  try{
    const check=book=>{
      assert.deepEqual(catalog(book).imageRelations.map(e=>e.relationshipId),['rSecond','rOriginal','rOriginal']);
      assert.equal(byCell(book,'B2').cellImage.partPath,localMedia);
    };
    check(s);touch(s);verify(s,'multi-slot',z,[local,localRels,localMedia],check);
  }finally{s.close()}
});
for(const [part,match,replace,expected,schema] of [
  [web,'<address h:id="h8"/>','',/address is required/,false],
  [web,'<address h:id="h0"/>','<address/>',/missing rich image relationship/,false],
  [web,'<moreImagesAddress h:id="h2"/>','<address h:id="h2"/>',/unexpected web image field/,false],
  [web,'h:id="b9"','h:id="h2"',/blip relationship/,true],
  [web,'h:id="h8"','h:id="unknown"',/missing rich image relationship/,true],
  [web,'<webImageSrd>','<extLst/><webImageSrd>',/collection order/,false],
  [webRels,'/hyperlink"','/image"',/image hyperlink/],
  [webRels,'test-cache.png','missing.png',/invalid web image cache/],
  [data,'<v>1</v>','<v>2</v>',/web image identifier/],
  [data,'<v>3</v>','<v>4</v>',/web image sizing/],
  [structure,'n="ImageSizing" t="i"','n="ImageSizing" t="d"',/field type/],
  [structure,'WebImageIdentifier','Missing',/web image identifier/],
  [types,'rdrichvaluewebimage+xml','wrong+xml',/content type/],
  [dataRels,'/rdRichValueWebImage"','/unrelated"',/web image identifier/],
])test('invalid web binding '+part+' '+match,()=>{
  const z=derived('cache');
  change(z,part,match,replace);
  assert.throws(()=>validate(z),e=>{
    assert.match(e.message,expected);
    results.rejected.push({part,match,replace,reason:e.message});
    return true;
  });
  if(schema!==undefined)xsdCases.push([match,strFromU8(z[part]),schema]);
});
for(const [part,from,to,expected,schema] of [
  [local,'im:id="rOriginal"','',/missing rich image relationship/,false],
  [local,'im:id="rOriginal"','im:id="rBad"',/missing rich image relationship/,true],
  [local,'<rel im:','<extLst/><rel im:',/collection order/,false],
  [data,'<v>0</v>','<v>1</v>',/relationship index/],
  [data,'<v>0</v>','<v>-1</v>',/relationship index/],
  [structure,'t="i"','t="d"',/relationship index/],
  [structure,'_rvRel:LocalImageIdentifier','NotBound',/missing rich local image identifier/],
  [localRels,'/relationships/image','/relationships/notimage',/local image target/],
  [dataRels,'/richValueRel"','/incorrect"',/relationship index/],
])test('invalid local binding '+part+' '+to,()=>{
  const z=unzipSync(read(97));
  change(z,part,from,to);
  assert.throws(()=>validate(z),e=>{
    assert.match(e.message,expected);
    results.rejected.push({part,from,to,reason:e.message});
    return true;
  });
  if(schema!==undefined)xsdCases.push([to,strFromU8(z[part]),schema]);
});
for(const sample of [97,136,'cached'])test('extension IDs survive Strict and Transitional conversion '+sample,()=>{
  const native=sample!=='cached',z=native?unzipSync(read(sample)):derived('cache');
  const s=open('strict.xlsx',pack(z));
  try{
    const path=native?localMedia:cache,relationPart=native?localRels:webRels;
    for(const family of ['strict','transitional']){
      s.apply({kind:'document.setConformance',conformance:family});
      const expected=family==='strict'?'http://purl.oclc.org/ooxml/officeDocument/relationships':office;
      for(const mode of ['incremental','full']){
        const {bytes}=s.compile({mode}),after=unzipSync(bytes),next=open('round.xlsx',bytes);
        try{
          assert.ok(strFromU8(after[relationPart]).includes(expected+'/image'));
          assert.ok(strFromU8(after[native?local:web]).includes(office));
          assert.equal(byCell(next,'B2').cellImage.partPath,path);
          assert.equal(sha(next.readPreviewResource(path).bytes),sha(z[path]));
          results.conversions??=[];
          results.conversions.push({sample,family,mode,sha256:sha(after[path])});
        }finally{next.close()}
      }
    }
  }finally{s.close()}
});
test('a broken embedded cache fails both compilers',()=>{
  const z=derived('cache');
  z[cache]=new Uint8Array([0,1,2,3]);
  assert.throws(()=>validate(z),/web image data/);
  const session=open('corrupt.xlsx',pack(z));
  try{
    session.apply({kind:'workbook.setCalculation',mode:'manual'});
    for(const mode of ['incremental','full'])assert.throws(()=>session.compile({mode}),/web image data|metadata|validation/i,mode);
  }finally{session.close()}
});
test('MS §5.28 and §5.35 with ECMA P4 relationship IDs and extension lists',()=>{
  const code=String.raw`
import re,sys,hashlib,json
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
raw=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in raw
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '', raw.decode('utf-8'),flags=re.S)
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ns='http://www.w3.org/2001/XMLSchema'
legacy=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:x},targetNamespace=x,elementFormDefault='qualified')
for el in et.parse(str(base/'schema4'/'sml.xsd')).getroot():
 if el.get('name') in ['CT_Extension','CT_ExtensionList','EG_ExtensionList']:legacy.append(el)
refs={'xlbasictypes.xsd':et.tostring(legacy),'orel.xsd':(base/'schema4'/'shared-relationshipReference.xsd').read_bytes()}
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):return self.resolve_string(refs[url],ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
schemas={}
out={'sha256':hashlib.sha256(raw).hexdigest(),'inputs':[]}
for suffix in ('2020/richdatawebimage','2022/richvaluerel'):
 uri='http://schemas.microsoft.com/office/spreadsheetml/'+suffix
 xml=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 schemas[uri]=et.XMLSchema(et.fromstring(xml.encode(),parser))
for name,xml,expected in json.load(sys.stdin):
 node=et.fromstring(xml.encode(),parser)
 schema=schemas[et.QName(node).namespace]
 ok=schema.validate(node)
 assert ok==expected,(name,schema.error_log)
 out['inputs'].append([name,ok])
print(json.dumps(out))
`;
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,runFiles.schema],
    {input:JSON.stringify(xsdCases),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  results.schemas=JSON.parse(proc.stdout);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(results,null,2)+'\n')});
