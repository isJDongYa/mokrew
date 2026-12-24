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
import { installed } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync} from 'fflate';
import {source,main,open,out,sample,pack,sha,record,append,edit,at,attr,nodes} from './fixture.mjs';
import {makePackage} from '../../docx-wml-roots.mjs';
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const diagram=unzipSync(sample('docx-55-canal-operation-smartart.docx'));
const donor=unzipSync(sample('docx-01-operations-handbook.docx'));
const png=donor[Object.keys(donor).find(s=>s.startsWith('word/media/')&&s.endsWith('.png'))];
assert.ok(png?.length);
const relPath='word/_rels/document.xml.rels',types='[Content_Types].xml',layout='word/diagrams/layout1.xml';
const nsPkg='http://schemas.openxmlformats.org/package/2006/relationships';
const attributes='id embed link dm lo qs cs blip pict href topLeft topRight bottomLeft bottomRight'.split(' ');
const roles='hyperlink image image diagramData diagramLayout diagramQuickStyle diagramColors image image hyperlink image image image image'.split(' ');
const para=inner=>'<w:p><w:r>'+inner+'</w:r></w:p>';
const text=para('<w:t>Harbour survey</w:t>');
const value=(name,id)=>id===undefined?'':' r:'+name+'="'+id+'"';
const report=[];
const clean=items=>items.map(({sourceSpan,path,...item})=>item);
const control='rOriginal',unbound='missingColumn',wrong='rDifferent',newID='副本_01';
for(const family of ['strict','transitional']){
 const strict=family==='strict',base=strict?'http://purl.oclc.org/ooxml/':'http://schemas.openxmlformats.org/';
 const office=base+(strict?'officeDocument/':'officeDocument/2006/'),r=office+'relationships';
 const drawing=base+(strict?'drawingml/':'drawingml/2006/'),a=drawing+'main',pic=drawing+'picture',dgm=drawing+'diagram';
 const declarations=' xmlns:a="'+a+'" xmlns:pic="'+pic+'" xmlns:dgm="'+dgm+'" xmlns:wp="'+drawing+'wordprocessingDrawing" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:q="urn:field-check"';
 function inline(uri,id,payload){
  return para('<w:drawing><wp:inline><wp:extent cx="120000" cy="80000"/><wp:docPr id="'+id+'" name="Drawing'+id+'"/>'+
    '<a:graphic><a:graphicData uri="'+uri+'">'+payload+'</a:graphicData></a:graphic></wp:inline></w:drawing>');
 }
 function picture(n,which,id){
  const fields='<pic:cNvPr id="'+n+'" name="Chart '+n+'"/><pic:cNvPicPr/>';
  return '<pic:pic><pic:nvPicPr>'+fields+'</pic:nvPicPr><pic:blipFill><a:blip'+value(which,id)+
    '/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="120000" cy="80000"/></a:xfrm>'+
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>';
 }
 function assemble(key,id,mutate,uri=pic,host=true){
  const role=roles[attributes.indexOf(key)],names=['dm','lo','qs','cs'],isDiagram=names.includes(key)||key==='blip';
  const other=inline(pic,2,picture(2,'embed','rNeighbour'));
  let item='',section='';
  if(key==='id')item='<w:p><w:hyperlink'+value(key,id)+'><w:r><w:t>Chart</w:t></w:r></w:hyperlink></w:p>';
  else if(isDiagram)item=inline(dgm,1,'<dgm:relIds'+names.map(k=>value(k,k===key?id:'r_'+k)).join('')+'/>');
  else if(['topLeft','topRight','bottomLeft','bottomRight'].includes(key)){
    section='<w:sectPr><w:pgBorders><w:'+(key.startsWith('top')?'top':'bottom')+' w:val="apples" w:sz="8"'+value(key,id)+'/></w:pgBorders></w:sectPr>';
  }else if(['pict','href'].includes(key)){
    item=para('<w:pict><v:shape id="g1" style="width:30pt;height:20pt"><v:imagedata r:id="rNeighbour"'+value(key,id)+'/></v:shape></w:pict>');
  }else{
    const payload=mutate?mutate(picture(1,key,id)):picture(1,key,id);
    item=host?inline(uri,1,payload):para(payload);
  }
  const original=makePackage(source,family,'document','<w:body>'+text+item+other+section+'</w:body>','correct',declarations);
  const files=unzipSync(original.bytes),prefix='application/vnd.openxmlformats-officedocument.drawingml.';
  let content=strFromU8(files[types]);
  const add=(file,kind,data)=>{files[file]=data;content=content.replace('</Types>','<Override PartName="/'+file+'" ContentType="'+kind+'"/></Types>')};
  add('word/media/harbour.png','image/png',png);
  const targets={image:'media/harbour.png',hyperlink:'https://example.invalid/harbour',diagramData:'diagrams/data1.xml',diagramLayout:'diagrams/layout1.xml',diagramQuickStyle:'diagrams/quickStyle1.xml',diagramColors:'diagrams/colors1.xml'};
  const relation=(id,role,target=targets[role])=>'<Relationship Id="'+id+'" Type="'+r+'/'+role+'" Target="'+target+'"'+(role==='hyperlink'?' TargetMode="External"':'')+'/>';
  const container=items=>strToU8('<Relationships xmlns="'+nsPkg+'">'+items+'</Relationships>');
  const targetRole=key==='blip'?'hyperlink':role;
  let refs=relation('rNeighbour','image')+relation(control,targetRole)+relation(newID,targetRole)+relation(wrong,targetRole==='hyperlink'?'image':'hyperlink');
  if(isDiagram){
    for(const k of names){
      const type=roles[attributes.indexOf(k)],path='word/'+targets[type];
      refs+=relation('r_'+k,type);
      const xml=key==='blip'&&k==='lo'?'<dgm:layoutDef xmlns:dgm="'+dgm+'" xmlns:r="'+r+'" uniqueId="link"><dgm:layoutNode name="root"><dgm:shape'+value('blip',id)+'/></dgm:layoutNode></dgm:layoutDef>':
        strFromU8(diagram[path]).replaceAll('http://schemas.openxmlformats.org/drawingml/2006/',drawing)
          .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/',office);
      const mime=type==='diagramQuickStyle'?'diagramStyle':type;
      add(path,prefix+mime+'+xml',strToU8(xml));
    }
    if(key==='blip')files['word/diagrams/_rels/layout1.xml.rels']=container(relation(control,'image','../media/harbour.png')+relation(newID,'image','../media/harbour.png')+relation(wrong,'hyperlink'));
  }
  files[types]=strToU8(content);files[relPath]=container(refs);return pack(files);
 }
 function page(s,file,kind){
  const entries=[];let offset=0;
  do{
   const field=s.read({scope:'package',id:file,offset,limit:1}).word.part[kind];
   if(!field)return [];
   assert.equal(field.offset,offset);entries.push(...field.items);offset=field.nextOffset;
   if(offset===undefined)assert.equal(entries.length,field.total);
  }while(offset!==undefined);
  return entries;
 }
 function verify(name,ids,bytes,file,inspect,replace,bad=false){
  const slug=family+'-'+name;
  writeFileSync(join(out,slug+'-input.docx'),bytes);
  const verifyXsd=b=>validateOoxmlSchema(new Map(Object.entries(unzipSync(b))),[{path:file,contentType:file===main?'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml':'application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml'}],family);
  const schema=verifyXsd(bytes);assert.equal(schema.checkedParts,1,slug);
  if(!bad||name==='picture-uri')assert.equal(schema.invalidParts,0,slug+' '+JSON.stringify(schema.issues).slice(0,420));
  else assert.equal(schema.invalidParts,1,slug);
  const see=(s,changed)=>{
    const neighbor=page(s,main,'pictureFields').find(e=>e.name==='Chart 2');
    assert.ok(neighbor&&neighbor.embed==='rNeighbour'&&neighbor.status==='picture',slug+' neighbour');
    return inspect(s,changed);
  };
  let s=open(slug+'.docx',bytes);
  try{
   const before=see(s,false);
   if(replace){
    if(ids.includes('RR-001')){
     for(const [id,pattern] of [[wrong,/invalid-.*-relationship/u],[unbound,/missing-relationship/u]])
       assert.throws(()=>edit(bytes,file,root=>replace(root,id)),pattern);
     assert.deepEqual(see(s,false),before);
    }
    const result=edit(bytes,file,replace);
    assert.equal(verifyXsd(result).invalidParts,0,slug+' directed edit');
    s.close();s=open(slug+'.docx',result);bytes=result;
   }
   const view=see(s,!!replace);
   if(replace)assert.notDeepEqual(view,before);
   append(s);assert.deepEqual(see(s,!!replace),view);
   const outputs={};
   for(const mode of ['incremental','full']){
    const path=join(out,slug+'-'+mode+'.docx');
    writeFileSync(path,compileDocxArchive(s.ast(),readOoxmlArchive(bytes),mode));
    const result=readFileSync(path);outputs[mode]=sha(result);
    const after=open('again.docx',result);
    try{
     assert.deepEqual(see(after,!!replace),view);
     assert.equal(after.ast().word.blocks.filter(b=>b.text==='Change').length,1);
     assert.equal(verifyXsd(result).invalidParts,schema.invalidParts);
    }finally{after.close()}
   }
   report.push({name:slug,family,ids,file,before,view,directed:!!replace,schema,outputs});
  }finally{s.close()}
 }
 for(const [index,key] of attributes.entries()){
  if(strict&&['pict','href'].includes(key))continue;
  const file=key==='blip'?layout:main,role=roles[index],code='RR-'+String(index+2).padStart(3,'0');
  const required=['dm','lo','qs','cs'].includes(key);
  for(const [stage,id] of [['bound',control],['absent',undefined],['empty',''],['missing',unbound],['wrong',wrong],['spacing',' image ']]){
   const label=key+'-'+stage;
   const expected=stage==='absent'?'absent':stage==='bound'?'bound':stage==='wrong'?'wrong-type':'unresolved';
   verify(label,['RR-001',code],assemble(key,id),file,(s,changed)=>{
    const entries=page(s,file,'relationshipFields');
    const item=entries.find(e=>e.owner.endsWith('/@'+key)&&e.id!=='rNeighbour');
    if(stage==='absent'&&!required){assert.equal(item,undefined,label);return {state:'optional-absent'}}
    assert.ok(item,label+' '+JSON.stringify(entries));
    assert.equal(item.expected,role,label);assert.equal(item.id,changed?newID:id,label);assert.equal(item.state,expected,label);
    const diagnostics=s.read({scope:'package',id:file}).word.part.references?.items??[];
    if(stage!=='bound')assert.ok(diagnostics.some(e=>e.owner===item.owner&&!e.introduced),label+' retained');
    return item;
   },stage==='bound'?(tree,next=newID)=>{
    const target=nodes(tree,key==='id'?'hyperlink':key==='blip'?'shape':['pict','href'].includes(key)?'imagedata':required?'relIds':key.startsWith('top')?'top':key.startsWith('bottom')?'bottom':'blip');
    const field=target.map(n=>attr(n,key,r)).find(a=>a?.value===control);assert.ok(field);field.value=next;
   }:undefined,stage==='absent'&&required);
  }
 }
 const fixtures=[['valid',x=>x,'',null],['uri',x=>x,'graphic-data-uri','urn:incorrect'],['host',x=>x,'picture-host',null,false],
  ['namespace',x=>x.replace(/pic:pic/g,'q:pic'),'picture-namespace',null],['reverse',x=>x.replace(/(<pic:cNvPr [^>]*\/>)(<pic:cNvPicPr\/>)/u,'$2$1'),'order',null]];
 for(const key of ['nvPicPr','blipFill','spPr','cNvPr','cNvPicPr']){
  const expr=new RegExp('<pic:'+key+'(?: [^>]*)?(?:/>|>.*?</pic:'+key+'>)','u');
  fixtures.push(['missing-'+key,x=>x.replace(expr,''),'required',null],['double-'+key,x=>x.replace(expr,'$&$&'),'duplicate',null]);
 }
 for(const [label,mutate,issue,uri,host]of fixtures){
  const ids=['IP-002','IP-003'];if(!issue||label==='reverse'||/cNv/u.test(label))ids.unshift('IP-001');
  verify('picture-'+label,ids,assemble('embed',control,mutate,uri??pic,host??true),main,(s,changed)=>{
    const independent=page(s,main,'pictureFields');
    if(!Object.isFrozen(independent[0]))independent[0].name='Transient observer';
    const items=clean(page(s,main,'pictureFields'));assert.notEqual(items[0].name,'Transient observer');assert.equal(items.length,2,label);
    const item=items[0];assert.equal(item.status,issue?'retained-invalid':'picture',label);
    if(issue)assert.ok(item.faults.some(f=>f.reason===issue),label+' '+JSON.stringify(item));
    else {assert.equal(item.name,changed?'New chart':'Chart 1');assert.equal(item.embed,control)}
    return item;
  },issue?undefined:root=>{attr(at(root,'cNvPr',pic),'name').value='New chart'},!!issue);
 }
}
record('addresses',report);
