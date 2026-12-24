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
import { buildId, installed } from '../document-check.mjs';
// IS-04 supplement. Count real hosts separately from generated declarations.
// chart-options, diagram-options and drawing-options exercise native edits.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {SaxesParser} from 'saxes';
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { decodeOoxmlXmlSource } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {capture,independent,xmlDigest} from '../check-docx-compile-inputs.mjs';
import {catalogs,saveReport,ParseOption,XmlDocument,XmlLibError,XsdValidator} from '../docx-declarations.mjs';
import {samples,sha} from '../docx-extension-records.mjs';

const [,,root,manifest,folder,iso]=process.argv,out=resolve(folder);
const types={'a:ln':'LineProperties','a:lin':'LinearShadeProperties','a:path':'PathShadeProperties',
  'a:headEnd':'LineEndProperties','a:tailEnd':'LineEndProperties','a:bodyPr':'TextBodyProperties',
  'a:rPr':'TextCharacterProperties','a:defRPr':'TextCharacterProperties','a:endParaRPr':'TextCharacterProperties',
  'dgm:prSet':'ElemPropSet'};
const profiles=[...catalogs(iso)],rows=[];
mkdirSync(out,{recursive:true});
const inputs=samples(root,manifest);
const drawings={
  a:['graphicData','ln','headEnd','tailEnd','lin','path','bodyPr','rPr','endParaRPr','defRPr','themeManager'],
  c:['manualLayout','pageSetup'],
  dgm:['prSet','catLst','colorsDefHdr','colorsDefHdrLst','layoutDefHdr','layoutDefHdrLst','styleDefHdr','styleDefHdrLst'],
  compat:['legacyDrawing']
};
const compat=profiles.find(t=>t.code==='IT').read('dml-compatibility.xsd').namespace;
const targets=new Map([[compat,'compat']]);
for(const c of profiles)for(const [k,file] of [['a','main'],['dgm','diagram'],['c','chart']])
  targets.set(c.read('dml-'+file+'.xsd').namespace,k);
function scan(data){
  const parser=new SaxesParser({xmlns:true}),parents=[],found={};
  parser.on('opentag',tag=>{
    const k=targets.get(tag.uri),parent=parents.at(-1);
    if(k&&drawings[k].includes(tag.local)&&(tag.local!=='path'||parent==='a:gradFill')){
      const key=k+':'+tag.local;
      const count=found[key]??={elements:0,attributes:{}};
      count.elements++;
      if(types[key])(count.hosts??=[]).push(Object.fromEntries(Object.values(tag.attributes).filter(a=>a.uri==='').map(a=>[a.local,a.value])));
      for(const a of Object.values(tag.attributes))if(a.uri==='')count.attributes[a.local]=(count.attributes[a.local]??0)+1;
    }
    parents.push((k??'?')+':'+tag.local);
  });
  parser.on('closetag',()=>parents.pop());
  parser.write(decodeOoxmlXmlSource(data)).close();
  return found;
}
const shapes={},exceptions=[],files=[],totals={};
let checked=0;
for(const item of inputs){
  for(const [path,bytes] of readOoxmlArchive(item.read())){
    if(!/\.(xml|rels|svg|vml)$/iu.test(path))continue;
    const hash=sha(bytes);
    let found;
    try{found=shapes[hash]??=scan(bytes);}
    catch(e){
      assert.equal(item.id,'D074');
      assert.equal(path,'word/import/a48-damaged-receipt.xml');
      assert.match(e.message,/unclosed tag/iu);
      exceptions.push({id:item.id,path,hash,reason:e.message});
      continue;
    }
    checked++;
    if(Object.keys(found).length)files.push({id:item.id,family:item.family,path,hash,found});
    for(const [key,record]of Object.entries(found))totals[key]=(totals[key]??0)+record.elements;
  }
}
assert.equal(inputs.length,150);assert.equal(exceptions.length,1);
writeFileSync(join(out,'drawing-hosts.json'),JSON.stringify({tree:buildId(),
  manifest:sha(readFileSync(manifest)),checked,exceptions,totals,files},null,2)+'\n');
console.log('Original XML',checked,totals);

assert.equal(checked,2173);
assert.deepEqual(totals,{'a:lin':233,'a:ln':385,'a:path':226,'a:bodyPr':268,'a:graphicData':182,'a:rPr':22,
  'a:defRPr':2,'a:endParaRPr':19,'dgm:prSet':97,'dgm:catLst':6});
const option=ParseOption.XML_PARSE_NONET|ParseOption.XML_PARSE_NO_XXE;
const commonDefaults={vertOverflow:'overflow',horzOverflow:'overflow',vert:'horz',wrap:'square',lIns:'91440',tIns:'45720',
  rIns:'91440',bIns:'45720',numCol:'1',spcCol:'0',rtlCol:'false',fromWordArt:'false',anchor:'t',anchorCtr:'false',
  forceAA:'false',compatLnSpc:'false'};
const additions={LineProperties:{algn:'ctr'},LineEndProperties:{w:'med',len:'med'},
  LinearShadeProperties:{ang:'0',scaled:'1'},PathShadeProperties:{path:'shape'},TextCharacterProperties:{noProof:'0'},
  ElemPropSet:{coherent3DOff:'false',phldr:'false'}};
function escape(v){return v.replaceAll('&','&amp;').replaceAll('"','&quot;').replaceAll('<','&lt;');}
for(const {code,read,family,profile,iso2026}of profiles){
  const a=read('dml-main.xsd'),d=read('dml-diagram.xsd'),modern=!!iso2026;
  function part(name,xml,state){
    const path=name+'.xml';
    const result=validateOoxmlSchema(new Map([[path,Buffer.from(xml)]]),[{path,contentType:'application/xml'}],family,undefined,{iso2026});
    assert.equal(result.skippedParts,Number(state==='unbound'),name);
    assert.equal(result.checkedParts,Number(state!=='unbound'),name);
    assert.equal(result.invalidParts,Number(state==='invalid'),name);
    rows.push({code,name,xml,state,issues:result.issues});
  }
  for(const [label,inner,accepted]of [['empty','/>',true],['shaped',' spid="_x0000_s23"/>',true],
      ['extra',' bad="1"/>',false],['child','><dc:child/></dc:legacyDrawing>',false]]){
    part('compat-'+label,'<dc:legacyDrawing xmlns:dc="'+compat+'"'+inner,code==='IT'?accepted?'valid':'invalid':'unbound');
  }
  part('manager','<a:themeManager xmlns:a="'+a.namespace+'"/>',modern?'invalid':'valid');
  part('manager-bad','<a:themeManager xmlns:a="'+a.namespace+'" bad="1"/>','invalid');
  const defaults={...additions,TextBodyProperties:{...commonDefaults,...family==='strict'?{rot:'0',spcFirstLastPara:'false'}:{}}};
  const element=(name)=>'<xsd:element name="'+name+'" type="'+(name==='ElemPropSet'?'d':'a')+':CT_'+name+'"/>';
  const wrapper='<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:a="'+a.namespace+'" xmlns:d="'+d.namespace+'">'+
    [a,d].map(s=>'<xsd:import namespace="'+s.namespace+'" schemaLocation="'+profile.paths.get(s.namespace)+'"/>').join('')+
    Object.keys(defaults).map(element).join('')+'</xsd:schema>';
  const doc=XmlDocument.fromString(wrapper,{option,url:'drawing-attributes-'+code+'.xsd'});
  const schema=XsdValidator.fromDoc(doc);
  doc.dispose();
  function test(name,spec,expected,origin){
    const xml='<'+name+Object.entries(spec).map(([k,v])=>' '+k+'="'+escape(v)+'"').join('')+'/>';
    const input=XmlDocument.fromString(xml,{option});
    let errors=[];
    try{schema.validate(input);}
    catch(e){
      if(!(e instanceof XmlLibError)||!e.details?.length)throw e;
      errors=e.details.map(err=>err.message);
    }finally{input.dispose();}
    assert.equal(!errors.length,expected,code+' '+origin+' '+xml+' '+JSON.stringify(errors));
    if(!expected)for(const message of errors)assert.ok(Object.keys(spec).some(k=>message.includes("attribute '"+k+"'")),message);
    rows.push({code,name,origin,spec,expected,errors});
  }
  try{
    for(const [name,values]of Object.entries(defaults)){
      const declaration=(name==='ElemPropSet'?d:a).named.get('complexType:CT_'+name);
      const attrs=Object.fromEntries(declaration.children.filter(n=>n.kind==='attribute').map(n=>[n.attr.name,n.attr]));
      for(const [key,value]of Object.entries(values)){
        assert.equal(attrs[key].default,modern?value:undefined,name+' '+key);
        test(name,{[key]:value},true,'explicit');
        test(name,{[key]:'invalid-value'},false,'invalid');
      }
      test(name,{},true,'omitted');
      if(name==='TextBodyProperties'){
        assert.equal(!!attrs.rot,code!=='IT');assert.equal(!!attrs.spcFirstLastPara,code!=='IT');
        test(name,{rot:'0'},code!=='IT','zero');
        test(name,{spcFirstLastPara:'0'},code!=='IT','zero');
      }
      rows.push({code,name,line:declaration.line,defaults:Object.fromEntries(Object.entries(attrs).filter(([,v])=>v.default!==undefined).map(([k,v])=>[k,v.default]))});
    }
    for(const {id,path,found,family:source}of files)if(source===family){
      for(const [key,record]of Object.entries(found))for(const [index,spec]of (record.hosts??[]).entries()){
        const removed=code==='IT'&&key==='a:bodyPr'&&('rot'in spec||'spcFirstLastPara'in spec);
        test(types[key],spec,!removed,id+'/'+path+'/'+key+'['+(index+1)+']');
      }
    }
  }finally{schema.dispose();}
}
const affected=rows.filter(r=>r.origin?.startsWith('D')&&!r.expected);
assert.deepEqual(affected.map(r=>r.origin.split('/')[0]),[...Array(3).fill('D088'),...Array(8).fill('D140')]);
for(const r of affected){
  assert.equal(r.code,'IT');assert.equal(r.spec.spcFirstLastPara,'0');
  assert.equal(r.errors.length,1);assert.match(r.errors[0],/attribute 'spcFirstLastPara'.*not allowed/u);
}


// These two diagram caches have an extension root. The type-level result
// above is about their child attributes only. Keep the extension part intact.
for(const id of new Set(affected.map(r=>r.origin.split('/')[0]))){
  const item=inputs.find(s=>s.id===id);
  const original=item.read(),s=open(item.name,original),path='word/diagrams/drawing1.xml';
  const cache=readOoxmlArchive(original).get(path);
  const text='A neighbouring note on the diagram.';
  try{
    assert.ok(s.apply({kind:'word.insertParagraph',text}).changed);
    const {bytes,hashes,orders}=independent(capture(s));
    for(const [mode,built]of Object.entries(bytes)){
      const after=readOoxmlArchive(built).get(path);
      assert.equal(xmlDigest(after),xmlDigest(cache));
      if(mode==='incremental')assert.equal(sha(after),sha(cache));
      assert.deepEqual(scan(after),scan(cache));
      const file=id+'-'+mode+'.docx';
      writeFileSync(join(out,file),built);
      const cold=open(file,readFileSync(join(out,file)));
      try{
        assert.ok(cold.ast().word.blocks.some(p=>p.text===text));
        assert.equal(cold.state().format,'docx');
        assert.deepEqual(scan(cold.readPart(path)),scan(cache));
      }finally{cold.close();}
      rows.push({code:'IT',id,mode,raw:sha(cache),saved:sha(after),input:item.hash,part:path,orders,hashes});
    }
  }finally{s.close();}
}
saveReport(out,'drawing-declarations',rows);
