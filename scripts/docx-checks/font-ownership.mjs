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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'font-ownership');
// Font table relationships belong to a source part. Never reconstruct them
// from the installed fonts, the visible run names, or a default ZIP pathname.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,readdirSync,mkdirSync} from 'node:fs';
import {join,posix,resolve} from 'node:path';
import {SaxesParser} from 'saxes';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const root=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const hash=b=>createHash('sha256').update(b).digest('hex');
const report={tree:buildId(),inputs:{},sources:[],cases:[],edits:[]};
const record=()=>writeFileSync(join(out,'fonts.json'),JSON.stringify(report,null,2)+'\n');
const table='word/fontTable.xml',rels='word/_rels/fontTable.xml.rels',links='word/_rels/document.xml.rels',types='[Content_Types].xml';
const data=name=>readFileSync(join(root,name));
const file='docx-14-embedded-font-and-paragraph-flow.docx',strict='docx-95-strict-web-handover.docx';
const invalid='docx-95-strict-invalid-lexicals.docx';
const T='http://schemas.openxmlformats.org/wordprocessingml/2006/main',S='http://purl.oclc.org/ooxml/wordprocessingml/main';
const rt='http://schemas.openxmlformats.org/officeDocument/2006/relationships',rs='http://purl.oclc.org/ooxml/officeDocument/relationships';
const slots=['embedRegular','embedBold','embedItalic','embedBoldItalic'];
const styles=['regular','bold','italic','boldItalic'];
const tags=bytes=>{
  const result=[],parser=new SaxesParser({xmlns:true});
  parser.on('opentag',n=>result.push({name:n.local,ns:n.uri,attr:Object.fromEntries(Object.entries(n.attributes).map(([k,a])=>[k,a.value]))}));
  parser.write(strFromU8(bytes)).close();
  return result;
};
const xml=(parts,name)=>strFromU8(parts[name]);
const set=(parts,name,value)=>{parts[name]=strToU8(value)};
const change=(parts,name,a,b)=>{
  const before=xml(parts,name),after=before.replace(a,b);
  assert.notEqual(before,after,'no match in '+name+' for '+a);
  set(parts,name,after);
};
const archive=parts=>Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1),level:1}));
const read=(s,scope,props)=>s.read({scope,...props}).word;
const fontId='Echo Ink Fixture Metric';
const extract=(s,id)=>read(s,'fonts',{id}).item;

function inventory(){
  const variants=new Set(),excluded=[];
  for(const name of readdirSync(root).filter(n=>/\.(?:docx|docm|dotm|dotx)$/iu.test(n)).sort()){
    const raw=data(name);
    if(raw[0]!==80||raw[1]!==75)continue;
    let parts;
    try{parts=unzipSync(raw)}catch{continue}
    if(!parts[links])continue;
    const relation=tags(parts[links]).filter(t=>t.name==='Relationship'&&[rt+'/fontTable',rs+'/fontTable'].includes(t.attr.Type));
    if(!relation.length)continue;
    let s;
    try{s=open(name,raw)}
    catch(e){
      if(!/^(?:docx-41-(invalid-document-crc|relabelled-package)|docx-103-)/u.test(name))throw e;
      excluded.push({name,reason:e.message});continue;
    }
    try{
      const w=s.ast().word,{fontTable,fonts}=w;
      assert.equal(relation.length,1);
      const {Target,Id,Type}=relation[0].attr;
      const path=posix.resolve('/word',Target).slice(1);
      assert.deepEqual({...fontTable},{owner:'word/document.xml',partPath:path,relationshipId:Id,relationshipType:Type});
      const rawTags=tags(parts[path]);
      const ns=Type===rs+'/fontTable'?S:T;
      assert.equal(rawTags[0].ns,ns);assert.equal(rawTags[0].name,'fonts');
      const names=rawTags.filter(n=>n.ns===ns&&n.name==='font').map(n=>n.attr['w:name']);
      assert.deepEqual(fonts.map(f=>f.name),names,name);
      const charset=rawTags.filter(n=>n.ns===ns&&n.name==='charset').map(n=>[n.attr['w:val'],n.attr['w:characterSet']]);
      assert.deepEqual(fonts.filter(f=>'effectiveCharacterSet'in f).map(f=>[f.charset,f.characterSet]),charset,name);
      const count=rawTags.filter(n=>n.ns===ns&&slots.includes(n.name)).length;
      const embeddings=fonts.flatMap(f=>f.embeddings);
      assert.equal(embeddings.length,count);
      const view=read(s,'fonts',{limit:3});
      assert.equal(view.total,names.length);
      assert.deepEqual(view.fontTable,fontTable);
      let decoded=0;
      if(count){
        const ids=tags(parts[rels]).filter(r=>r.name==='Relationship').map(r=>r.attr);
        for(const font of fonts.filter(f=>f.embeddings.length)){
          const item=extract(s,font.name);
          assert.deepEqual(item.embeddings,font.embeddings);
          for(const e of item.embeddings){
            variants.add(e.style);
            const link=ids.find(r=>r.Id===e.relationshipId);
            assert.equal(link.Type,rt+'/font');assert.equal(posix.join('word',link.Target),e.partPath);
            const src=Buffer.from(parts[e.partPath]);
            assert.equal(hash(src),e.sha256);
            if(e.contentType.endsWith('obfuscatedFont')){
              const mask=Buffer.from(e.fontKey.replace(/[{}-]/gu,''),'hex').reverse();
              assert.equal(mask.length,16);
              for(let j=0;j<32;j++)src[j]^=mask[j%16];
            }
            const got=s.readPreviewResource(e.resourceId);
            assert.ok(got.mimeType.startsWith('font/'));assert.equal(hash(got.bytes),hash(src));decoded++;
          }
        }
      }
      assert.equal(decoded,count);
      report.sources.push({name,source:hash(raw),table:hash(parts[path]),id:Id,family:ns===S?'S':'T',
        names:names.length,characterSets:charset.length,decoded,errors:view.diagnostics??[]});
    }finally{s.close()}
  }
  report.excluded=excluded;
  record();
  assert.deepEqual(variants,new Set(styles));
  assert.ok(report.sources.length>=119,'missing published font sources');
  console.log('sources',report.sources.length,'decoded',report.sources.reduce((n,r)=>n+r.decoded,0));
}
inventory();

const { validateWordSchema } = await installed('growth.document.docx/dist/engine/docxRuntime/wordSchemaValidation.js');
const fontsRoot=(w,r,content)=>'<w:fonts xmlns:w="'+w+'" xmlns:r="'+r+'">'+content+'</w:fonts>';
const entry=content=>'<w:font w:name="Gauge">'+content+'</w:font>';
const sigAttrs=['usb0','usb1','usb2','usb3','csb0','csb1'];
const sig=skip=>'<w:sig '+sigAttrs.flatMap((key,i)=>skip===key?[]:['w:'+key+'="0000000'+(i+1)+'"']).join(' ')+'/>';
function schema(){
  for(const [w,r,family] of [[S,rs,'strict'],[T,rt,'transitional']]){
    function check(label,content,ok=true,path=table){
      const source=Buffer.from(content);
      const v=validateWordSchema(new Map([[path,source]]),[{path,contentType:'application/xml'}],family);
      assert.equal(v.checkedParts,1);
      assert.equal(v.invalidParts,Number(!ok),JSON.stringify([label,family,v.issues.slice(0,2)]));
      report.cases.push({family,label,hash:hash(source),valid:ok,...(!ok?{first:v.issues[0]}:{})});
    }
    const checkFonts=(label,body,pass)=>check(label,fontsRoot(w,r,body),pass);
    const font=(label,body,pass)=>checkFonts(label,entry(body),pass);
    checkFonts('empty list','');
    checkFonts('one font',entry(''));
    checkFonts('many fonts',Array.from({length:160},(_,i)=>'<w:font w:name="Family '+i+'"/>').join(''));
    checkFonts('wrong entry','<w:rFonts/>',false);
    checkFonts('font name missing','<w:font/>',false);
    checkFonts('unknown font attribute','<w:font w:name="Mono" w:part="wrong"/>',false);
    const elements=['<w:altName w:val="G"/>','<w:panose1 w:val="020B0604020202020204"/>','<w:charset/>',
      '<w:family w:val="auto"/>','<w:notTrueType/>','<w:pitch w:val="variable"/>',sig(),
      ...slots.map((k,i)=>'<w:'+k+' r:id="f'+i+'"/>')];
    font('all eleven children',elements.join(''));
    for(const [i,child] of elements.entries()){
      font('duplicate '+i,child+child,false);
      if(i)font('order '+i,child+elements[i-1],false);
    }
    font('charset absent','');
    font('charset default','<w:charset/>');
    font('charset name','<w:charset w:characterSet="windows-1252"/>');
    font('charset byte','<w:charset w:val="FE"/>',w===T);
    font('charset malformed byte','<w:charset w:val="GG"/>',false);
    font('charset long byte','<w:charset w:val="FF00"/>',false);
    font('charset undeclared','<w:charset w:encoding="GBK"/>',false);
    for(const [key,options] of [['family',['decorative','modern','roman','script','swiss','auto']],['pitch',['fixed','variable','default']]]){
      for(const v of options)font(key+' '+v,'<w:'+key+' w:val="'+v+'"/>');
      font(key+' missing','<w:'+key+'/>',false);
      font(key+' unknown','<w:'+key+' w:val="invalid"/>',false);
    }
    font('panose value missing','<w:panose1/>',false);
    for(const n of [0,3,9,10,11])font('panose length '+n,'<w:panose1 w:val="'+'AB'.repeat(n)+'"/>',n===10);
    font('panose wrong digit','<w:panose1 w:val="1202060305040502Z304"/>',false);
    for(const key of sigAttrs)font('missing '+key,sig(key),false);
    font('signature too short',sig().replace('00000002','02'),false);
    font('signature too long',sig().replace('00000004','00000004AB'),false);
    font('signature malformed',sig().replace('00000006','G0000006'),false);
    const guid='{12345678-ABCD-1234-0000-ABCDEF012345}';
    for(const key of slots){
      const variant=(id,attr)=>'<w:'+key+(id?' r:id="local"':'')+attr+'/>';
      font(key+' omitted options',variant(true,''));
      font(key+' inherited id missing',variant(false,' w:fontKey="'+guid+'"'),false);
      font(key+' key invalid',variant(true,' w:fontKey="FA12"'),false);
      font(key+' key lowercase',variant(true,' w:fontKey="'+guid.toLowerCase()+'"'),false);
      for(const v of ['0','1','true','false','on','off','2']){
        font(key+' subsetted '+v,variant(true,' w:fontKey="'+guid+'" w:subsetted="'+v+'"'),
          v!=='2'&&(w===T||!['on','off'].includes(v)));
      }
    }
    const run=(key,attrs,ok=true)=>{
      check(key,'<w:document xmlns:w="'+w+'"><w:body><w:p><w:r><w:rPr><w:rFonts '+attrs+
        '/></w:rPr><w:t>Type</w:t></w:r></w:p></w:body></w:document>',ok,'word/document.xml');
    };
    run('rFonts empty','');
    run('all slots','w:hint="eastAsia" w:ascii="A" w:hAnsi="B" w:eastAsia="C" w:cs="D" w:asciiTheme="majorAscii" '+
      'w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="minorBidi"');
    for(const hint of ['default','eastAsia','cs','other'])run('hint '+hint,'w:hint="'+hint+'"',['default','eastAsia'].includes(hint));
    for(const k of ['asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme']){
      for(const role of ['major','minor'])for(const language of ['EastAsia','Bidi','Ascii','HAnsi'])
        run(k+' '+role+language,'w:'+k+'="'+role+language+'"');
      run(k+' unknown','w:'+k+'="majorRoman"',false);
    }
    run('rFonts invalid property','w:csTheme="majorBidi"',false);
  }
  record();
  console.log('schema',report.cases.length);
}
schema();

const original=()=>unzipSync(data(file));
const rootType='application/vnd.openxmlformats-officedocument.wordprocessingml.';
const primary='word/document.xml';
const link=/<Relationship [^>]*\/fontTable"[^>]*\/>/u;
function move(parts){
  const target='word/alternate-fonts.xml';
  parts[target]=parts[table];delete parts[table];
  parts['word/_rels/alternate-fonts.xml.rels']=parts[rels];delete parts[rels];
  change(parts,links,'Target="fontTable.xml"','Target="alternate-fonts.xml"');
  change(parts,types,'/'+table,'/'+target);
  return target;
}
function library(parts){
  change(parts,links,'</Relationships>','<Relationship Id="library" Target="glossary/document.xml" Type="'+rt+'/glossaryDocument"/></Relationships>');
  set(parts,'word/glossary/document.xml','<w:glossaryDocument xmlns:w="'+T+'"><w:docParts/></w:glossaryDocument>');
  set(parts,'word/glossary/_rels/document.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rId7" Target="fontTable.xml" Type="'+rt+'/fontTable"/></Relationships>');
  set(parts,'word/glossary/fontTable.xml',fontsRoot(T,rt,entry('<w:charset w:characterSet="GB2312"/><w:family w:val="roman"/>'+sig())));
  change(parts,types,'</Types>','<Override PartName="/word/glossary/document.xml" ContentType="'+rootType+'document.glossary+xml"/>'+
    '<Override PartName="/word/glossary/fontTable.xml" ContentType="'+rootType+'fontTable+xml"/></Types>');
}
function relationships(){
  report.edges=[];
  function test(label,mutate,error,expect,verify=()=>{}){
    const parts=original();
    mutate(parts);
    const raw=archive(parts);
    const s=open(file,raw);
    try{
      const w=s.ast().word,view=read(s,'fonts');
      const errors=view.diagnostics?.map(d=>d.code)??[];
      if(error)assert.ok(errors.includes(error),label+': '+JSON.stringify(errors));
      else assert.deepEqual(errors,[],label);
      const f=w.fonts?.find(x=>x.name===fontId);
      if(expect===null){
        assert.equal(view.total,0,label);assert.equal(w.fontTable,undefined);assert.equal(f,undefined);
      }else{
        assert.equal(f.embeddings.length,expect,label);assert.deepEqual(extract(s,fontId).embeddings,f.embeddings);
        if(expect===3)assert.deepEqual(f.embeddings.map(e=>e.style),styles.slice(1));
      }
      verify(f,w,view);
      report.edges.push({label,source:hash(raw),owner:w.fontTable,slots:f?.embeddings.map(e=>[e.style,e.subsetted]),errors:view.diagnostics??[]});
    }finally{s.close()}
  }
  test('missing relation',p=>change(p,links,link,''),null,null);
  test('wrong relation',p=>change(p,links,rt+'/fontTable','urn:other/fontTable'),null,null);
  test('two font tables',p=>change(p,links,link,m=>m+m.replace('rId7','rId999')),'ambiguous-definition',null);
  test('external table',p=>change(p,links,'Target="fontTable.xml"','TargetMode="External" Target="https://example.invalid/fontTable.xml"'),'external-definition',null);
  test('no destination',p=>{delete p[table];delete p[rels]},'missing-definition',null);
  test('wrong table type',p=>change(p,types,rootType+'fontTable+xml','application/xml'),'definition-content-type',null);
  test('other namespace',p=>change(p,table,T,'urn:unrelated'),'definition-root',null);
  test('other root',p=>change(p,table,/w:fonts/gu,'w:fontList'),'definition-root',null);
  test('alternate target',move,null,4,(_,w)=>assert.equal(w.fontTable.partPath,'word/alternate-fonts.xml'));
  test('glossary and main share ID',library,null,4,(_,w)=>{
    const g=w.glossaryDefinitions;
    assert.equal(g.fontTable.owner,'word/glossary/document.xml');
    assert.equal(g.fontTable.partPath,'word/glossary/fontTable.xml');
    assert.equal(g.fontTable.relationshipId,w.fontTable.relationshipId);
    assert.deepEqual(g.fonts.map(f=>f.name),['Gauge']);assert.equal(g.fonts[0].effectiveCharacterSet,'GB2312');
    assert.ok(!w.fonts.some(f=>f.name==='Gauge'));
  });
  const slot=(label,from,to,error,count=3,check)=>test(label,p=>change(p,table,from,to),error,count,check);
  slot('no key on obfuscated font',/ w:fontKey="[^"]+"/u,'','font-key');
  slot('wrong guid',/w:fontKey="[^"]+"/u,'w:fontKey="not-a-guid"','font-key');
  slot('xml ID not relationship id','r:id="rIdMetric1"','w:id="rIdMetric1"','font-relationship');
  slot('duplicate first slot',/<w:embedRegular[^>]*\/>/u,'$&$&','duplicate-font-slot',4);
  slot('missing signature word','<w:embedRegular',sig('usb1')+'<w:embedRegular','font-hex',4,f=>{
    assert.deepEqual(f.signature,{unicodeSubsets:['00000001',null,'00000003','00000004'],codePageSubsets:['00000005','00000006']});
  });
  slot('charset defaults','<w:family w:val="modern"/><w:pitch w:val="fixed"/><w:embedRegular',
    '<w:charset/><w:family w:val="modern"/><w:pitch w:val="fixed"/><w:embedRegular',null,4,f=>{
      assert.equal(f.characterSet,undefined);assert.equal(f.effectiveCharacterSet,'ISO-8859-1');
    });
  for(const [value,flag] of [['1',true],['true',true],['0',false],['off',false],['bogus',undefined]]){
    slot('subsetted '+value,'<w:embedRegular','<w:embedRegular w:subsetted="'+value+'"',
      flag===undefined?'font-subsetted':null,4,f=>assert.equal(f.embeddings[0].subsetted,flag));
  }
  test('font link used for image',p=>change(p,rels,rt+'/font',rt+'/image'),'font-relationship',3);
  test('external binary',p=>change(p,rels,'Target="fonts/gauge-1.odttf"','TargetMode="External" Target="https://example.invalid/f"'),'external-font',3);
  test('wrong binary type',p=>change(p,types,'</Types>','<Override PartName="/word/fonts/gauge-1.odttf" ContentType="image/png"/></Types>'),'font-content-type',3);
  test('missing binary',p=>{delete p['word/fonts/gauge-1.odttf']},'missing-font',3);
  record();
  console.log('edges',report.edges.length);
}
relationships();

const slotsInput={ascii:'Family A',hAnsi:'Family H',eastAsia:'Family E',cs:'Family C',hint:'eastAsia',
  asciiTheme:'majorAscii',hAnsiTheme:'minorHAnsi',eastAsiaTheme:'majorEastAsia',cstheme:'minorBidi'};
function addRun(parts,hint){
  const attrs=Object.entries({...slotsInput,hint}).map(([k,v])=>'w:'+k+'="'+v+'"').join(' ');
  change(parts,primary,'<w:body>','<w:body><w:p><w:r><w:rPr><w:rFonts '+attrs+'/></w:rPr><w:t>字形 ABC</w:t></w:r></w:p>');
}
async function cycle(name,raw,label,format=false,refs){
  const before=unzipSync(raw),s=open(name,raw);
  report.inputs[name]=hash(data(name));
  const path=s.ast().word.fontTable.partPath;
  const savedFonts=w=>({fonts:w.fonts,owner:w.fontTable,library:w.glossaryDefinitions?.fonts,table:w.fontTableAst});
  const start=savedFonts(s.ast().word);
  const schema=await s.validateSchema(undefined,path);
  assert.equal(schema.checkedParts,1);
  assert.equal(schema.invalidParts,Number(name===invalid));
  if(name===invalid){
    assert.match(schema.issues[0].detail,/panose1/u);
    assert.ok(read(s,'fonts').diagnostics.some(d=>d.code==='font-hex'&&d.value==='000000'&&d.length===10));
    assert.ok(JSON.stringify(start.table).includes('000000'));
  }
  if(name===file){
    const f=extract(s,fontId);
    assert.deepEqual([f.alternateName,f.family,f.pitch],['Courier New','modern','fixed']);
    assert.deepEqual(f.embeddings.map(e=>[e.style,e.fontKey,e.subsetted]),styles.map((style,i)=>
      [style,'{1122334'+(i+1)+'-5566-7788-99AA-BBCCDDEEFF00}',false]));
  }
  if(refs)assert.deepEqual(s.ast().word.blocks[0].runs[0].fontReferences,refs);
  const base=Buffer.from(s.serialize()),p=s.ast().word.blocks[1];
  const choice='Uninstalled Local Test Face 1216';
  const op=format?{kind:'word.setRunFormat',paragraphId:p.id,startOffset:0,endOffset:3,format:{fontFamily:choice}}:
    {kind:'word.insertParagraph',text:'字体表保留验证'};
  s.apply(op);
  const updated=Buffer.from(s.serialize());
  assert.ok(!base.equals(updated));assert.deepEqual(savedFonts(s.ast().word),start);
  const assertAfter=word=>{
    assert.deepEqual(savedFonts(word),start);
    if(refs)assert.deepEqual(word.blocks[0].runs[0].fontReferences,refs);
    if(format){
      const [a,b]=word.blocks[1].runs;
      assert.equal(a.text,p.text.slice(0,3));
      for(const key of ['ascii','eastAsia','hAnsi','cs'])assert.equal(a.fontReferences[key],choice);
      assert.equal(b.text,p.text.slice(3));assert.deepEqual(b.fontReferences,p.runs[0].fontReferences);
    }else assert.ok(word.blocks.some(p=>p.text==='字体表保留验证'));
  };
  assertAfter(s.ast().word);
  s.undo();assert.ok(Buffer.from(s.serialize()).equals(base));assert.deepEqual(savedFonts(s.ast().word),start);
  s.redo();assertAfter(s.ast().word);assert.ok(Buffer.from(s.serialize()).equals(updated));
  const saved=Buffer.from(s.save());s.close();
  const after=unzipSync(saved);
  const changed=[...new Set([...Object.keys(before),...Object.keys(after)])].filter(k=>
    !before[k]||!after[k]||hash(before[k])!==hash(after[k]));
  assert.deepEqual(changed,[primary]);
  const reopened=open(name,saved);
  try{
    assertAfter(reopened.ast().word);
    assert.equal((await reopened.validateSchema(undefined,path)).invalidParts,schema.invalidParts);
    assert.equal(read(reopened,'fonts').total,start.fonts.length);
    assert.equal(hash(data(name)),report.inputs[name]);
    report.edits.push({label,name,op,source:hash(raw),saved:hash(saved),table:hash(after[path]),changed,
      undo:hash(base),redo:hash(updated),reopened:true,refs,schema});
  }finally{reopened.close()}
  record();
}
for(const name of [file,strict,invalid])await cycle(name,data(name),name,name===file);
const dual=original();move(dual);library(dual);
await cycle(file,archive(dual),'alternate path and glossary');
for(const name of [file,strict])for(const hint of ['eastAsia','cs']){
  const parts=unzipSync(data(name));addRun(parts,hint);
  await cycle(name,archive(parts),'all nine attributes '+hint,false,{...slotsInput,hint});
}
console.log('edits and cold opens',report.edits.length);
