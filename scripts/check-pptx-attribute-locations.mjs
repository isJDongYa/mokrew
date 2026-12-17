// Compare the real synchronous and cooperative readers, the explicit source
// inspector and both compiler modes. This script never edits the input corpus.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {loadavg} from 'node:os';
import {join,resolve} from 'node:path';
import {setTimeout as wait} from 'node:timers/promises';
import {pathToFileURL} from 'node:url';
import {unzipSync,zipSync} from 'fflate';

const [before,after,directory,mode='all']=process.argv.slice(2);
assert.ok(before&&after&&directory&&process.env.MOKREW_TEST1_DIR);
const root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
const sha=data=>createHash('sha256').update(data).digest('hex');
const hash=value=>sha(JSON.stringify(value));
const load=async tree=>{
  const path=resolve(tree,'node_modules/@mokrew');
  const web=part=>import(pathToFileURL(join(path,'growth.document.pptx/dist/engine/pptxRuntime',part)));
  const opc=part=>import(pathToFileURL(join(path,'document/dist/opc/ooxml',part)));
  const {openPptxDocument,parsePptxDocument}=await web('parser/document.js');
  return {
    version:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),
    parse:parsePptxDocument,
    open:openPptxDocument,
    session:(await web('session.js')).createPptxDocumentSession,
    markup:(await web('parser/markup.js')).readPptxMarkupPart,
    decode:(await opc('xmlAst.js')).decodeOoxmlXmlSource,
    fromXml:(await opc('xmlAst.js')).parseOoxmlXml,
    filter:(await web('ast/opaqueMarkup.js')).needsPptxAttributeLocations,
    inspect:(await web('presentation/sourceInspection.js')).inspectPresentationXmlSource,
  };
};
const a=await load(before),b=await load(after);
assert.equal(typeof b.filter,'function');
assert.notEqual(a.version,b.version);
const report={before:a.version,after:b.version,mode,xml:[],files:[],edited:[]};
const out=resolve(directory);
mkdirSync(out);
const save=(name,bytes)=>{const file=join(out,name);writeFileSync(file,bytes,{flag:'wx'});return readFileSync(file)};
const fixture=file=>readFileSync(join(root,file));
const regular='pptx-01-operations-briefing.pptx',large='pptx-70-large-composite-geometry.pptx';
const part='ppt/slides/slide1.xml';
const ns='http://schemas.openxmlformats.org/presentationml/2006/main';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const probe='probe:flag \t= \'𠮷 &amp; 中文 > 1\'';
const declarations='xmlns:probe="urn:probe-opaque" xmlns:mc="'+mc+'" mc:Ignorable="probe"';
const unknown='<p:sld xmlns:p="'+ns+'" '+declarations+' show="1" '+probe+' probe:empty="">\r\n'+
  '<p:cSld name="A" xml:lang="zh"><p:spTree/></p:cSld>'+
  '<probe:box xmlns:probe="urn:probe-inner" probe:flag="&#x1F600;"/>'+
  '<mc:AlternateContent><mc:Choice Requires="probe"><probe:hidden probe:other="x"/></mc:Choice>'+
  '<mc:Fallback><p:extLst probe:field="f"/></mc:Fallback></mc:AlternateContent></p:sld>';
const ordinary='<p:sld xmlns:p="'+ns+'" show="1"><p:cSld xml:space="preserve" name="x"/></p:sld>';
function ranges(engine,raw,filter=false) {
  const locations=new WeakMap(),attributeLocations=new WeakMap(),elements=[],attrs=[],tags=[];
  const document=engine.fromXml(raw,part,{locations,attributeLocations,
    ...(filter?{attributeLocationsForElement:engine.filter}:{})});
  const walk=parent=>{for(const node of parent.children){
    if(node.kind!=='element')continue;
    const span=locations.get(node);
    assert.ok(span&&span.start<span.end);
    elements.push(span);
    const positions=node.attributes.map(x=>attributeLocations.get(x));
    tags.push(positions);
    for(const x of positions)if(x)attrs.push(x);
    walk(node);
  }};
  walk(document);return {document,elements,attrs,tags};
}
function lexical(source,refs,bytes) {
  const decoded=new Map();
  for(const m of refs){
    if(bytes&&!decoded.has(m.partPath))decoded.set(m.partPath,b.decode(bytes.get(m.partPath)));
    const raw=bytes?decoded.get(m.partPath):source;
    assert.equal(raw.slice(m.characterStart,m.characterEnd),m.lexical);
    assert.ok(m.characterStart>=0&&m.characterEnd>m.characterStart);
  }
  return hash(refs);
}
function positions(){
  for(const [label,source] of [['ordinary',ordinary],['extension',unknown],['strict',unknown.replace(ns,'http://purl.oclc.org/ooxml/presentationml/main')]]){
    const full=ranges(a,source),current=ranges(b,source),selected=ranges(b,source,true);
    assert.deepEqual(current,full);
    assert.deepEqual(selected.elements,full.elements);
    assert.deepEqual(selected.document,full.document);
    assert.ok(selected.attrs.length<full.attrs.length);
    for(const [i,tag] of selected.tags.entries())if(tag.some(Boolean))assert.deepEqual(tag,full.tags[i]);
    const bytes=Buffer.from(source),entries=new Map([[part,bytes]]);
    const capture=engine=>{
      const records=[];
      const document=engine.markup(entries,part,m=>records.push(m));
      assert.deepEqual(engine.markup(entries,part),document);
      lexical(source,records);return records;
    };
    const records=capture(b);
    assert.deepEqual(records,capture(a));
    if(label==='ordinary'){
      assert.equal(records.length,0);assert.equal(selected.attrs.length,0);
    }else{
      const retained=records.filter(r=>r.kind==='unsupported-attribute');
      for(const value of [probe,'probe:empty=""','probe:flag="&#x1F600;"','probe:field="f"']){
        assert.ok(retained.some(m=>m.lexical===value),value);
      }
      assert.ok(records.some(m=>m.kind==='inactive-compatibility-branch'));
    }
    for(const section of ['source-elements','source-attributes']){
      const inspect=engine=>engine.inspect(bytes,part,section,'',0,999,{});
      const {rows,total}=inspect(b);
      assert.deepEqual({rows,total},inspect(a));
      const attr=section==='source-attributes';
      assert.equal(total,(attr?full.attrs:full.elements).length);
      for(const [i,{detail:d}] of rows.entries()){
        const x=(attr?full.attrs:full.elements)[i];
        assert.equal(d.position,x.start);assert.equal(d.end,attr?x.valueEnd+1:x.end);
        if(attr){
          assert.equal(d.quote,source[x.valueStart-1]);
          const args=[bytes,part,section,'name='+d.name+' path='+d.path,0,1,{raw:1,decoded:1}];
          assert.deepEqual(b.inspect(...args),a.inspect(...args));
        }
      }
    }
    report.xml.push({label,elements:full.elements.length,attributes:full.attrs.length,
      selectiveAttributes:selected.attrs.length,opaque:records.length,digest:hash(records)});
  }
}
function modified(extra){
  const parts=unzipSync(fixture(regular)),original=Buffer.from(parts[part]).toString();
  const source=original.replace('<p:sld ','<p:sld '+extra+' ');
  assert.notEqual(source,original);
  parts[part]=Buffer.from(source);
  return Buffer.from(zipSync(parts,{level:1,mtime:new Date(2025,0,1)}));
}
function edit(){
  const bytes=save('derived.pptx',modified(declarations+' '+probe+' probe:empty=""'));
  const expected=new Map();
  for(const [key,engine] of [['A',a],['B',b]]){
    const session=engine.session('derived.pptx',bytes);
    try{
      const prior=session.ast(),page=prior.presentation.slides[0];
      assert.ok(prior.source.opaqueMarkup.some(m=>m.lexical===probe));
      assert.equal(session.apply({kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden}).changed,true);
      assert.ok(session.undo());assert.strictEqual(session.ast(),prior);assert.ok(session.redo());
      for(const archiveMode of ['full','incremental']){
        const output=key+'-'+archiveMode+'.pptx',disk=save(output,session.serialize({archiveMode}));
        const digest=sha(disk);
        if(key==='A')expected.set(archiveMode,digest);
        else assert.equal(digest,expected.get(archiveMode));
        const cold=engine.session(output,disk);
        try{
          const ast=cold.ast(),first=ast.presentation.slides[0];
          assert.equal(first.id,page.id);assert.equal(first.hidden,!page.hidden);
          assert.ok(ast.source.opaqueMarkup.some(m=>m.lexical===probe));
          const {entries}=engine.parse(disk);
          const original=engine.parse(bytes).entries;
          assert.deepEqual([...entries.keys()].sort(),[...original.keys()].sort());
          const changed=[...entries.keys()].filter(path=>Buffer.compare(entries.get(path),original.get(path))!==0);
          assert.deepEqual(changed,[part]);
          report.edited.push({output,digest,changed,opaque:lexical(null,ast.source.opaqueMarkup,entries)});
        }finally{cold.close()}
      }
    }finally{session.close()}
  }
}
async function inspect(engine,bytes,asyncRead,limits){
  let result;
  try{
    const options={limits,signal:new AbortController().signal};
    result=asyncRead?await engine.open(bytes,options):engine.parse(bytes,options);
  }catch(e){
    assert.ok(e.diagnostic);
    return {rejection:e.diagnostic};
  }
  const {ast,entries}=result;
  const opaque=ast.source.opaqueMarkup,slides=ast.presentation.slides;
  const repeated=parts=>{
    const groups=new Map();
    let n=0,bytes=0;
    for(const file of parts){
      const chunk=entries.get(file);
      if(!chunk)continue;
      const previous=groups.get(chunk.byteLength)??[];
      if(previous.some(x=>Buffer.compare(chunk,x)===0)){n++;bytes+=chunk.byteLength}
      else{previous.push(chunk);groups.set(chunk.byteLength,previous)}
    }
    return {n,bytes};
  };
  const parts=slides.map(s=>s.partPath);
  return {ast:hash(ast),slides:slides.length,opaque:opaque.length,attributes:opaque.filter(a=>a.kind==='unsupported-attribute').length,
    locations:lexical(null,opaque,entries),repeatedSlides:repeated(parts),
    repeatedRelationships:repeated(parts.map(p=>p.replace(/([^/]+)$/u,'_rels/$1.rels')))};
}
async function compare(name,bytes,limits,reject){
  const data=await inspect(a,bytes,false,limits);
  for(const [reader,asyncRead] of [[b,false],[a,true],[b,true]]){
    assert.deepEqual(await inspect(reader,bytes,asyncRead,limits),data,name);
  }
  assert.equal(Boolean(data.rejection),reject,name);
  report.files.push({name,sha256:sha(bytes),...data});
}
async function failures(){
  const original=fixture(regular);
  for(const [key,value] of Object.entries({maxRelationships:1,maxDepth:1,maxNumericCharacters:1,maxExpandedBytes:1024})){
    await compare(key,original,{[key]:value},true);
  }
  await compare('duplicate attribute',modified(declarations+' '+probe+' '+probe),undefined,true);
  await compare('unknown prefix',modified('undefined:foo="1"'),undefined,true);
  await compare('must understand',modified('xmlns:mc="'+mc+'" xmlns:probe="urn:probe-opaque" mc:MustUnderstand="probe"'),undefined,true);
  for(const engine of [a,b]){
    const controller=new AbortController();controller.abort();
    const options={signal:controller.signal};
    assert.throws(()=>engine.parse(original,options),e=>e===controller.signal.reason);
    await assert.rejects(engine.open(original,options),e=>e===controller.signal.reason);
  }
}
if(mode!=='corpus'){
  positions();
  await failures();
  edit();
}
if(mode!=='tests'){
  const names=readdirSync(root,{recursive:true}).filter(name=>name.endsWith('.pptx')).sort();
  assert.ok(names.includes(regular)&&names.includes(large));
  const expected=/^comparison-39-(?:agile|standard)-dispatch-vault\.pptx$|^regressions\/parser-source\/pptx-36-(?:dangling-slide-target|must-understand|truncated-package)\.pptx$/u;
  for(const [index,name] of names.entries()){
    while(loadavg()[0]>Number(process.env.MOKREW_PPTX_MAX_LOAD??Infinity))await wait(4000);
    await compare(name,fixture(name),undefined,expected.test(name));
    if((index+1)%25===0)console.log('Verified',index+1,'of',names.length);
  }
}
save('results.json',JSON.stringify(report,null,2)+'\n');
console.log({xml:report.xml.length,edited:report.edited.length,files:report.files.length,
  refused:report.files.filter(f=>f.rejection).length,attributes:report.files.reduce((s,f)=>s+(f.attributes??0),0)});
