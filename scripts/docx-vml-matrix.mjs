// Run only against an existing built tree. Supply the test1 directory,
// a worktree-local output folder and the verified ISO archive directory.
import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {spawnSync} from 'node:child_process';
import {unzipSync,strFromU8,zipSync,strToU8} from 'fflate';
import {createDocxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import {compileDocxArchive} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import {parseDocxDocumentAst} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/parser/document.js';
import {editDocxSubtree} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/ast/xmlPart.js';
import {readOoxmlArchive} from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';
import {parseOoxmlXml} from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js';
import {validateEmbeddedXmlSchema} from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/schemaValidation.js';
import {validateWordSchema} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/wordSchemaValidation.js';
import {validateDocxEdition} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/wordSchemaEdition.js';
import {main,readSource,sha} from './docx-edition-inputs.mjs';
import {loadIsoCatalog} from './check-docx-iso-catalog.mjs';
import {makePackage} from './docx-wml-roots.mjs';
import {vmlCases,schemas,scope} from './docx-vml-cases.mjs';

const [input,output,archive,suite,flag]=process.argv.slice(2);
const iso=flag==='iso',root=resolve(input),out=resolve(output,suite);
mkdirSync(out,{recursive:true});
const source=readSource(root);
const pair=iso?await loadIsoCatalog(out,resolve(archive)):null;
const validator=pair?.validateOoxmlSchema??validateWordSchema;
const catalog=schemas(iso?archive:'dist/tree/node_modules/@mokrew/document/assets/ooxml-schemas');
const {rows,metadata}=vmlCases(catalog.Transitional.schemas);
const base=makePackage(source,'transitional','document','<w:body><w:p/><w:p><w:r><w:pict>'+
  '<v:rect id="focus" style="width:42pt;height:24pt"/></w:pict></w:r></w:p></w:body>','correct',scope);
const contents=unzipSync(base.bytes);
const rel='word/_rels/document.xml.rels',pkgNs='http://schemas.openxmlformats.org/package/2006/relationships';
const image=unzipSync(readFileSync(join(root,'__echoink_document_fixtures__','docx','docx-82-vml-anchor-survey.docx')))['word/media/historical-sluice.png'];
contents['word/media/picture.png']=image;
contents['[Content_Types].xml']=strToU8(strFromU8(contents['[Content_Types].xml']).replace('</Types>',
  '<Override PartName="/word/media/picture.png" ContentType="image/png"/></Types>'));
contents[rel]=strToU8('<Relationships xmlns="'+pkgNs+'"><Relationship Id="mixed" Type="urn:example/other" Target="other.xml"/><Relationship Id="photo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/picture.png"/><Relationship Id="target" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/archive" TargetMode="External"/></Relationships>');
contents['word/other.xml']=strToU8('<sample/>');
const template=Buffer.from(zipSync(contents,{level:1,mtime:new Date(2001,0,1)}));
const witness=(tree,index=0)=>tree.children[0].children[0].children[index];
const controls=new Map();
for(const row of rows){
  if(!row.valid||!row.application||row.fragment.includes('o:relid="mixed"'))continue;
  const key=row.id+' '+row.tag;
  const list=controls.get(key)??[];
  list.push(row.fragment);
  controls.set(key,list);
}
const paired=(first,third)=>strToU8(strFromU8(base.xml).replace('<w:p/>',()=>first).replace('</w:body>',()=>third+'</w:body>'));
const seeds=new Map();
function seedFor(reference){
  const key=reference;
  if(!seeds.has(key)){
    const bytes=zipSync({...contents,[main]:paired(reference,reference)},{level:1,mtime:new Date(2001,0,1)});
    const entries=readOoxmlArchive(bytes),original=parseDocxDocumentAst(entries,'template.docx');
    const originalPart=original.xmlParts.find(p=>p.path===main);
    seeds.set(key,{entries,original,originalPart});
  }
  return seeds.get(key);
}
const report={suite,build:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),source:sha(source),
  strict:catalog.Strict.sha,transitional:catalog.Transitional.sha,template:sha(template),image:sha(image),
  schema:Object.fromEntries(Object.entries(catalog.Transitional.schemas).map(([p,v])=>[p,sha(v)])),rows:[],mismatches:[]};
const ignored=new Set(['http://schemas.microsoft.com/office/word/2010/wordml','http://www.w3.org/2000/xmlns/',
  'https://echo.ink/ns/word-identifiers/2026']);
const canon=n=>n.kind==='text'?n.value:[n.name.namespaceUri,n.name.localName,
  n.attributes.filter(a=>!ignored.has(a.name.namespaceUri)).map(a=>[a.name.namespaceUri,a.name.localName,a.value]).sort(),
  n.children.filter(c=>c.kind==='text'||c.kind==='element').map(canon)];
const signature=(t,index=0)=>sha(JSON.stringify(canon(witness(t,index))));
const part={path:main,contentType:'application/xml'};
const parse=bytes=>parseOoxmlXml(strFromU8(bytes),main);
const inspect=(r,bytes)=>{
  const result=validator(new Map([[main,bytes]]),[part],'transitional');
  assert.equal(result.checkedParts,1);
  assert.equal(result.invalidParts,r.valid?0:1,r.label+' '+JSON.stringify(result.issues.slice(0,1)));
  if(!r.valid)assert.ok(result.issues.some(i=>i.part===main&&i.xpath));
  return result.issues.map(i=>[i.xpath,i.detail]);
};
const check=(r,bytes,ast,digest,control,after)=>{
  const tree=ast.xmlParts.find(p=>p.path===main).tree;
  assert.equal(signature(tree),digest);
  assert.equal(signature(tree,2),control);
  const word=ast.word;
  const marker=word.blocks.find(b=>b.drawingId==='focus')??
    word.blocks.flatMap(b=>b.runs??[]).map(run=>run.image).find(x=>x?.drawingId==='focus');
  assert.equal(marker?.width,after?96:42);
  const errors=(word.partDiagnostics??[]).filter(x=>x.code.startsWith('vml-image-')&&x.id==='mixed');
  if(r.id.startsWith('VO-')&&Number(r.id.slice(3))<=53){
    const expected=r.fragment.includes('o:relid="mixed"');
    assert.equal(errors.length,expected?1:0,'mixed ID treated as wrong attribute');
    if(expected)assert.equal(errors[0].code,'vml-image-relationship-type');
  }
  const result=validateDocxEdition(new Map([[main,bytes]]),[part],'transitional',ast.xmlParts);
  assert.equal(result.invalidParts,r.application?0:1,r.label+' DOCX '+JSON.stringify(result.issues.slice(0,1)));
  return {diagnostics:errors,issues:result.issues.map(i=>[i.category,i.xpath])};
};
function exercise(r){
  const options=controls.get(r.id+' '+r.tag);
  assert.ok(options?.length,r.id+' '+r.tag);
  const reference=options.find(o=>o!==r.fragment);
  assert.ok(reference,'no distinct second occurrence '+r.id+' '+r.label);
  const xml=paired(r.fragment,reference);
  const issues=inspect(r,xml);
  const inputTree=parse(xml),digest=signature(inputTree);
  const control=signature(inputTree,2);
  const result={id:r.id,label:r.label,host:r.tag,xml:sha(xml),witness:digest,control,valid:r.valid,issues};
  if(iso)return result;

  // Replace only the first run's drawing. A separate instance of this
  // declaration lives in paragraph three and must not change.
  const {entries,original,originalPart}=seedFor(reference);
  result.action='replace';
  result.original=signature(originalPart.tree);
  assert.equal(result.original,control);
  assert.notEqual(result.original,digest);
  assert.equal(signature(originalPart.tree,2),control);
  const replacement=editDocxSubtree(originalPart,[0,0,0,0],run=>{
    run.children=witness(inputTree).children[0].children;
  });
  assert.equal(signature(originalPart.tree),result.original);
  assert.equal(signature(replacement.tree,2),control);
  const edited=parseDocxDocumentAst(entries,'test.docx',[replacement],original.sourceMissingTargets,[],original.sourceReferenceProblems);
  const blob=compileDocxArchive(edited,entries,'incremental');
  const prepared=unzipSync(blob)[main];
  assert.equal(signature(parse(prepared)),digest);
  result.package=sha(blob);
  const s=open('test.docx',blob);
  try{
    assert.ok(s.serialize().equals(blob));
    const before=s.ast();
    result.app=check(r,prepared,before,digest,control,false);
    const changed=s.apply({kind:'word.updateDrawing',drawingId:'focus',width:96});
    assert.ok(changed.changed);
    const after=s.ast();
    assert.ok(s.undo());assert.strictEqual(s.ast(),before);
    assert.ok(s.redo());assert.strictEqual(s.ast(),after);
    result.outputs=[];
    for(const mode of ['incremental','full']){
      const path=join(out,mode+'.docx');
      writeFileSync(path,compileDocxArchive(after,readOoxmlArchive(blob),mode));
      const saved=readFileSync(path),cold=open('cold.docx',saved);
      try{
        const data=unzipSync(saved);
        assert.equal(sha(data['word/media/picture.png']),sha(image));
        assert.equal(sha(data['word/other.xml']),sha(contents['word/other.xml']));
        assert.equal(strFromU8(data[rel]),strFromU8(contents[rel]));
        assert.notEqual(sha(data[main]),sha(prepared));
        assert.equal(signature(parse(data[main])),digest);
        assert.deepEqual(check(r,data[main],cold.ast(),digest,control,true),result.app);
        result.outputs.push(sha(saved));
      }finally{cold.close()}
    }
  }finally{s.close()}
  return result;
}
const accept=id=>suite==='vm'?id.startsWith('VM-'):suite==='vo'?id.startsWith('VO-'):false;
report.declarations=metadata.filter(o=>accept(o.id));
for(const r of rows.filter(o=>accept(o.id))){
  try{report.rows.push(exercise(r))}
  catch(e){report.mismatches.push([r.id,r.tag,r.label,e.message.slice(0,420),e.stack?.split('\n').find(s=>s.includes('docx-vml-matrix.mjs'))])}
}
// o:wrapcoords is declared globally but has no ref in a concrete
// VML host. Check the real attribute in a test-only schema import and
// keep that result separate from the authored v:shape round trips.
if(suite==='vo'){
  const office='urn:schemas-microsoft-com:office:office';
  const wrapper='<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:o="'+office+'">'+
    '<xs:import namespace="'+office+'" schemaLocation="mokrew-schema:///transitional/vml-officeDrawing.xsd"/>'+
    '<xs:element name="test"><xs:complexType><xs:attribute ref="o:wrapcoords"/></xs:complexType></xs:element></xs:schema>';
  report.globalAttribute=[];
  for(const key of ['', 'o:wrapcoords=""','o:wrapcoords="mixed"','o:wrapcoords="0,0 3,4"','wrapcoords="0,0"','o:wrap="0,0"']){
    const specimen='<test xmlns:o="'+office+'" '+key+'/>';
    const ok=!key||key.startsWith('o:wrapcoords=');
    if(ok)validateEmbeddedXmlSchema(wrapper,specimen);
    else assert.throws(()=>validateEmbeddedXmlSchema(wrapper,specimen),/not allowed/u);
    report.globalAttribute.push({id:'VO-007',attribute:key,ok});
  }
}
assert.equal(sha(readSource(root)),report.source);
writeFileSync(join(out,iso?'iso.json':'ecma.json'),JSON.stringify(report)+'\n');
console.log(suite,iso?'ISO':'ECMA',report.rows.length,'cases',report.mismatches.length,'mismatches');
assert.ok(report.rows.length);
assert.equal(report.mismatches.length,0,JSON.stringify(report.mismatches.slice(0,2)));
if(!iso){
  const child=spawnSync(process.execPath,[process.argv[1],input,output,archive,suite,'iso'],{stdio:'inherit'});
  assert.equal(child.status,0);
  const next=JSON.parse(readFileSync(join(out,'iso.json')));
  assert.deepEqual(report.schema,next.schema);
  assert.deepEqual(report.rows.map(r=>[r.id,r.xml,r.witness]),next.rows.map(r=>[r.id,r.xml,r.witness]));
}
