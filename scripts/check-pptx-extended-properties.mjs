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
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const runtime='growth.document.pptx/dist/engine/pptxRuntime/';
const {createPptxDocumentSession}=await load(runtime+'session.js');
const {validatePptxSchema}=await load(runtime+'presentation/packageInspection.js');
const {readOoxmlArchive,writeOoxmlArchive,readArchiveText,writeArchiveText}=await load('document/dist/opc/opc/package.js');
const {parseOoxmlXml,serializeOoxmlXml,childOoxmlElements,getOoxmlAttribute}=await load('document/dist/opc/ooxml/xmlAst.js');
const fixtures=resolve(process.argv[2]??join(process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1','__echoink_document_fixtures__/pptx'));
const out=resolve(process.argv[3]??'dist/test-results/pptx-extended-properties');
const sha=data=>createHash('sha256').update(data).digest('hex');
const editions=process.env.MOKREW_OOXML_2026_SCHEMA_DIR ? ["ecma-2016","iso-2026"] : ["ecma-2016"];
const sources={P222:'pptx-strict-schema-language-reference.pptx',P223:'pptx-transitional-shared-property-owners.pptx'};

const kind = 'presentation.setExtendedProperty';
const part = 'docProps/app.xml', content = Buffer.from('opaque historical signature metadata').toString('base64');
const select = d => d.ast().presentation.package.properties.extended;
const fields = d => d.preview({ view:'pptx-agent-ast', selector:{ scope:'overview', detail:true, limit:100 } }).pptx.extendedProperties.items;
const command = (name,valueType,value) => ({kind,name,valueType,value});
const remove = name => ({kind,name,remove:true});
const variant = (type,text) => ({type:'variant',children:[{type,text}]});
const vector = (baseType,children) => ({type:'vector',baseType,children});
const build = serial => [
  ...['Template','Manager','Company','PresentationFormat','HyperlinkBase','Application','AppVersion']
    .map(name=>command(name,'lpwstr',name==='Company'? '007'+serial : name + ' & 测试 ' + serial)),
  ...['Pages','Words','Characters','Lines','Paragraphs','Slides','Notes','TotalTime','HiddenSlides','MMClips','CharactersWithSpaces','DocSecurity']
    .map((name,i)=>command(name,'i4',serial+i)),
  ...['ScaleCrop','LinksUpToDate','SharedDoc','HyperlinksChanged'].map(name=>command(name,'bool',serial===1)),
  command('HeadingPairs','vector',vector('variant',[variant('lpstr','主题 '+serial),variant('i4','2')])),
  command('TitlesOfParts','vector',vector('lpstr',[{type:'lpstr',text:'A '+serial},{type:'lpstr',text:'B '+serial}])),
  command('HLinks','vector',vector('variant',[variant('i4','1'),variant('i4','2'),variant('i4','3'),variant('i4','4'),
    variant('lpwstr','https://example.invalid/'+serial),variant('lpwstr','label '+serial)])),
];
const deck = (id, bytes) => createPptxDocumentSession(id+'.pptx',bytes);
mkdirSync(out,{recursive:true});
for (const [id,name] of Object.entries(sources)) {
  const original = readFileSync(join(fixtures,'regressions/xsd-shared-properties',name));
  const strict = id==='P222';
  const uri = strict ? 'http://purl.oclc.org/ooxml/officeDocument/extendedProperties'
    : 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
  const vt = uri.slice(0,uri.lastIndexOf('/')+1)+'docPropsVTypes';
  const seed = '<app:Properties xmlns:app="'+uri+'" xmlns:vt="'+vt+'"><app:DigSig><vt:blob>'+content+'</vt:blob></app:DigSig></app:Properties>';
  function replacement(xml) {
    const archive = readOoxmlArchive(original);
    writeArchiveText(archive,part,xml);
    return writeOoxmlArchive(archive);
  }
  const record = {id,name,source:sha(original),trace:[],probes:[]};
  function save(label,bytes) {
    const file=id+'-'+label+'.pptx';
    writeFileSync(join(out,file),bytes);
    return readFileSync(join(out,file));
  }
  async function edit(input,label,commands,expected=[part]) {
    const doc=deck(id,input);
    const batch={kind:'document.batch',commands};
    try {
      const before=doc.ast();
      assert.ok(doc.preflight(batch).changed);
      assert.equal(doc.ast(),before);
      const receipt=doc.apply(batch);
      assert.ok(receipt.changed);
      assert.deepEqual(receipt.changedParts,expected);
      const after=doc.ast(), values=select(doc);
      assert.ok(Object.isFrozen(values));
      assert.ok(doc.undo());
      assert.deepEqual(doc.ast().presentation,before.presentation);
      assert.ok(doc.redo());
      assert.equal(doc.ast(),after);
      assert.equal(doc.apply(batch).changed,false);
      const summary=fields(doc);
      assert.equal(summary.length,Object.keys(values).length);
      assert.ok(!JSON.stringify(summary).includes(content));
      assert.ok(!JSON.stringify(receipt).includes(content));
      let next;
      for (const archiveMode of ['full','incremental']) {
        const file=label+'-'+archiveMode;
        const checks=[];
        for (const edition of editions) {
          const report=await doc.validateSchema({purpose:'delivery',part,archiveMode,edition});
          assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
          assert.equal(report.checkedParts,1);
          checks.push({edition,schema:report.schemas[part],sha256:report.sha256});
        }
        const copy=save(file,doc.serialize({archiveMode}));
        assert.ok(checks.every(item=>item.sha256===sha(copy)));
        const cold=deck(id,copy);
        try {
          assert.deepEqual(select(cold),values);
          assert.deepEqual(fields(cold),summary);
          assert.deepEqual(cold.ast().presentation.package.properties.custom,after.presentation.package.properties.custom);
          const source=readOoxmlArchive(input),target=readOoxmlArchive(copy);
          const changed=[...new Set([...source.keys(),...target.keys()])].filter(p=>!source.has(p)||!target.has(p)||sha(source.get(p))!==sha(target.get(p))).sort();
          assert.deepEqual(changed,expected);
          record.trace.push({file,sha256:sha(copy),checks,changed,fields:summary.map(item=>item.name)});
        } finally { cold.close() }
        next=copy;
      }
      return next;
    } finally { doc.close() }
  }
  if (process.argv[4] === 'probes') {
    test('EP-001–005 '+id+' host and field constraints',async()=>{
      const probes=JSON.parse(readFileSync(join(out,id+'-plan.json')));
      const baseline=readOoxmlArchive(readFileSync(join(out,id+'-added-full.pptx')));
      const results=[];
      for (const {xml,...probe} of probes) {
        const entries=new Map(baseline);
        writeArchiveText(entries,part,xml);
        const passed=[],paths=[];
        for (const edition of editions) {
          const report=await validatePptxSchema(entries,{part,edition},undefined,baseline);
          assert.equal(report.invalidParts===0,probe.valid,probe.case+' '+JSON.stringify(report.issues.slice(0,1)));
          assert.equal(report.origins.inherited,0);
          assert.equal(report.origins.introduced,report.issueCount);
          passed.push(!report.invalidParts);
          paths.push(report.issues[0]?.xpath);
        }
        if (probe.case==='root-role' || probe.case==='Company-duplicate') {
          const session=deck(id,writeOoxmlArchive(entries));
          try {
            const before=session.ast();
            assert.throws(()=>session.apply(command('Company','lpwstr','test')),/冲突/u);
            assert.equal(session.ast(),before);
          } finally { session.close() }
        }
        results.push({probe,passed,paths});
      }
      writeFileSync(join(out,id+'-tested.json'),JSON.stringify(results)+'\n');
    });
    continue;
  }
  test('EP-001–005 '+id+' typed field edits and two archive modes',async()=>{
    const source=save('seed',replacement(seed));
    record.seed=sha(source);
    const added=await edit(source,'added',build(1));
    const updated=await edit(added,'updated',build(2));
    const slide=deck(id,updated);
    let adjacent;
    try {
      assert.deepEqual(select(slide).DigSig,{type:'blob'});
      assert.equal(select(slide).Company,'0072');
      const [page]=slide.ast().presentation.slides;
      const cmd={kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden};
      adjacent=await edit(updated,'adjacent',[cmd],[page.partPath]);
      for (const bad of [command('Company','i4',1),command('Slides','i4',2147483648),command('ScaleCrop','bool','0'),
        command('HeadingPairs','vector',vector('variant',[variant('lpstr','A')])),
        command('HLinks','vector',vector('lpstr',[{type:'lpstr',text:'A'}])),command('DigSig','blob',content),remove('Foreign')]) {
        const before=slide.ast();
        assert.throws(()=>slide.apply(bad));
        assert.equal(slide.ast(),before);
      }
    } finally {slide.close()}
    const removed=await edit(adjacent,'removed',[remove('DigSig'),remove('TitlesOfParts'),remove('HeadingPairs')]);
    await edit(removed,'empty',build(1).filter(c=>!['TitlesOfParts','HeadingPairs'].includes(c.name)).map(c=>remove(c.name)));
    const missing=readOoxmlArchive(original);
    missing.delete(part);
    for (const [file,attr] of [['_rels/.rels','Target'],['[Content_Types].xml','PartName']]) {
      const xml=parseOoxmlXml(readArchiveText(missing,file),file);
      const [root]=childOoxmlElements(xml);
      root.children=root.children.filter(item=>item.kind!=='element'||getOoxmlAttribute(item,'',attr)!=='/'+part);
      writeArchiveText(missing,file,serializeOoxmlXml(xml));
    }
    await edit(save('missing',writeOoxmlArchive(missing)),'created',build(1),['[Content_Types].xml','_rels/.rels',part]);
    writeFileSync(join(out,id+'.json'),JSON.stringify(record)+'\n');
  });
}

test('PC-190 typed custom XML metadata only changes the selected resource', async () => {
  const path='customXml/survey-profile.xml';
  const source=readFileSync(join(fixtures,'regressions/xsd-shared-properties',sources.P223));
  const doc=deck('P223',source);
  const entry=d=>d.ast().presentation.package.customXml.find(item=>item.partPath===path);
  const command={kind:'presentation.setCustomXmlMetadata',partPath:path,role:'characteristic',index:0,field:'relation',value:'eq'};
  try {
    const before=entry(doc);
    assert.ok(doc.preflight(command).changed);
    assert.deepEqual(doc.apply(command).changedParts,[path]);
    assert.equal(entry(doc).characteristics[0].relation,'eq');
    assert.ok(doc.undo());
    assert.equal(entry(doc),before);
    assert.ok(doc.redo());
    const data=doc.serialize();
    const cold=deck('P223',data);
    try {
      assert.deepEqual(entry(cold),entry(doc));
      assert.equal((await cold.validateSchema({part:path})).invalidParts,0);
    } finally {cold.close()}
  } finally {doc.close()}
});
