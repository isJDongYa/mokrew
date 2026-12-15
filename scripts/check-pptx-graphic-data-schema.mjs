// IS-10 and IS-11. The URI is an identifier, never a schema download URL.
// Build the probe in memory. Only an AST edit is allowed to produce a delivery.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1','__echoink_document_fixtures__/pptx'));
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-graphic-data');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readArchiveText, writeArchiveText, readOoxmlArchive, writeOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml, serializeOoxmlXml,
  ooxmlName, setOoxmlAttribute } = await load('document/dist/opc/ooxml/xmlAst.js');
const sha = data => createHash('sha256').update(data).digest('hex');
const att = (node,key) => getOoxmlAttribute(node,'',key);
const root = doc => childOoxmlElements(doc)[0];
const part = 'ppt/slides/slide1.xml';
const legacy = 'http://schemas.openxmlformats.org/drawingml/2006/compatibility';
const external = 'urn:mokrew:offline-drawing-probe';
const old = 'ecma-2016', modern = 'iso-2026';
mkdirSync(output,{recursive:true});
assert.ok(process.env.MOKREW_OOXML_2026_SCHEMA_DIR);
const node = text => root(parseOoxmlXml(text,'witness.xml'));

for (const [source,family] of [['P225','strict'],['P227','transitional']]) {
  const strict = family==='strict';
  const name = 'regressions/xsd-specialized-owners/pptx-v004-'+family+'-specialized-drawing-owners.pptx';
  const file = join(fixtures,name);
  const original = readFileSync(file);
  const drawing = strict ? 'http://purl.oclc.org/ooxml/drawingml/main' : 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const diagram = drawing.replace(/main$/u,'diagram');
  const payload = element => findOoxmlElements(element,drawing,'graphicData')[0];
  const probe = (key,namespace,content,ecma,iso,status,write = true) => {
    test(source+' '+key,async ()=>{
      const label = source+'-'+key;
      const archive = readOoxmlArchive(original);
      const document = parseOoxmlXml(readArchiveText(archive,part),part);
      const p = root(document).name.namespaceUri;
      const frame = findOoxmlElements(document,p,'graphicFrame')[0];
      const id = att(findOoxmlElements(frame,p,'cNvPr')[0],'id');
      const target = payload(frame);
      setOoxmlAttribute(target,ooxmlName('','uri',''),namespace);
      target.children = [node(content)];
      const preserved = serializeOoxmlXml(target);
      writeArchiveText(archive,part,serializeOoxmlXml(document));
      const input = writeOoxmlArchive(archive);
      const path = join(output,label+'.pptx');
      writeFileSync(path,input);
      const session = createPptxDocumentSession(path,readFileSync(path));
      const record = {source,name,sourceSha256:sha(original),label,part,id,namespace,input:sha(input),reports:[],writes:[]};
      const check = async (doc,purpose,archiveMode) => {
        for (const [edition,valid] of [[old,ecma],[modern,iso]]) {
          const report = await doc.validateSchema({edition,part,purpose,archiveMode});
          assert.equal(report.checkedParts,1);
          const info = report.graphicData;
          assert.equal(info.policy,edition===old?'strict':'lax');
          const sample = info.samples.find(item=>item.uri===namespace && item.name===target.children[0].name.localName);
          assert.ok(sample,JSON.stringify(info));
          assert.equal(sample.namespace,namespace);
          assert.ok(sample.xpath.includes('graphicData'));
          assert.equal(sample.part,part);
          if (edition===modern) assert.equal(sample.status,status);
          assert.equal(report.invalidParts,valid?0:1,JSON.stringify(report.issues));
          if (!valid) {
            assert.ok(report.issues.some(x=>x.part===part && x.xpath?.includes('graphicData')),JSON.stringify(report.issues));
            assert.equal(report.origins.introduced,0);
          } else assert.equal(report.verdict,status==='skipped' && edition===modern?'graphic-payloads-skipped':'checked-xml-valid');
          record.reports.push({edition,purpose,archiveMode,valid,sample,issues:report.issues,skipped:info.skipped});
        }
      };
      try {
        await check(session,'source');
        if (write) {
          const before = session.ast().presentation;
          const slideId = before.slides[0].id;
          const command = {kind:'presentation.setShapeName',slideId,shapeId:id,name:label};
          assert.equal(session.apply(command).changed,true);
          const staged = session.ast().presentation;
          assert.ok(session.undo()); assert.deepEqual(session.ast().presentation,before);
          assert.ok(session.redo()); assert.deepEqual(session.ast().presentation,staged);
          assert.equal(session.state().legacyFallbackCount,0);
          for (const archiveMode of ['incremental','full']) {
            await check(session,'delivery',archiveMode);
            const file = label+'-'+archiveMode+'.pptx', saved = join(output,file);
            writeFileSync(saved,session.serialize({archiveMode}));
            const bytes = readFileSync(saved);
            const xml = parseOoxmlXml(readArchiveText(readOoxmlArchive(bytes),part),part);
            assert.equal(serializeOoxmlXml(payload(xml)),preserved);
            const cold = createPptxDocumentSession(saved,bytes);
            try {
              assert.equal(cold.ast().presentation.slides[0].elements.find(s=>s.id===id).name,label);
              await check(cold,'source',archiveMode);
            } finally {cold.close()}
            record.writes.push({file,sha256:sha(bytes),command});
          }
        }
      } finally {session.close()}
      writeFileSync(join(output,label+'.json'),JSON.stringify(record)+'\n');
    });
  };
  probe('foreign',external,'<x:secret xmlns:x="'+external+'" preserve="案卷"><x:inner/></x:secret>',false,true,'skipped');
  probe('foreign-in-known-namespace',drawing,'<a:noSuchDrawing xmlns:a="'+drawing+'"/>',false,true,'skipped');
  probe('known',drawing,'<a:themeOverride xmlns:a="'+drawing+'"/>',true,true,'host-schema');
  probe('known-invalid',drawing,'<a:themeOverride xmlns:a="'+drawing+'" invalid="1"/>',false,false,'host-schema',false);
  probe('theme-manager',drawing,'<a:themeManager xmlns:a="'+drawing+'"/>',true,true,'skipped');
  probe('theme-manager-invalid',drawing,'<a:themeManager xmlns:a="'+drawing+'" invalid="1"/>',false,true,'skipped',false);
  for (const tag of ['colorsDefHdr','layoutDefHdr','styleDefHdr']) {
    const header = '<d:'+tag+' xmlns:d="'+diagram+'" uniqueId="urn:local-test"><d:title val="读写"/><d:desc val="标题"/></d:'+tag+'>';
    const list = '<d:'+tag+'Lst xmlns:d="'+diagram+'">'+header+'</d:'+tag+'Lst>';
    probe(tag,diagram,header,true,true,'skipped');
    probe(tag+'-missing',diagram,header.replace(' uniqueId="urn:local-test"',''),false,true,'skipped',false);
    probe(tag+'Lst',diagram,list,true,true,'skipped');
    probe(tag+'Lst-invalid',diagram,list.replaceAll('d:'+tag+' ', 'd:wrong ').replaceAll('</d:'+tag+'>','</d:wrong>'),false,true,'skipped',false);
  }
  for (const [id,attrs] of [['absent',''],['set',' spid="shp-12"']]) {
    probe('compat-'+id,legacy,'<u:legacyDrawing xmlns:u="'+legacy+'"'+attrs+'/>',false,true,strict?'skipped':'payload-schema');
  }
  probe('compat-invalid',legacy,'<u:legacyDrawing xmlns:u="'+legacy+'" unexpected="1"/>',false,strict,strict?'skipped':'payload-schema',false);
}

// The 2016 Strict type was orphaned, so there is no legal Strict element
// to emit. Verify the T host and an attempted Strict placement separately.
for (const [source,name] of [['P037','comparison-71-native-transitional-edit-reopened.pptx'],['P084','pptx-37-strict-channel-survey.pptx']]) {
  test(source+' htmlPubPr',async ()=>{
    const part = 'ppt/presProps.xml', original = readFileSync(join(fixtures,name));
    const strict = source==='P084', label=source+'-html';
    const archive = readOoxmlArchive(original);
    const xml = parseOoxmlXml(readArchiveText(archive,part),part);
    const base = root(xml);
    const html = doc => childOoxmlElements(root(doc),base.name.namespaceUri,'htmlPubPr')[0];
    if (strict) {
      base.children.unshift(node('<p:htmlPubPr xmlns:p="'+base.name.namespaceUri+'" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships" r:id="rIdLegacyWeb"><p:sldAll/></p:htmlPubPr>'));
      writeArchiveText(archive,part,serializeOoxmlXml(xml));
    }
    const input = writeOoxmlArchive(archive);
    const path = join(output,label+'.pptx');
    writeFileSync(path,input);
    const doc = createPptxDocumentSession(path,readFileSync(path));
    const record = {source,name,sourceSha256:sha(original),label,part,input:sha(input),reports:[],writes:[]};
    const check = async (session,archiveMode)=>{
      for (const edition of [old,modern]) {
        const report = await session.validateSchema({purpose:'source',part,edition});
        assert.equal(report.checkedParts,1);
        assert.equal(report.invalidParts,strict?1:0,JSON.stringify(report.issues));
        if (strict) assert.ok(report.issues.some(x=>x.xpath?.includes('htmlPubPr')));
        record.reports.push({edition,archiveMode,valid:!strict,issues:report.issues});
      }
    };
    try {
      await check(doc);
      if (!strict) {
        const before = doc.ast().presentation;
        const command = {kind:'presentation.setShowProperties',mode:'kiosk',restartMilliseconds:12000};
        assert.equal(doc.apply(command).changed,true);
        const staged = doc.ast().presentation;
        assert.ok(doc.undo()); assert.deepEqual(doc.ast().presentation,before);
        assert.ok(doc.redo()); assert.deepEqual(doc.ast().presentation,staged);
        for (const archiveMode of ['incremental','full']) {
          const file = label+'-'+archiveMode+'.pptx', saved = join(output,file);
          writeFileSync(saved,doc.serialize({archiveMode}));
          const bytes = readFileSync(saved);
          const result = readOoxmlArchive(bytes);
          assert.deepEqual(html(parseOoxmlXml(readArchiveText(result,part),part)),html(xml));
          const relationships = 'ppt/_rels/presProps.xml.rels';
          assert.ok(result.has(relationships));
          assert.deepEqual(result.get(relationships),archive.get(relationships));
          const cold = createPptxDocumentSession(saved,bytes);
          try {
            assert.equal(cold.ast().presentation.showProperties.mode,'kiosk');
            await check(cold,archiveMode);
          } finally {cold.close()}
          record.writes.push({file,sha256:sha(bytes),command});
        }
      }
    } finally {doc.close()}
    writeFileSync(join(output,label+'.json'),JSON.stringify(record)+'\n');
  });
}
