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
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { decks, session } from './pptx-checks/support/deck.mjs';
import { archiveModes as modes, editions } from './pptx-checks/support/native-edits.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass the directory containing standard-format-delivery.json and standard-independent.py');
const support=resolve(process.argv[2]);
const receipt=readFileSync(join(support,'standard-format-delivery.json'));
const history=JSON.parse(receipt);
const { read:file, build, output }=decks('format-delivery');
const { createPptxDocumentSession:open }=await session();
const runtime='growth.document.pptx/dist/engine/pptxRuntime/';
const { projectPptxDeliveryFormat } = await installed(runtime + 'ast/deliveryFormat.js');
const { validatePptxSchema } = await installed(runtime + 'presentation/packageInspection.js');
const { create } = await installed('growth.document.pptx/dist/format.js');
const { OOXML_NAMESPACE: ns } = await installed('document/dist/opc/ooxml/namespaces.js');
const { readOoxmlArchive, writeOoxmlArchive, writeOoxmlArchiveReusingParts, readArchiveText, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const first = doc => doc.ast().presentation.slides[0];
const path = 'ppt/slides/slide1.xml';
const all = { tree:build, historicalReceipt:sha(receipt), historicalTree:history.previous, cases:[] };
const selector = { scope: 'delivery', issueKind: 'package-format' };
const preview = (doc, options = {}) => doc.preview({ view:'pptx-agent-ast', selector: { ...selector, ...options } }).pptx;

function source(name) {
  if (name === 'bookmark') return file('pptx-55-audio-video-captions.pptx');
  const parts = readOoxmlArchive(file('pptx-01-operations-briefing.pptx'));
  const xml = readArchiveText(parts,path);
  const attrs = 'xmlns:ux="urn:future" xmlns:mc="' + ns.markupCompatibility + '" mc:Ignorable="ux" mc:ProcessContent="ux:flag"';
  const content = '<ux:flag><p:transition advTm="1700"><p:wipe dir="d"/></p:transition></ux:flag>';
  writeArchiveText(parts, path, xml.replace('<p:sld ', '<p:sld ' + attrs + ' ').replace('</p:cSld>', '</p:cSld>' + content));
  return writeOoxmlArchive(parts);
}
function apply(doc, name) {
  const slideId = first(doc).id;
  if (name === 'bookmark') {
    doc.apply({ kind:'presentation.setMediaBookmarks',slideId,shapeId:'90',bookmarks:[{name:'Start',timeMs:800}] });
    return { kind:'presentation.addAnimation', slideId,shapeId:'2',preset:'fade',delayMs:120,trigger:'mediaBookmark',mediaShapeId:'90',bookmarkName:'Start' };
  }
  return { kind:'presentation.setSlideTransition',slideId, transition:{ type:'fade',speed:'slow',advanceOnClick:false,advanceAfterMs:3200 } };
}
function write(name, bytes) {
  writeFileSync(join(output, name + '.pptx'), bytes);
  const saved = readFileSync(join(output, name + '.pptx'));
  assert.equal(sha(saved), sha(bytes));
  return saved;
}
async function check(doc, expected, edition, archiveMode, part) {
  const report = await doc.validateSchema({ purpose: 'delivery', archiveMode, edition, part });
  const { summary, diagnostics } = report.delivery;
  assert.deepEqual(summary.origins, expected);
  assert.equal(summary.sha256, sha(doc.serialize({ archiveMode })));
  assert.equal(summary.edition, edition);
  assert.equal(summary.scope, part ?? 'package');
  assert.equal(summary.revision, report.revision);
  assert.equal(summary.outputSnapshot, report.outputSnapshot);
  assert.equal(summary.verdict, expected.inherited + expected.introduced ? 'invalid' : 'checked-xml-valid');
  assert.ok(Object.isFrozen(report.delivery));
  return { summary, diagnostics };
}
const origins = (inherited, introduced) => ({ inherited, introduced, unclassified: 0 });
function assertIssue(issue, name, origin, operation, page) {
  assert.equal(issue.origin, origin);
  assert.equal(issue.operation, operation);
  assert.equal(issue.page, page);
  assert.ok(issue.slideId);
  assert.ok(!('detail' in issue));
  assert.match(issue.diagnosticId, /^[a-f\d]{64}$/u);
  assert.match(issue.target.xpath, name === 'bookmark' ? /\/p14:bmkTgt$/u : /\/p:transition\[2\]$/u);
}

// Derive negative controls from the live writer's outputs. These are generated
// fixtures. The archived receipt is compared separately, without restoring an
// obsolete writer or attributing a diagnostic to a live successful save.
const { childOoxmlElements, findOoxmlElements, parseOoxmlXml, serializeOoxmlXml } =
  await installed('document/dist/opc/ooxml/xmlAst.js');
function negative(name, before, repaired, mode) {
  const parts=readOoxmlArchive(repaired);
  const page = source => parseOoxmlXml(readArchiveText(source,path),path);
  const doc=page(parts);
  const [root]=childOoxmlElements(doc);
  const pml=root.name.namespaceUri;
  const single=list=>{ assert.equal(list.length,1); return list[0]; };
  if(name==='duplicate'){
    const wrapper=single(childOoxmlElements(root,'urn:future','flag'));
    const transition=single(childOoxmlElements(wrapper,pml,'transition'));
    const original=single(findOoxmlElements(page(readOoxmlArchive(before)),'urn:future','flag'));
    root.children.splice(root.children.indexOf(wrapper),1,original,transition);
  } else {
    const carrier=single(childOoxmlElements(root,ns.markupCompatibility,'AlternateContent'));
    const choice=single(childOoxmlElements(carrier,ns.markupCompatibility,'Choice'));
    const timing=single(childOoxmlElements(choice,pml,'timing'));
    single(findOoxmlElements(timing,ns.powerpoint2010,'bmkTgt'));
    root.children.splice(root.children.indexOf(carrier),1,timing);
  }
  writeArchiveText(parts,path,serializeOoxmlXml(doc));
  return mode==='full' ? writeOoxmlArchive(parts) : writeOoxmlArchiveReusingParts(parts,before,{packIri:true}).bytes;
}

function compareIssue(actual,prior) {
  for (const key of ['code','severity','reason','target','origin','operation','page','slideId','diagnosticId'])
    assert.deepEqual(actual[key],prior[key],key);
}

for (const name of ['duplicate', 'bookmark']) test('NT-08 control and current ' + name, async () => {
  const reference=history.cases.find(row=>row.name===name);
  const before = write(name + '-original', source(name));
  const baseline = readOoxmlArchive(before);
  const doc = open(name + '.pptx', before);
  const record = { name, source: sha(before), controls: [], repaired: [], imported: [] };
  try {
    const original = await check(doc, origins(0,0), editions[0], modes[0], path);
    assert.equal(original.summary.sha256, record.source);
    assert.equal(record.source,reference.source);
    const command = apply(doc, name);
    assert.deepEqual(command,reference.command);
    record.command = command;
    const clean = write(name + '-before', doc.serialize());
    record.preEdit = sha(clean);
    assert.equal(record.preEdit,reference.preEdit);
    for (const edition of editions) {
      const baselineReport = await validatePptxSchema(clean, { part:path, edition }, undefined, baseline);
      assert.deepEqual(baselineReport.origins,origins(0,0));
      await check(doc, origins(0,0), edition, modes[0], path);
    }
    const current = doc.apply(command);
    assert.ok(current.changed);
    const edited = first(doc);
    assert.ok(doc.undo());
    assert.notDeepEqual(first(doc), edited);
    assert.ok(doc.redo());
    assert.deepEqual(first(doc), edited);
    for (const archiveMode of modes) {
      const repaired = write(name + '-fixed-' + archiveMode, doc.serialize({ archiveMode }));
      const control = write(name + '-control-' + archiveMode, negative(name,before,repaired,archiveMode));
      const reopened = open('reopened.pptx', repaired);
      const imported = open('import.pptx', file('pptx-01-operations-briefing.pptx'));
      try {
        if (name === 'bookmark') assert.equal(first(reopened).animations.at(-1).trigger,'mediaBookmark');
        else assert.equal(first(reopened).transition.type,'fade');
        const transfer = { kind:'presentation.importSlides', slideNumbers:[1], position:1, theme:'source',
          dataBase64: Buffer.from(control).toString('base64') };
        const inserted = imported.apply(transfer);
        assert.ok(inserted.changed);
        const added = imported.ast().presentation.slides[1];
        assert.ok(inserted.changedParts.includes(added.partPath));
        assert.ok(imported.undo());
        assert.deepEqual((await check(imported, origins(0,0), editions[0], archiveMode)).diagnostics, []);
        assert.ok(imported.redo());
        const copy = write(name + '-imported-' + archiveMode, imported.serialize({ archiveMode }));
        const reopenedBroken = open('imported.pptx', copy);
        try {
          for (const edition of editions) {
            const validation = await validatePptxSchema(control,{ part:path, edition },undefined,baseline);
            assert.deepEqual(validation.origins,origins(0,1));
            const projection = projectPptxDeliveryFormat(validation, doc.ast().presentation.slides,
              [{kind:command.kind, ordinal:1, transactionId:current.transactionId, revision:current.revision, changedParts:current.changedParts}],
              {revision:current.revision, outputSnapshot:doc.state().id + '@' + current.revision, sourceHash:record.source, sha256:sha(control), archiveMode});
            assertIssue(projection.diagnostics[0], name,'introduced',command.kind,1);
            const match = row => row.summary.archiveMode===archiveMode && row.summary.edition===edition;
            const historical=reference.legacy.find(match);
            compareIssue(projection.diagnostics[0],historical.diagnostics[0]);
            const matchedBytes=sha(control)===historical.summary.sha256;
            if(name==='bookmark') assert.ok(matchedBytes);
            record.controls.push({...projection, historicalSha256:historical.summary.sha256,matchedBytes});
            const fixed = await check(doc,origins(0,0),edition,archiveMode,path);
            assert.equal(fixed.summary.sha256,sha(repaired));
            assert.equal((await reopened.validateSchema({part:path,edition})).invalidParts,0);
            assert.equal(fixed.summary.sha256,reference.repaired.find(match).summary.sha256);
            record.repaired.push(fixed);
            const currentReport = await check(imported, origins(0,1), edition, archiveMode, added.partPath);
            const issue = currentReport.diagnostics[0];
            assertIssue(issue, name, 'introduced', transfer.kind, 2);
            assert.equal(issue.target.part,added.partPath);
            assert.equal(issue.operations.items[0].transactionId,inserted.transactionId);
            assert.equal(issue.operations.items[0].revision,inserted.revision);
            assert.equal(issue.target.xpath,projection.diagnostics[0].target.xpath);
            const cold = await check(reopenedBroken, origins(1,0), edition, archiveMode,added.partPath);
            assertIssue(cold.diagnostics[0],name,'inherited','opened-package',2);
            assert.equal(issue.diagnosticId,cold.diagnostics[0].diagnosticId);
            const originalImport=reference.imported.find(item=>match(item.currentReport));
            compareIssue(issue,originalImport.currentReport.diagnostics[0]);
            compareIssue(cold.diagnostics[0],originalImport.cold.diagnostics[0]);
            const importedHash=originalImport.currentReport.summary.sha256;
            const sameImport=currentReport.summary.sha256===importedHash;
            if (matchedBytes) assert.ok(sameImport);
            record.imported.push({ currentReport,cold, historicalSha256:importedHash,matchedBytes:sameImport });
          }
        } finally { reopenedBroken.close() }
        const scoped = preview(imported,{page:2});
        assert.equal(scoped.status,'blocked');
        assert.ok(scoped.unchecked.includes('package-schema'));
        assert.deepEqual(scoped.issues.items,record.imported.at(-1).currentReport.diagnostics);
        assert.equal(preview(imported,{page:1}).issues.total,0);
        imported.apply({kind:'presentation.setSlideHidden',slideId:added.id,hidden:!added.hidden});
        const multiple = await check(imported, origins(0,1), editions[0],archiveMode,added.partPath);
        assert.equal(multiple.diagnostics[0].operation,'multiple-edits');
        assert.deepEqual(multiple.diagnostics[0].operations.items.map(item=>item.kind),[transfer.kind,'presentation.setSlideHidden']);
        assert.ok(imported.undo());
        assert.ok(imported.undo());
        assert.equal(preview(imported,{page:1}).format.verdict,'not-validated');
        const savedBranch = imported.apply({kind:'presentation.setSlideHidden',slideId:first(imported).id,hidden:true});
        assert.ok(savedBranch.changed);
        assert.equal(imported.redo(),false);
        await check(imported,origins(0,0),editions[0],archiveMode);
      } finally { reopened.close(); imported.close() }
    }
    all.cases.push(record);
  } finally { doc.close() }
});

test('NT-08 document engine delivery, inherited invalid URI, paging and stale reads', async () => {
  const native = create();
  const bytes = file('pptx-36-dispatch-package.pptx');
  const id = 'native-report';
  const verify = () => native.project(id,{view:'presentation-schema-validation',purpose:'delivery'});
  const req = (query = {}) => native.project(id,{view:'pptx-agent-ast',selector:{...selector,...query}});
  await native.open({id, name:'package.pptx',bytes,history:[],cursor:0,cleanCursor:0});
  try {
    assert.equal((await req({page:1})).pptx.format.verdict,'not-validated');
    await verify();
    const first = await req({page:1});
    const [issue] = first.pptx.issues.items;
    assert.equal(first.pptx.status,'blocked');
    assert.equal(issue.origin,'inherited');
    assert.equal(issue.operation,'opened-package');
    assert.equal(issue.reason,'invalid-target-uri');
    assert.equal(issue.target.relationshipId,'invalidExampleUri');
    assert.equal(first.pptx.format.sha256,sha(bytes));
    assert.equal(first.pptx.format.sourceHash,sha(bytes));
    assert.ok(!JSON.stringify(first).includes('example.com'));
    const stale = verify();
    const edit = native.apply(id,{kind:'presentation.setSlideHidden',slideId:issue.slideId,hidden:true});
    assert.ok(edit.changed);
    assert.equal((await stale).revision,0);
    assert.equal((await req({page:1})).pptx.format.verdict,'not-validated');
    await verify();
    const once = await req({page:1});
    assert.deepEqual(once.pptx.issues.items,[issue]);
    assert.equal(once.pptx.format.revision,edit.revision);
    assert.notEqual(once.pptx.format.sha256,sha(bytes));
    assert.equal(once.pptx.format.sha256,sha(await native.serialize(id,false)));
    assert.equal(once.pptx.format.sourceHash,sha(bytes));
    const batch = native.apply(id,{kind:'document.batch',commands:['duplicate','bookmark'].map(name=>({
      kind:'presentation.importSlides',slideNumbers:[1],position:1,theme:'source',
      dataBase64:readFileSync(join(output,name+'-control-full.pptx')).toString('base64')
    }))});
    assert.ok(batch.changed);
    await verify();
    const one = await req({limit:1});
    assert.deepEqual(one.pptx.format.origins,origins(1,2));
    assert.equal(one.pptx.issues.total,3);
    assert.equal(one.pptx.issues.nextOffset,1);
    const rest = await req({snapshot:one.snapshot,offset:1});
    const issues = [...one.pptx.issues.items,...rest.pptx.issues.items];
    assert.deepEqual(issues.filter(item=>item.origin==='inherited'),[issue]);
    const added = issues.filter(item=>item.origin==='introduced');
    assert.deepEqual(added.map(item=>item.operations.items[0].ordinal).sort(),[1,2]);
    assert.ok(added.every(item=>item.operation==='presentation.importSlides' && item.operations.items[0].transactionId===batch.transactionId));
    all.mixed = { before:first.pptx.format,edited:once.pptx.format,imported:one.pptx.format,issues };
    const staleAgain = verify();
    assert.ok(native.undo(id));
    assert.equal((await staleAgain).revision,batch.revision);
    assert.equal((await req({page:1})).pptx.format.verdict,'not-validated');
    await verify();
    assert.deepEqual((await req({page:1})).pptx.issues.items,[issue]);
    assert.ok(native.redo(id));
    await verify();
    assert.deepEqual((await req({limit:3})).pptx.issues.items,issues);
    writeFileSync(join(output,'standard-format-delivery.json'),JSON.stringify(all,null,2)+'\n');
  } finally { native.close(id) }
});

test('NT-08 independently validate sixteen packages in both schema editions', () => {
  verifyParts('format-delivery-parts',[support,output]);
});
