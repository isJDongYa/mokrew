import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1', '__echoink_document_fixtures__/pptx'));
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-format-delivery');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime/';
const { createPptxDocumentSession: open } = await load(runtime + 'session.js');
const { projectPptxDeliveryFormat } = await load(runtime + 'ast/deliveryFormat.js');
const { validatePptxSchema } = await load(runtime + 'presentation/packageInspection.js');
const { create } = await load('growth.document.pptx/dist/format.js');
const { OOXML_NAMESPACE: ns } = await load('document/dist/opc/ooxml/namespaces.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText } = await load('document/dist/opc/opc/package.js');
const previous = resolve(process.argv[4]);
const { createPptxDocumentSession: legacy } = await import(pathToFileURL(join(previous, 'node_modules/@mokrew',runtime,'session.js')));
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const lock = path => readFileSync(join(path, 'tree-lock.sha256'), 'utf8').trim();
const file = name => readFileSync(join(fixtures, name));
const first = doc => doc.ast().presentation.slides[0];
const path = 'ppt/slides/slide1.xml';
const all = { tree: lock(tree), previous: lock(previous), cases: [] };
const selector = { scope: 'delivery', issueKind: 'package-format' };
const preview = (doc, options = {}) => doc.preview({ view:'pptx-agent-ast', selector: { ...selector, ...options } }).pptx;
mkdirSync(output, { recursive: true });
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
const editions = ['ecma-2016', 'iso-2026'];
const modes = ['full', 'incremental'];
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
for (const name of ['duplicate', 'bookmark']) test('NT-08 historical and current ' + name, async () => {
  // Run the same commands against a separately archived build. Do not inject a
  // diagnostic or hand-edit the failed output to simulate a writer regression.
  const before = write(name + '-original', source(name));
  const baseline = readOoxmlArchive(before);
  const old = legacy(name + '.pptx', before);
  const doc = open(name + '.pptx', before);
  const record = { name, source: sha(before), legacy: [], repaired: [], imported: [] };
  try {
    const original = await check(doc, origins(0,0), editions[0], modes[0], path);
    assert.equal(original.summary.sha256, record.source);
    const command = apply(old, name);
    assert.deepEqual(apply(doc, name), command);
    record.command = command;
    const clean = write(name + '-before', old.serialize());
    record.preEdit = sha(clean);
    for (const edition of editions) {
      const baselineReport = await validatePptxSchema(clean, { part:path, edition }, undefined, baseline);
      assert.deepEqual(baselineReport.origins,origins(0,0));
      await check(doc, origins(0,0), edition, modes[0], path);
    }
    const prior = old.apply(command);
    const current = doc.apply(command);
    assert.ok(prior.changed && current.changed);
    const edited = first(doc);
    assert.ok(doc.undo());
    assert.notDeepEqual(first(doc), edited);
    assert.ok(doc.redo());
    assert.deepEqual(first(doc), edited);
    for (const archiveMode of modes) {
      const legacyBytes = write(name + '-old-' + archiveMode, old.serialize({ archiveMode }));
      const repaired = write(name + '-fixed-' + archiveMode, doc.serialize({ archiveMode }));
      const reopened = open('reopened.pptx', repaired);
      const imported = open('import.pptx', file('pptx-01-operations-briefing.pptx'));
      try {
        if (name === 'bookmark') assert.equal(first(reopened).animations.at(-1).trigger,'mediaBookmark');
        else assert.equal(first(reopened).transition.type,'fade');
        const transfer = { kind:'presentation.importSlides', slideNumbers:[1], position:1, theme:'source',
          dataBase64: Buffer.from(legacyBytes).toString('base64') };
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
            const validation = await validatePptxSchema(legacyBytes,{ part:path, edition },undefined,baseline);
            assert.deepEqual(validation.origins,origins(0,1));
            const oldReport = projectPptxDeliveryFormat(validation, old.ast().presentation.slides,
              [{kind:command.kind, ordinal:1, transactionId:prior.transactionId, revision:prior.revision, changedParts:prior.changedParts}],
              {revision:prior.revision, outputSnapshot:old.state().id + '@' + prior.revision, sourceHash:record.source, sha256:sha(legacyBytes), archiveMode});
            assertIssue(oldReport.diagnostics[0], name,'introduced',command.kind,1);
            record.legacy.push(oldReport);
            const fixed = await check(doc,origins(0,0),edition,archiveMode,path);
            assert.equal(fixed.summary.sha256,sha(repaired));
            assert.equal((await reopened.validateSchema({part:path,edition})).invalidParts,0);
            record.repaired.push(fixed);
            const currentReport = await check(imported, origins(0,1), edition, archiveMode, added.partPath);
            const issue = currentReport.diagnostics[0];
            assertIssue(issue, name, 'introduced', transfer.kind, 2);
            assert.equal(issue.target.part,added.partPath);
            assert.equal(issue.operations.items[0].transactionId,inserted.transactionId);
            assert.equal(issue.operations.items[0].revision,inserted.revision);
            assert.equal(issue.target.xpath,oldReport.diagnostics[0].target.xpath);
            const cold = await check(reopenedBroken, origins(1,0), edition, archiveMode,added.partPath);
            assertIssue(cold.diagnostics[0],name,'inherited','opened-package',2);
            assert.equal(issue.diagnosticId,cold.diagnostics[0].diagnosticId);
            record.imported.push({ currentReport,cold });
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
  } finally { old.close(); doc.close() }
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
      dataBase64:readFileSync(join(output,name+'-old-full.pptx')).toString('base64')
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
