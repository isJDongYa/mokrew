// Cross-document slide import with a typed property difference in the source.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync, readdirSync } from 'node:fs';
import { extname, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1','__echoink_document_fixtures__/pptx'));
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-shared-declarations/import');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readArchiveText, readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { childOoxmlElements, parseOoxmlXml } = await load('document/dist/opc/ooxml/xmlAst.js');
const { validateOoxmlSchema } = await load('document/dist/opc/ooxml/schemaValidation.js');
const { validatePptxLexical } = await load('growth.document.pptx/dist/engine/pptxRuntime/presentation/schemaReport.js');
const sha = data => createHash('sha256').update(data).digest('hex');
const plans = join(output,'plans'), results = join(output,'results');
mkdirSync(results,{recursive:true});

function select(hosts,ast) {
  const slides = ast.presentation.slides;
  const parts = new Set(slides.map(s=>s.partPath));
  const links = new Map(ast.source.relationshipSets.map(s=>[s.sourcePart,s.relationships]));
  const needed = new Set(hosts);
  const selected = [];
  for (const [i,{partPath}] of slides.entries()) {
    const reachable = new Set([partPath]);
    for (const source of reachable) for (const rel of links.get(source) ?? []) {
      // A presentation owns only one notes master. The destination's
      // existing master is reused by the product, not copied from the donor.
      if (rel.type.endsWith('/notesMaster') && ast.presentation.notesMasters.length) continue;
      const dest = rel.resolvedTarget?.replace(/[?#].*$/u,'');
      if (rel.targetMode==='Internal' && dest && !parts.has(dest)) reachable.add(dest);
    }
    if ([...needed].some(target=>reachable.has(target))) {
      selected.push(i+1);
      for (const part of reachable) needed.delete(part);
    }
    if (!needed.size) break;
  }
  return {selected,unreachable:[...needed]};
}
function verifyFields(entries,fields,targets) {
  const documents = new Map();
  for (const {part,changes} of fields) {
    if (targets && !targets[part]) continue;
    const name = targets?.[part] ?? part;
    if (!documents.has(name)) documents.set(name,childOoxmlElements(parseOoxmlXml(readArchiveText(entries,name),name))[0]);
    for (const edit of changes) {
      let node = documents.get(name);
      for (const index of edit.route) node = childOoxmlElements(node)[index];
      const qname = n => n.name.namespaceUri ? '{'+n.name.namespaceUri+'}'+n.name.localName : n.name.localName;
      const actual = edit.attribute==='#child' ? childOoxmlElements(node).map(qname)
        : edit.attribute ? node.attributes.find(a=>qname(a)===edit.attribute)?.value ?? null
        : node.children.map(n=>n.value??'').join('');
      assert.deepEqual(actual,targets ? edit.after : edit.before,name+' '+edit.attribute);
    }
  }
}

for (const spec of readdirSync(plans).filter(k=>k.endsWith('.json')).sort()) {
  const plan = JSON.parse(readFileSync(join(plans,spec)));
  test('Import '+plan.source,context=>{
    const file = join(fixtures,plan.file.name);
    const original = readFileSync(file), entries = readOoxmlArchive(original);
    const donor = readFileSync(join(plans,plan.source+'.pptx'));
    assert.equal(sha(original),plan.file.sha256);
    assert.equal(sha(donor),plan.donor);
    const session = createPptxDocumentSession(file,original);
    const report = {source:plan.source,targets:{},writes:[]};
    try {
      const before = session.ast();
      const hosts = new Set(plan.fields.map(f=>f.part));
      verifyFields(entries,plan.fields);
      const donorDoc = createPptxDocumentSession(file,donor);
      let selection;
      try {selection = select(hosts,donorDoc.ast());} finally {donorDoc.close()}
      const {selected,unreachable} = selection;
      report.unreachable = unreachable;
      if (!selected.length) return context.skip('Not reachable from an imported slide: '+unreachable.join(', '));
      const position = before.presentation.slides.length;
      report.command = {kind:'presentation.importSlides',theme:'source',position,slideNumbers:selected};
      const receipt = session.apply({...report.command,dataBase64:donor.toString('base64')});
      assert.equal(receipt.changed,true);
      const staged = session.ast();
      const edit = staged.structuralEdits.at(-1);
      assert.equal(edit.kind,report.command.kind);
      assert.equal(session.state().legacyFallbackCount,0);
      const after = staged.presentation.slides.slice(position).map(s=>[s.id,s.partPath]);
      assert.equal(after.length,selected.length);
      report.imported = after;
      for (const part of hosts) {
        const ext = extname(part), stem=part.slice(0,-ext.length)+'-import';
        const copies = edit.parts.filter(({partPath:n})=>n.startsWith(stem)&&n.endsWith(ext)&&/^\d+$/u.test(n.slice(stem.length,-ext.length)));
        if (copies.length===1) report.targets[part]=copies[0].partPath;
        else assert.ok(unreachable.includes(part),part);
      }
      assert.ok(session.undo()); assert.equal(session.ast(),before);
      assert.ok(session.redo()); assert.equal(session.ast(),staged);
      for (const archiveMode of ['incremental','full']) {
        const name = plan.source+'-'+archiveMode+'.pptx', path = join(results,name);
        writeFileSync(path,session.serialize({archiveMode}));
        const bytes = readFileSync(path), archive = readOoxmlArchive(bytes);
        const expected = [...new Set([...Object.keys(report.targets),...Object.values(report.targets)])];
        const validation = validateOoxmlSchema(archive,expected.map(path=>({path,contentType:'application/xml'})),
          plan.family==='S'?'strict':'transitional',undefined,{validateLexical:validatePptxLexical});
        assert.equal(validation.checkedParts,expected.length);
        assert.equal(validation.invalidParts,0,JSON.stringify(validation.issues.slice(0,2)));
        const cold = createPptxDocumentSession(path,bytes);
        try {
          assert.deepEqual(cold.ast().presentation.slides.slice(position).map(s=>[s.id,s.partPath]),after);
          const reachable = select(Object.values(report.targets),cold.ast());
          assert.deepEqual(reachable.unreachable,[]);
          for (const source of hosts) assert.deepEqual(archive.get(source),entries.get(source),source);
          verifyFields(archive,plan.fields);
          verifyFields(archive,plan.fields,report.targets);
        } finally {cold.close()}
        report.writes.push({file:name,sha256:sha(bytes)});
      }
    } finally {
      session.close();
      writeFileSync(join(results,spec),JSON.stringify(report)+'\n');
    }
  });
}
