// DV-04. Identify each direct parent from the recorded compiler input before comparing diagnostics.
import assert from 'node:assert/strict';
import * as cryptography from 'node:crypto';
import { basename, join, resolve } from 'node:path';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const [archive, fixtures, list, output] = process.argv.slice(2).map(path => resolve(path));
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const { validatePptxSchema } = await load('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { decryptOfficeOpenXmlPackage, inspectOfficeCompoundContainer } = await load('document/dist/opc/ooxml/encryption.js');
const sha = bytes => cryptography.createHash('sha256').update(bytes).digest('hex');
const locked = folder => readFileSync(join(folder,'tree-lock.sha256'),'utf8').trim();
const json = file => JSON.parse(readFileSync(file,'utf8'));
const digest = bytes => Object.fromEntries([...readOoxmlArchive(bytes)].map(([path,data]) => [path,sha(data)]));
const previous = json(join(list,'assets/01/回归产物.json'));
assert.deepEqual(previous,json(join(archive,'output.json')));
assert.equal(previous.length,363);

const parents = join(output,'confirmed');
mkdirSync(parents,{recursive:true});
const corpus = {
  snapshot: locked(join(archive,'snap/dist/tree')),
  verifier: locked(tree), entries: previous.length, files: [], encrypted: [], clear: [],
};
function sessionParent(folder,name,bytes) {
  const log = readFileSync(join(folder,'parents/parents.jsonl'),'utf8').trim().split('\n').map(line=>JSON.parse(line));
  const hash = sha(bytes);
  const event = log.findIndex(item => item.artifact===name);
  // Resolve identical outputs on either side of a save by looking only at prior events.
  if (event>=0) assert.equal(log[event].hash,hash);
  if (name==='pptx-39-recovered-exact-legacy-signature.pptx') {
    // This evidence is an exact recovery copy. The script explicitly compares it
    // with the original signed bytes and skips the compiler.
    const file = 'pptx-39-signed-dispatch-register.pptx';
    assert.deepEqual(bytes,readFileSync(join(fixtures,file)));
    assert.ok(event>=0);
    return { file, commands:['document.save:pptx-backup'], before:bytes };
  }
  const matches = log.slice(0,event<0 ? undefined : event).filter(row=>row.hash===hash && row.parent);
  assert.ok(matches.length>0,name);
  if (event<0) assert.equal(new Set(matches.map(row=>JSON.stringify(row))).size,1,name);
  const { parent, file, commands, fallback } = matches.at(-1);
  assert.equal(fallback,false,name);
  const before = readFileSync(join(folder,'parents',parent+'.pptx'));
  assert.equal(sha(before),parent);
  if (name==='pptx-36-second-concurrent-save.pptx') {
    // In this test the same open session writes twice. Before the second publish
    // the earlier commit is on disk, while the original source is held in memory.
    const first = 'pptx-36-first-concurrent-save.pptx';
    const intermediate = readFileSync(join(folder,first));
    const direct = sessionParent(folder,first,intermediate);
    assert.deepEqual(direct.before,before);
    assert.deepEqual(commands,[...direct.commands,'presentation.replaceText']);
    return { file:first, commands:commands.slice(direct.commands.length), before:intermediate, opening:parent };
  }
  const previousSave = log.find(row=>row.hash===parent && row.parent && row.hash!==row.parent);
  const prior = previousSave && { from:previousSave.parent, file:previousSave.file,commands:previousSave.commands };
  if (prior) {
    const first = readFileSync(join(folder,'parents',prior.from+'.pptx'));
    assert.equal(sha(first),prior.from);
    writeFileSync(join(parents,prior.from+'.pptx'),first);
  }
  return { before,file,commands,prior };
}
async function check(entry,before,after,parts) {
  entry.parent = sha(before);
  writeFileSync(join(parents,entry.parent+'.pptx'),before);
  const parent = readOoxmlArchive(before);
  const saved = readOoxmlArchive(after);
  entry.changes = [...new Set([...parent.keys(),...saved.keys()])].filter(path=>{
    const a=parent.get(path), b=saved.get(path);
    return !a || !b || sha(a)!==sha(b);
  });
  entry.diagnostics = [];
  for (const part of parts) {
    for (const edition of ['ecma-2016','iso-2026']) {
      const report = await validatePptxSchema(saved,{edition,part},undefined,parent);
      assert.equal(report.issueCount,report.issues.length);
      assert.equal(report.origins.unclassified,0);
      entry.diagnostics.push({part,edition,issues:report.issues,origins:report.origins});
    }
  }
}

for (const row of previous) {
  const name=basename(row.path);
  const bytes=readFileSync(join(archive,row.path));
  assert.equal(sha(bytes),row.hash,name);
  const entry={path:row.path,hash:row.hash};
  if (row.fail) {
    const method=/^pptx-39-(agile|standard)-reopened\.pptx$/.exec(name)[1];
    entry.file='comparison-39-'+method+'-dispatch-vault.pptx';
    const original=readFileSync(join(fixtures,entry.file));
    const decode=(data,expected)=>{
      assert.equal(inspectOfficeCompoundContainer(data).method,expected);
      return decryptOfficeOpenXmlPackage(data,{password:'Fictitious-Dispatch-39',cryptography});
    };
    const plain=decode(bytes,'agile');
    entry.commands=['presentation.replaceText'];
    entry.savedMethod='agile';
    const replay=readFileSync(join(output,'package',name));
    assert.deepEqual(digest(decode(replay,'agile')),digest(plain));
    entry.containerParent=sha(original);
    entry.method=method;
    entry.plain=sha(plain);
    writeFileSync(join(parents,entry.plain+'.pptx'),plain);
    await check(entry,decode(original,method),plain,[undefined]);
    corpus.encrypted.push(entry);
    continue;
  }
  if (!row.errors.length) {
    corpus.clear.push(entry);
    continue;
  }
  const [collection,suite]=row.path.split('/');
  const folder=join(output,collection==='legacy'?collection:suite);
  const replay=readFileSync(join(folder,name));
  // ZIP framing may differ. Require equality of every part, including opaque resources.
  assert.deepEqual(digest(replay),digest(bytes),name);
  const {before,...source}=sessionParent(folder,name,replay);
  Object.assign(entry,source,{replayed:sha(replay)});
  await check(entry,before,bytes,row.errors.map(issue=>issue.part));
  if (entry.prior) await check(entry.prior,readFileSync(join(parents,entry.prior.from+'.pptx')),before,
    row.errors.map(issue=>issue.part));
  corpus.files.push(entry);
}
assert.equal(corpus.files.length,58);
assert.equal(corpus.clear.length,303);
assert.equal(corpus.encrypted.length,2);
writeFileSync(join(output,'diagnostics.json'),JSON.stringify(corpus));
console.log('DV-04',corpus.files.length,'diagnostic files,',corpus.clear.length,'clear,',corpus.encrypted.length,'encrypted');
