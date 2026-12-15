// PK-07. Compare cold opens before and after opt-in OPC name mapping on each archival input.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync,mkdirSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [fixtures,lists,out,previous]=process.argv.slice(2).map(path=>resolve(path));
const active=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=tree=>import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const [before,after]=await Promise.all([load(previous),load(active)]);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const lock=tree=>readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const rows=JSON.parse(readFileSync(join(lists,'assets/01/源包与编译.json'))).records;
const report={previous:lock(previous),active:lock(active),records:[]};
mkdirSync(out,{recursive:true});
function summarize(engine,name,bytes) {
  let doc;
  try { doc=engine.createPptxDocumentSession(name,bytes); }
  catch (e) { return { error:e.code ?? e.name, message:e.message.slice(0,220) }; }
  try {
    const {parts,relationshipSets}=doc.ast().source;
    return { parts:parts.length, relationships:relationshipSets.reduce((n,item)=>n+item.relationships.length,0),
      fingerprint:sha(JSON.stringify({parts,relationshipSets})) };
  } finally { doc.close(); }
}
assert.equal(rows.length,254);
for (const {id,hash,name} of rows) {
  const bytes=readFileSync(join(fixtures,name));
  assert.equal(sha(bytes),hash,id);
  const opening=summarize(before,name,bytes);
  const latest=summarize(after,name,bytes);
  if (JSON.stringify(opening)!==JSON.stringify(latest)) console.log('difference',id,opening,latest);
  report.records.push({id,hash,name,opening,latest});
}
writeFileSync(join(out,'standard-pack-iri-corpus.json'),JSON.stringify(report));
for (const row of report.records) assert.deepEqual(row.opening,row.latest,row.id);
const opened=report.records.filter(row=>!row.latest.error);
console.log('Same opens',opened.length,'same rejections',rows.length-opened.length,
  'relationships',opened.reduce((n,row)=>n+row.latest.relationships,0));
