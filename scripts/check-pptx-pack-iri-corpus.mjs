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
// Keep comparisons between the two installed builds distinct from the
// archived digest pair. Never substitute an archived result for a cold open.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { comparisonBuilds } from './pptx-checks/support/comparison-builds.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';

assert.ok(process.argv[2] && process.argv[3], 'Pass the source catalog and the archived PK-07 report directory');
const catalog=JSON.parse(readFileSync(join(process.argv[2],'源包与编译.json'))).records;
const history=readFileSync(join(process.argv[3],'standard-pack-iri-corpus.json'));
const archived=JSON.parse(history);
const { baseline, candidate, runtime, load, builds, read, output }=comparisonBuilds('pack-iri-corpus');
const sessions=[];
for(const tree of [baseline,candidate]) {
  const { createPptxDocumentSession }=await runtime(tree,'session');
  sessions.push(createPptxDocumentSession);
  await runtime(tree,'parser/document');
  await runtime(tree,'ast/sourceGraph');
  await load(tree,'document/dist/opc/opc/packIri.js');
  await load(tree,'document/dist/opc/opc/package.js');
}
function cold(open,name,bytes) {
  let doc;
  try { doc=open(name,bytes); }
  catch (error) { return { error:error.code ?? error.name, message:error.message.slice(0,220) }; }
  try {
    const {parts,relationshipSets}=doc.ast().source;
    // The archived writer emitted resolvedTarget last, after the optional
    // fragment and diagnostic. Preserve all values, including optional keys.
    const previous=relationshipSets.map(set=>({
      ...set, relationships:set.relationships.map(({resolvedTarget,...fields})=>({...fields,resolvedTarget})),
    }));
    assert.deepEqual(previous,relationshipSets);
    return {
      parts:parts.length, relationships:relationshipSets.reduce((n,item)=>n+item.relationships.length,0),
      fingerprint:sha256(JSON.stringify({parts,relationshipSets})),
      archivedOrder:sha256(JSON.stringify({parts,relationshipSets:previous})),
    };
  } finally { doc.close(); }
}
assert.equal(catalog.length,254);
assert.equal(archived.records.length,catalog.length);
assert.notEqual(archived.previous,archived.active);
const records=[];
for (const [i,{id,hash,name}] of catalog.entries()) {
  const before=archived.records[i];
  assert.deepEqual([before.id,before.hash,before.name],[id,hash,name]);
  assert.deepEqual(before.opening,before.latest,id);
  const bytes=read(name);
  assert.equal(sha256(bytes),hash,id);
  const [opening,latest]=sessions.map(open=>cold(open,name,bytes));
  assert.equal(sha256(bytes),hash,id);
  records.push({id,hash,name,opening,latest,historical:before.latest});
}
writeFileSync(join(output,'pack-iri-corpus.json'),JSON.stringify({
  builds, archive:{sha256:sha256(history),builds:[archived.previous,archived.active]}, records,
}));
const locations=new Map([
  ['P151',' (slide 1, id 256, Re29f6fb19e4d431a)'],
  ['P152',' (package/hall/inspection.xml)'],
]);
for (const {id,opening,latest,historical} of records) {
  assert.deepEqual(opening,latest,id);
  if (locations.has(id)) {
    // The current diagnostics add the affected slide or part to the message.
    assert.deepEqual(latest,{...historical,message:historical.message+locations.get(id)},id);
  } else {
    const {fingerprint,archivedOrder,...counts}=latest;
    assert.match(fingerprint,/^[a-f0-9]{64}$/u);
    assert.deepEqual({...counts,fingerprint:archivedOrder},historical,id);
  }
}
const opened=records.filter(row=>!row.latest.error);
const changed=opened.filter(row=>row.latest.fingerprint!==row.historical.fingerprint);
const relationships=opened.reduce((n,row)=>n+row.latest.relationships,0);
assert.equal(opened.length,252);
assert.equal(relationships,13794);
console.log('Cold opens',opened.length,'rejected',records.length-opened.length,'relationships',relationships);
console.log('Archived field order only',changed.map(row=>row.id));
