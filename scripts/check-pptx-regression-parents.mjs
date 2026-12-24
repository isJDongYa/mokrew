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
// Re-run the current native suites that produced diagnostics in the reporting
// catalog. Keep the observer out of the editor and all non-test processes.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { closeSync, existsSync, mkdirSync, mkdtempSync, openSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildId, documentSamples, tree } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { verifyRegressionParents } from './pptx-checks/support/parent-diagnostics.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.equal(process.argv.length,8,
  'Pass the PPTX catalog, design TSV directory, historical diagnostics, closed-copy index, OPC schema ZIP and auxiliary XSD directory');
const support=resolve(process.argv[4]);
const catalog=resolve(process.argv[2]);
const design=resolve(process.argv[3]);
const { root,fixtures,output,sample }=documentSamples('pptx','regression-parents');
const run=mkdtempSync(join(output,'run-'));
const file=path=>fileURLToPath(new URL(path,import.meta.url));
const observe=file('./pptx-checks/support/parent-trace.mjs');
const manifest=name=>JSON.parse(readFileSync(join(catalog,name+'.json')));
const originals=manifest('源包与编译').records;
const image=join(root,'files','monalisa-500x500.jpg');
const imageHash=sha256(readFileSync(image));
const verifyInputs=()=>{ for(const row of originals) assert.equal(sha256(sample(row.name)),row.hash); };
const receipts=manifest('回归产物');
assert.equal(receipts.length,363);
const diagnostic=receipts.filter(row=>row.errors?.length||row.fail);
assert.equal(diagnostic.length,60);
function suite(row) {
  const [group,suite]=row.path.split('/');
  return group==='legacy'?'legacy':suite;
}
const groups=Map.groupBy(diagnostic,suite);
assert.equal(groups.size,11);
const tasks=[];
const included=/^PPTX-E(127|128|135|15[789]|160|162|16[567]|18[79]|19[0178]|23[789]|24[0-4]|26[4-8]) /u;
verifyInputs();
for (const [name,rows] of groups) {
  const legacy=name==='legacy';
  const target=join(run,name);
  const parents=join(target,'parents');
  mkdirSync(parents,{recursive:true});
  // The shared checklist imports every format at startup. Limit its selection
  // to the relevant PPTX cases and record the actual combined tree explicitly.
  // AST I/O also opens the embedded spreadsheet in the XLSX session.
  const chosen=legacy || name==='ast-io' ? resolve(process.env.MOKREW_PPTX_COMBINED ?? tree) : tree;
  const lock=readFileSync(join(chosen,'tree-lock.sha256'),'utf8').trim();
  const script=legacy ? 'check-document-checklists.mjs' : 'check-pptx-'+name+'.mjs';
  const command=['--import',observe];
  if (legacy) command.push('--test-name-pattern='+included.source);
  command.push(file('./'+script));
  if (name==='source-inspection') command.push(design);
  else command.push(legacy || name==='ast-io'?root:fixtures,target);
  const env={...process.env, MOKREW_DOCUMENT_TREE:chosen, MOKREW_CHECKLIST_SAVED:target,
    MOKREW_PPTX_PARENT_TRACE:parents, TMPDIR:target};
  delete env.NODE_TEST_CONTEXT;
  const log=join(target,'run.log');
  const fd=openSync(log,'wx');
  try { execFileSync(process.execPath,command,{env,stdio:['ignore',fd,fd]}); }
  finally { closeSync(fd); }
  const events=readFileSync(join(parents,'parents.jsonl'),'utf8').trim().split('\n').map(line=>JSON.parse(line));
  for (const event of events) if (event.parent) {
    const parent=readFileSync(join(parents,event.parent+'.pptx'));
    assert.equal(sha256(parent),event.parent);
  }
  const result=name==='source-inspection'?join(target,'pptx-source-inspection'):target;
  const files=rows.map(row=>{
    const path=join(result,basename(row.path));
    assert.ok(existsSync(path),row.path);
    return { path:row.path,sha256:sha256(readFileSync(path)),historical:row.hash };
  });
  console.log(name,files.length,'outputs',events.length,'events',lock);
  tasks.push({name,script,lock,files,events:events.length});
}
verifyInputs();
assert.equal(sha256(readFileSync(image)),imageHash);
writeFileSync(join(run,'parents.json'),JSON.stringify({build:buildId(),tasks,imageHash},null,2));
await verifyRegressionParents(run,tasks,receipts,support,sample);
verifyParts('parent-parts',[run,support,catalog,...process.argv.slice(5).map(name=>resolve(name))]);
