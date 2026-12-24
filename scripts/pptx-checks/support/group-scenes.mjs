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
// Build independent, local desktop inputs for P047. The desktop scenario
// reads the supplied file as a private copy, even in the in-place mode.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { changedParts, sha256 } from '../../pptx-external-agent-roundtrip.mjs';
import { decks, session } from './deck.mjs';
import { applyWithHistory } from './native-edits.mjs';

export const fixture='pptx-02-shapes-groups-and-layering.pptx';
export const cases=[
  ['before-save','inplace'],['visibility-save','inplace'],
  ['before-copy','saveAs'],['visibility-copy','saveAs'],
  ['step-b','inplace'],['outer','inplace'],
];

export async function prepareGroupScenes() {
  const { read, build, output }=decks('group-pixels');
  const { createPptxDocumentSession:open }=await session();
  const native=join(output,'native');
  const suite=fileURLToPath(new URL('../group-overlap.mjs',import.meta.url));
  const env={ ...process.env,MOKREW_CHECKLIST_SAVED:native };
  delete env.NODE_TEST_CONTEXT;
  execFileSync(process.execPath,['--test',suite],{env,stdio:'inherit'});
  const original=read(fixture);
  const derived=join(native,'pptx-group-overlap');
  const control=JSON.parse(readFileSync(join(derived,'diagnostic.json')));
  assert.equal(control.build,build);
  assert.equal(control.source,sha256(original));
  function step(i) {
    const {filename,output}=control.steps[i];
    const data=readFileSync(join(derived,filename));
    assert.equal(sha256(data),output);
    return data;
  }
  function observed(bytes) {
    const doc=open(fixture,bytes);
    try {
      const group=doc.ast().presentation.slides[2].elements.find(obj=>obj.id==='8');
      return {rotation:group.rotation,bounds:group.bounds,children:group.children.map(o=>[o.id,o.text,o.bounds])};
    } finally { doc.close(); }
  }
  function edit(bytes,command) {
    const doc=open(fixture,bytes);
    try {
      applyWithHistory(doc,command);
      const saved=doc.serialize({archiveMode:'incremental'});
      assert.deepEqual(changedParts(bytes,saved),['ppt/slides/slide3.xml']);
      return saved;
    } finally { doc.close(); }
  }
  const rotate=control.steps[1].command;
  const reorder=control.steps[2].command;
  const turned=edit(original,rotate);
  const reversed=edit(turned,reorder);
  const inputs={before:turned,visibility:reversed,step:step(1),outer:step(3)};
  for(const [id,mode] of cases) {
    const folder=join(output,'controls',id,'P047');
    mkdirSync(folder,{recursive:true});
    const input=inputs[id.split('-')[0]];
    const source=sha256(input);
    const baseline=observed(input);
    const verify=id!=='step-b';
    const report={code:'P047',mode,tree:build,fixture,source,baseline,verify,stages:[]};
    writeFileSync(join(folder,'input.pptx'),input,{flag:'wx'});
    if(!verify) {
      const next=step(2);
      const parts=changedParts(input,next);
      assert.deepEqual(parts,['ppt/slides/slide3.xml']);
      report.stages.push({step:'B',kind:reorder.kind,from:source,to:sha256(next),parts,observed:observed(next)});
      writeFileSync(join(folder,'B.pptx'),next,{flag:'wx'});
    }
    writeFileSync(join(folder,'report.json'),JSON.stringify(report,null,2),{flag:'wx'});
    console.log(id,mode,source);
  }
  assert.deepEqual(read(fixture),original);
}
