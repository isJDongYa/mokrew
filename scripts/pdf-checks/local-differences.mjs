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
import { raster, environmentBonds } from './support/raster.mjs';
import { engine, out, parse, sample, sha, save, read, compile, fixtures, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { join } from 'node:path';
import { pathHitFixture, targets as probes } from '../pdf-path-hit-fixture.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const note='pdf-core-mokrew-k108-flow-20261214-6c4f.pdf',graphic='pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf',ledger='pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf';
const tests=[['character',note],['hairline',note],['small-image',graphic]];
const ready=(a,page=1)=>read(a,{scope:'objects',page},{environmentBonds}).items;
const file=name=>join(out,name);
test('PDF-K-071/080 native deletions of one glyph, one half-point stroke or one small image must localize separately',async()=>{
  const cases=[];
  for(const [kind,name] of tests) {
    const bytes=sample(name);
    const s=open(name,bytes,{environmentBonds});
    const before=s.ast();
    let target,edit,expected;
    if(kind==='character'){
      const run=read(before,{scope:'text'},{environmentBonds}).items.find(p=>p.text==='4.95');
      target=run.editTarget;
      expected=[59.4,518,66.6,532];
      edit={operation:'replaceText',pageNumber:1,target,text:'4. 5'};
    } else if(kind==='hairline') {
      const path=ready(before).find(o=>o.type==='path' && o.item.points[1]===135);
      assert.equal(path.item.stroke.width,.5);
      target=path.item.source;
      expected=[135,646.75,288,647.25];
      edit={operation:'deleteVectorPath',pageNumber:1,target};
    } else {
      const image=ready(before).find(o=>o.rect.join(',')==='10,10,30,30');
      target=image.item.editTarget;
      expected=[10,10,30,30];
      edit={operation:'deleteImage',pageNumber:1,imageName:image.item.name,target};
    }
    const scale=3;
    assert.ok(target.nodeId);
    const png=await raster(name,before,1,scale);
    writeFileSync(file(kind+'-before.png'),png);
    s.apply(edit);
    const changed=s.ast();
    const preview=await raster(name,changed,1,scale);
    assert.notDeepEqual(png,preview);
    s.undo();
    assert.equal(sha(await raster(name,s.ast(),1,scale)),sha(png));
    s.redo();
    const saved=compile(s.ast());
    s.close();
    writeFileSync(file(kind+'.pdf'),saved);
    const restored=parse(saved,{environmentBonds});
    const reopened=await raster(name,restored,1,scale);
    assert.equal(sha(reopened),sha(preview));
    writeFileSync(file(kind+'-after.png'),reopened);
    cases.push({name,kind,node:target.nodeId,page:1,expected,scale,source:sha(bytes),output:sha(saved),
      before:sha(png),preview:sha(preview),reopened:sha(reopened)});
  }
  const table=parse(sample(ledger),{environmentBonds});
  for(const scale of [1,2,4]) writeFileSync(file('grid-'+scale+'.png'),await raster(ledger,table,4,scale));
  const paths=parse(sample(pathHitFixture),{environmentBonds});
  for (const scale of [1,2,4]) writeFileSync(file('paths-'+scale+'.png'),await raster(pathHitFixture,paths,1,scale));
  save('targets',{cases,ledger,pathHitFixture,probes,engine:'@napi-rs/canvas'});
  execFileSync(verifier,[fileURLToPath(new URL('./support/local-differences.py',import.meta.url)),
    fixtures,out],{timeout:90000});
  const report=JSON.parse(readFileSync(file('regions.json')));
  console.log('Local differences',JSON.stringify(report.measured));
  assert.ok(report.noise.changed>0 && report.noise.missing===0);
  assert.ok(report.measured.every(row=>row.valid));
  assert.equal(report.probes.filter(p=>p.valid).length,18);
  assert.equal(report.intersections.filter(hit=>hit.visible&&hit.reference).length,48);
});

test('PDF-K-070 fresh interpretation after dropping content and hit geometry resolves identical nodes',async()=>{
  const {evictPdfContentCache:clear}=await engine('document/pdfDocumentContentAst');
  const rows=[];
  for(const name of [note,pathHitFixture,graphic,'pdf-ui-visual-native-backgrounds-20261210.pdf']){
    const bytes=sample(name);
    const a=parse(bytes,{environmentBonds});
    const collect=async ast=>{
      const text=read(ast,{scope:'text',page:1},{environmentBonds}).items.map(i=>[i.text,i.x,i.y,i.astSelection?.nodeId,i.advances]);
      const objects=ready(ast).map(({type,rect,item})=>[type,rect,item.source?.nodeId??item.editTarget?.nodeId,
        item.occurrenceId??item.name,item.transform??item.matrix]);
      const preview=await raster(name,ast,1,2);
      return {text,objects,sha:sha(preview)};
    };
    const first=await collect(a);
    clear(a.model);
    assert.deepEqual(await collect(a),first);
    const fresh=parse(bytes,{environmentBonds});
    assert.notEqual(fresh.model,a.model);
    assert.deepEqual(await collect(fresh),first);
    rows.push({name,...first});
  }
  assert.ok(rows.some(r=>r.objects.some(o=>o[0]==='image'&&o[2])));
  assert.ok(rows.some(r=>r.objects.some(o=>o[0]==='path'&&o[2])));
  assert.ok(rows.some(r=>r.text.some(t=>t[3]&&t[4]?.length)));
  save('geometry',rows);
});
