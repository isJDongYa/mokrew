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
// node scripts/check-pptx-saved-scene.mjs move <saved desktop session directory>
// Pass rotate, width, drag, composition or round2 for the corresponding desktop run.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync as read, writeFileSync as write } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildId, installed, treeLock } from './document-check.mjs';
import { session } from './pptx-checks/support/deck.mjs';

const [tag, directory] = process.argv.slice(2);
const seeds = {
  move:'P417-8c10f25f', rotate:'round2-6eee26ac0f8f', width:'input-cb4f7920440a',
  drag:'P417-8c10f25f', composition:'P417-8c10f25f', round2:'round2-6eee26ac0f8f',
};
assert.ok(Object.hasOwn(seeds,tag) && directory, 'Supply a scene and a saved desktop session directory');
const folder = resolve(directory);
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const {build, original, name, steps} = JSON.parse(read(join(folder, 'session.json')));
assert.equal(build, buildId());
assert.equal(build, sha(read(treeLock)));
assert.equal(name, 'arch07-' + seeds[tag] + '.pptx');
const path = join(process.env.MOKREW_TEST1_DIR, '__echoink_document_fixtures__', 'pptx', name);
const source = read(path), disk = read(join(folder, name));
assert.equal(original, sha(source));
assert.equal(steps.at(-1).step, 'verified');
assert.equal(sha(disk), steps.at(-1).output);
const output = mkdtempSync(join(folder, 'scene-'));
const report = {tag, build, name, original, output:sha(disk)};
if (tag !== 'drag' && tag !== 'composition') {
  const verifier = fileURLToPath(new URL('./pptx-checks/support/scene-parts.py', import.meta.url));
  const result = execFileSync(process.env.MOKREW_PPTX_PYTHON ?? 'python3',
    ['-I', verifier, path, folder, tag], {encoding:'utf8'});
  report.archive = JSON.parse(result);
}
if (tag !== 'round2') {
  const { createPptxDocumentSession:open } = await session();
  const { resolveDrawingShapeGeometry:resolveGeometry } = await installed('document/dist/drawing/shape-geometry-core.js');
  const targets=book=>book.ast().presentation.slides[0].elements;
  const initial=open(name,source);
  let cold;
  try{
    cold=open(name,disk);
    const before=targets(initial),after=targets(cold);
    const marker=after.find(x=>x.id==='2');
    if(tag==='width'){
      report.guides=[before[0],after[0]].map(shape=>{
        const {geometry:g,bounds:b}=shape;
        const order=[...g.source.adjustments,...g.source.guides].map(it=>it.name);
        assert.deepEqual(order,['adj','tip','mid','inset','leftx']);
        // Expose guide coordinates through transient connection points on a
        // separate in-memory geometry. This never modifies the author tree.
        const connections=order.map(key=>({position:{x:key,y:'0'},angle:'0'}));
        const test=resolveGeometry({...g,source:{...g.source,connections}},b.width,b.height);
        assert.equal(test.paths[0].d,g.paths[0].d);
        const values=test.connections.map(p=>p.x);
        assert.deepEqual(values,[75000,b.width*0.75,b.height/2,b.width/4,b.width/4]);
        return {order,values,path:test.paths[0].d};
      });
    }else{
      assert.deepEqual(marker.bounds,before[0].bounds);
      assert.equal(marker.text,before[0].text+(tag==='composition'?'中文':''));
      if(tag==='drag')assert.equal(after.length,1);
    }
    const bounds={...marker.bounds,y:marker.bounds.y+12700};
    assert.ok(cold.apply({kind:'presentation.setShapeTransform',slideId:'256',shapeId:'2',bounds}).changed);
    assert.deepEqual(targets(cold).find(i=>i.id==='2').bounds,bounds);
    assert.ok(cold.undo());assert.deepEqual(targets(cold).find(i=>i.id==='2').bounds,marker.bounds);
    assert.ok(cold.redo());
    const next=cold.serialize();write(join(output,'next.pptx'),next);
    const reopened=open(name,read(join(output,'next.pptx')));
    try{assert.deepEqual(targets(reopened).find(i=>i.id==='2').bounds,bounds)}
    finally{reopened.close()}
    report.next = sha(next);
    report.bounds = bounds;
  } finally { initial.close(); cold?.close() }
}
assert.equal(sha(read(path)), original);
assert.equal(sha(read(join(folder, name))), report.output);
write(join(output, 'scene-check.json'), JSON.stringify(report, null, 2) + '\n');
console.log('verified', tag, report.output, output);
