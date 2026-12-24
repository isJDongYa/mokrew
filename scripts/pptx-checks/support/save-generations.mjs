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
import { readFileSync, writeFileSync, mkdtempSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { sha256 as sha } from '../../pptx-external-agent-roundtrip.mjs';
import {
  output, build, ns, SUPPORTED_PPTX_NAMESPACES, parseOoxmlXml, findOoxmlElements,
  processMarkupCompatibility, part, base, attr, slide as first, open,
  checked,
} from './compatibility-parts.mjs';

const hashes = bytes => Object.fromEntries(Object.entries(unzipSync(bytes)).map(([key,value]) => [key,sha(value)]));
function check(session,doc,delay) {
  const { preset, pml, nested, animationId } = doc;
  const slide = first(session);
  const timing = session.preview({view:'pptx-agent-ast',selector:{scope:'timing',slideId:slide.id,detail:true}}).pptx;
  if (preset) {
    const animation = slide.animations.at(-1);
    assert.equal(animation.id,animationId);
    assert.equal(animation.delayMs,delay);
    assert.equal(animation.targetShapeId,'2');
    assert.equal(animation.preset,preset);
    assert.equal(animation.trigger,'mediaBookmark');
    assert.deepEqual(animation.mediaBookmarkTrigger,{mediaShapeId:'90',bookmarkName:'Start'});
    assert.equal(timing.animations.items.find(a => a.id === animationId).delayMs,delay);
  } else {
    assert.equal(slide.transition.advanceAfterMs,delay);
    assert.equal(timing.transition.advanceAfterMs,delay);
    assert.equal(timing.transition.type,delay === 1700 ? 'wipe' : 'fade');
  }
  const xml = session.readPart(part).toString();
  const parsed = parseOoxmlXml(xml,part);
  if (nested) {
    assert.equal(xml.split('advTm="7700"').length-1,2);
    assert.ok(xml.includes('ux:probe="keep"'));
    assert.ok(xml.includes('retained-unused-link'));
  }
  if (!preset) assert.equal(xml.split('<ux:flag>').length-1,1);
  if (preset) assert.equal(findOoxmlElements(parsed,pml,'timing').length,2);
  let timeIds;
  for (const profile of [SUPPORTED_PPTX_NAMESPACES,base]) {
    const tree = processMarkupCompatibility(parsed,profile,{validateOrder:true,ignorePreservation:true});
    const find = (node,name) => findOoxmlElements(node,pml,name);
    if (!preset) {
      const transitions = find(tree,'transition');
      assert.equal(transitions.length,1);
      assert.equal(attr(transitions[0],'advTm'),String(delay));
      assert.equal(find(transitions[0],delay === 1700 ? 'wipe' : 'fade').length,1);
      continue;
    }
    assert.equal(find(tree,'timing').length,1);
    const nodes = find(tree,'cTn');
    const ids = nodes.map(node => attr(node,'id'));
    assert.equal(new Set(ids).size,ids.length);
    if (timeIds) assert.deepEqual(ids,timeIds);
    timeIds = ids;
    const animation = nodes.find(node => attr(node,'id') === animationId);
    const condition = find(animation,'cond')[0];
    assert.equal(attr(condition,'delay'),String(delay));
    const bookmarks = findOoxmlElements(condition,ns.powerpoint2010,'bmkTgt');
    if (profile === base) {
      assert.equal(bookmarks.length,0);
      assert.equal(attr(condition,'evt'),'onClick');
      assert.equal(attr(find(condition,'spTgt')[0],'spid'),'90');
    } else {
      assert.equal(bookmarks.length,1);
      assert.deepEqual([attr(bookmarks[0],'spid'),attr(bookmarks[0],'bmkName')],['90','Start']);
    }
  }
  return timeIds;
}

export async function checkGenerations(label,doc) {
  const source = join(output,label + '.pptx');
  const initial = readFileSync(source);
  const result = { build,label,input:sha(initial),part,changes:[] };
  let oldHashes = hashes(initial);
  // Save each generation and reopen from disk. Keep the complete hashes
  // and identifiers without retaining repeated copies of embedded media.
  const scratch = mkdtempSync(join(output,'generations-'));
  let path = source;
  let delay = doc.preset ? 120 : 1700;
  for (let generation = 1; generation <= 5; generation++) {
    const session = open(path);
    try {
      const slideId = first(session).id;
      if (doc.preset) doc.animationId ??= first(session).animations.at(-1).id;
      const ids = check(session,doc,delay);
      if (doc.preset) {
        result.ids ??= ids;
        assert.deepEqual(ids,result.ids);
      }
      const edit = value => {
        const command = doc.preset
          ? {kind:'presentation.updateAnimation',slideId,animationId:doc.animationId,delayMs:value}
          : {kind:'presentation.setSlideTransition',slideId,transition:{
            type:'fade',advanceAfterMs:value,speed:'slow',advanceOnClick:false}};
        assert.equal(session.apply(command).changed,true);
        assert.equal(session.state().dirty,true);
        assert.deepEqual(check(session,doc,value),ids);
      };
      const save = async (suffix,value) => {
        const bytes = session.save();
        assert.equal(session.state().dirty,false);
        const next = hashes(bytes);
        const changed = [...new Set([...Object.keys(oldHashes),...Object.keys(next)])].filter(p => oldHashes[p] !== next[p]);
        assert.deepEqual(changed,[part],label + ' generation ' + generation + ' ' + suffix);
        const file = label + '-' + generation + '-' + suffix + '.pptx';
        path = join(scratch,file);
        writeFileSync(path,bytes);
        const cold = open(path);
        try {
          assert.deepEqual(check(cold,doc,value),ids);
          await checked(cold);
          assert.equal(sha(cold.save()),sha(bytes));
        } finally { cold.close(); }
        result.changes.push({generation,savepoint:suffix,delay:value,before:oldHashes[part],after:next[part],output:sha(bytes)});
        oldHashes = next;
        return next;
      };
      delay += 100;
      edit(delay);
      const point = await save('save',delay);
      edit(delay + 30);
      assert.ok(session.undo());
      assert.equal(session.state().dirty,false);
      assert.deepEqual(check(session,doc,delay),ids);
      assert.deepEqual(hashes(session.serialize({archiveMode:'incremental'})),point);
      assert.ok(session.redo());
      assert.equal(session.state().dirty,true);
      delay += 30;
      assert.deepEqual(check(session,doc,delay),ids);
      await save('as',delay);
    } finally { session.close(); }
  }
  assert.equal(sha(readFileSync(source)),result.input);
  assert.equal(result.changes.length,10);
  rmSync(scratch,{recursive:true,force:true});
  writeFileSync(join(output,label + '.json'),JSON.stringify(result,null,2) + '\n');
}
