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
// Independent, untimed checks of native history, serialization and cold reads.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { installed } from '../document-check.mjs';
import { derive } from '../pptx-derive-performance.mjs';
import { sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { checkEmbeddedCells } from './support/chart-sources.mjs';
import { decks, session } from './support/deck.mjs';
import { applyWithHistory, archiveModes, writeCopy } from './support/native-edits.mjs';
import { slideSamples } from './support/slide-samples.mjs';

const {read,build,output} = decks('archive-consistency');
const {createPptxDocumentSession:open} = await session();
const {readOoxmlArchive} = await installed('document/dist/opc/opc/package.js');
const report = {build,inputs:{},outputs:[],rejections:[],previews:[]};
after(() => writeFileSync(join(output,'report.json'),JSON.stringify(report,null,2)+'\n'));
const counts = {P046:12,P085:2,P097:2,P101:4,P115:160,P123:4,P126:1,P137:3,P138:3,B30:30,B100:100,B300:300};
const hide = (slide,hidden = !slide.hidden) => ({kind:'presentation.setSlideHidden',slideId:slide.id,hidden});
const name = (slide,shape,value) => ({kind:'presentation.setShapeName',slideId:slide.id,shapeId:shape.id,name:value});
const selectable = s => s.type === 'shape' && !s.locks?.noSelect;
const chart = slide => slide.elements.find(s => s.type === 'chart');
const assets = doc => doc.ast().source.resources.map(({partPath}) => {
  const file = doc.readPreviewResource(partPath);
  assert.ok(file.bytes.length > 0);
  return [partPath,file.mimeType,file.bytes.length,sha256(file.bytes)];
});
const unpack = (bytes,onPhysicalEntry) => readOoxmlArchive(bytes,{packIri:true},onPhysicalEntry);
const hashes = archive => Object.fromEntries([...archive].map(([path,bytes]) => [path,sha256(bytes)]));
function close(doc) {
  doc.close();
  assert.ok(Object.values(doc.retainedState()).every(n => n === 0));
}

function fixture(code) {
  const file = slideSamples[code];
  const bytes = file ? read(file) : derive(counts[code],read(slideSamples.P101),new Date(2026,11,16,10,23,14));
  const digest = sha256(bytes);
  const record = report.inputs[code] ??= {digest};
  assert.equal(record.digest,digest);
  return {code,file:file ?? code+'.pptx',bytes,record};
}

function publish(doc,source,label,mode) {
  assert.equal(doc.state().dirty,true);
  const token = doc.outputReceipt();
  const outputBytes = writeCopy(doc,join(output,source.code+'-'+label+'-'+mode+'.pptx'),mode);
  const {changedParts,reusedCount,regeneratedCount} = doc.lastCompilation();
  assert.equal(doc.state().dirty,true);
  doc.acceptSaved(token);
  assert.equal(doc.state().dirty,false);
  assert.throws(() => doc.acceptSaved(token),/stale/u);
  const prior = source.parts ??= hashes(unpack(source.bytes));
  const archive = unpack(outputBytes), parts = hashes(archive);
  const names = Object.keys(parts).sort();
  assert.deepEqual(names,Object.keys(prior).sort());
  const changed = names.filter(key => parts[key] !== prior[key]);
  assert.deepEqual([...changedParts].sort(),changed);
  if (mode==='incremental') assert.equal(reusedCount+regeneratedCount,names.length);
  const digest = sha256(outputBytes);
  report.outputs.push({code:source.code,label,mode,digest,changed,revision:token.revision,
    parts:names.length,reusedCount,regeneratedCount});
  return {bytes:outputBytes,archive,parts,changed};
}

for (const [code,count] of Object.entries(counts)) test(code+' | source bindings, history and original bytes', () => {
  const source = fixture(code), doc = open(source.file,source.bytes);
  try {
    const initial = doc.ast(), {slides} = initial.presentation, first = slides[0];
    const project = selector => doc.preview({view:'pptx-agent-ast',selector});
    const overview = project({scope:'overview'}), page = project({scope:'slide',page:1});
    assert.equal(overview.revision,0);
    assert.equal(page.snapshot,overview.snapshot);
    assert.equal(overview.pptx.slides.total,count);
    assert.equal(overview.pptx.slides.items[0].slideId,first.id);
    assert.equal(page.pptx.slide.slideId,first.id);
    assert.equal(page.pptx.slide.sourcePart,first.partPath);
    assert.ok(doc.preflight(hide(first)).changed);
    assert.equal(slides.length,count);
    assert.equal(new Set(slides.map(s => s.id)).size,count);
    assert.equal(new Set(slides.map(s => s.partPath)).size,count);
    const seen = new WeakSet(), identifiers = new Set();
    function visit(value) {
      if (!value || typeof value !== 'object' || seen.has(value) || ArrayBuffer.isView(value)) return;
      seen.add(value);
      if (typeof value.meta?.nodeId === 'string') identifiers.add(value.meta.nodeId);
      for (const child of Object.values(value)) visit(child);
    }
    visit(initial.presentation);
    assert.ok(identifiers.size >= count+slides.reduce((n,s) => n+s.elements.length,0));
    Object.assign(source.record,{count,first:first.partPath,last:slides.at(-1).partPath,identifiers:identifiers.size,
      order:sha256(JSON.stringify(slides.map(s => [s.id,s.partPath])))});
    if (code.startsWith('B')) {
      assert.equal(first.partPath,'ppt/slides/slide2.xml');
      assert.equal(slides.at(-1).partPath,'ppt/slides/slide1.xml');
      return;
    }
    if (code==='P085') {
      // Two physical pieces contribute to one logical slide part.
      const physical = [];
      const archive = unpack(source.bytes,entry => physical.push(entry.part));
      const container = {logical:archive.size,physical:physical.length};
      assert.deepEqual(container,{logical:39,physical:40});
      assert.deepEqual([...new Set(physical)].sort(),[...archive.keys()].sort());
      source.record.container = container;
    }
    if (code==='P115') assert.equal(first.partPath,'ppt/slides/slide1.xml');
    if (['P046','P115'].includes(code)) {
      const unchanged = () => {
        assert.equal(doc.ast(),initial);
        assert.equal(sha256(doc.serialize()),source.record.digest);
        assert.equal(doc.lastCompilation().regeneratedCount,0);
        assert.equal(doc.state().dirty,false);
      };
      unchanged();
      assert.equal(doc.apply(hide(first,!!first.hidden)).changed,false);
      unchanged();
      assert.ok(doc.apply(hide(first)).changed && doc.undo());
      unchanged();
    }
    // P126 contains only two drawings with model posters. Exercise the named
    // first drawing instead of assuming every slide contains a text shape.
    const eligible = code==='P126' ? s => s.type==='image' && s.id==='87' && !s.locks?.noSelect : selectable;
    const slide = slides.find(slide => slide.elements.some(eligible)), target = slide.elements.find(eligible);
    const states = [initial];
    for (let n=1; n<=20; n++) {
      assert.ok(doc.apply(name(slide,target,'History '+n)).changed);
      const live = doc.ast();
      assert.equal(live.presentation.slides.find(s => s.id === slide.id).elements.find(s => s.id===target.id).name,'History '+n);
      states.push(live);
      assert.equal(doc.retainedState().history,n);
      if (n === 1 || n === 20) {
        assert.ok(doc.undo());
        assert.equal(doc.ast(),states[n-1]);
        assert.ok(doc.redo());
        assert.equal(doc.ast(),live);
      }
    }
    for (const previous of states.slice(0,-1).reverse()) {
      assert.ok(doc.undo());
      assert.equal(doc.ast(),previous);
    }
    assert.ok(!doc.state().dirty && !doc.state().canUndo);
    assert.equal(sha256(doc.serialize()),source.record.digest);
    source.record.history = 20;
  } finally { close(doc) }
});

for (const code of ['B30','B100','B300','P115','P137','P138']) {
  const shared = code==='P137' || code==='P138';
  const labels = shared ? ['shared'] : code==='P115' ? ['visibility'] : ['visibility','name'];
  for (const label of labels) test(code+' | full and incremental '+label+' edits preserve the same logical parts', async () => {
    const input = fixture(code);
    let expected;
    for (const mode of archiveModes) {
      const doc = open(input.file,input.bytes);
      try {
        const {slides} = doc.ast().presentation, first = slides[0];
        const command = shared ? {kind:'presentation.setEmbeddedWorkbookCells',slideId:slides[1].id,shapeId:chart(slides[1]).id,
          dataScope:'shared',changes:[{sheet:'Chart Data',cell:'B2',expected:42,value:97}]}
          : label==='name' ? name(first,first.elements.find(selectable),'Engine trial') : hide(first);
        const check = session => {
          const actual = session.ast().presentation.slides;
          assert.equal(actual.length,slides.length);
          if (shared) {
            const pair = [chart(actual[1]),chart(actual[2])];
            for (const item of pair) {
              assert.equal(item.series[0].values[0],97);
              assert.equal(item.workbookAst.sheets[0].cells.B2.value,97);
              assert.equal(item.sourceWorkbook.partPath,pair[0].sourceWorkbook.partPath);
            }
            assert.equal(pair[0].partPath===pair[1].partPath,code==='P137');
            return [...new Set([pair[0].sourceWorkbook.partPath,...pair.map(s => s.partPath)])].sort();
          }
          if (label==='name') assert.equal(actual[0].elements.find(s => s.id===command.shapeId).name,command.name);
          else assert.equal(actual[0].hidden,command.hidden);
          return [first.partPath];
        };
        assert.ok(doc.apply(command,{baseRevision:0}).changed);
        const parts = check(doc);
        const live = doc.ast().presentation.slides;
        assert.deepEqual(slides.flatMap((s,i) => s===live[i] ? [] : [i]),shared ? [1,2] : [0]);
        const saved = publish(doc,input,label,mode);
        assert.deepEqual(saved.changed,parts);
        if (shared) await checkEmbeddedCells(saved.archive.get(chart(live[1]).sourceWorkbook.partPath),'Chart Data',{B2:97});
        expected ??= saved.parts;
        assert.deepEqual(saved.parts,expected);
        const copy = open(input.file,saved.bytes);
        try { assert.deepEqual(check(copy),parts) } finally { close(copy) }
      } finally { close(doc) }
    }
  });
}

for (const count of [30,100,300]) test('B'+count+' | cumulative visible edits and font replacement', () => {
  const source = fixture('B'+count), doc = open(source.file,source.bytes);
  try {
    const slides = doc.ast().presentation.slides;
    const edits = [0,Math.floor(count/2),count-1].map(i => hide(slides[i]));
    edits.push({kind:'presentation.replacePresentationFonts',from:'Arial',to:'Georgia'});
    const visibility = new Map();
    for (const [i,command] of edits.entries()) {
      assert.ok(doc.apply(command,{baseRevision:doc.state().revision}).changed);
      if (command.slideId) visibility.set(command.slideId,command.hidden);
      const {bytes,changed} = publish(doc,source,'step-'+(i+1),'incremental');
      if (command.slideId) assert.deepEqual(changed,slides.filter(s => visibility.has(s.id)).map(s => s.partPath).sort());
      else assert.ok(slides.every(slide => changed.includes(slide.partPath)));
      assert.ok(!changed.some(part => part.endsWith('.rels') || part.startsWith('ppt/media/')));
      const cold = open(source.file,bytes);
      try {
        const ast = cold.ast(), saved = ast.presentation.slides;
        assert.equal(saved.length,count);
        for (const [index,s] of saved.entries()) {
          assert.equal(s.id,slides[index].id);
          assert.equal(!!s.hidden,visibility.get(s.id) ?? !!slides[index].hidden);
          const faces = ast.typefacesByPart[s.partPath];
          assert.equal(faces.includes('Arial'),!!command.slideId);
          if (!command.slideId) assert.ok(faces.includes('Georgia'));
        }
      } finally { close(cold) }
    }
  } finally { close(doc) }
});

for (const code of ['P101','P123']) test(code+' | media bytes survive playback or geometry edits', () => {
  const source = fixture(code), doc = open(source.file,source.bytes);
  try {
    const original = assets(doc);
    assert.ok(original.length);
    assert.deepEqual(assets(doc),original);
    const first = doc.ast().presentation.slides[0], video = first.elements.find(shape => shape.type==='video');
    const bounds = {...video.bounds,x:video.bounds.x+12700};
    const command = code==='P101' ? {kind:'presentation.setShapeTransform',slideId:first.id,shapeId:video.id,bounds}
      : {kind:'presentation.setSlideTransition',slideId:first.id,transition:{advanceAfterMs:4300},patch:true};
    applyWithHistory(doc,command);
    const {bytes,changed} = publish(doc,source,'playback','incremental');
    assert.deepEqual(changed,[first.partPath]);
    const cold = open(source.file,bytes);
    try {
      for (const current of [doc,cold]) {
        const page = current.ast().presentation.slides[0];
        assert.deepEqual(page.elements.find(shape => shape.id===video.id).bounds,code==='P101'?bounds:video.bounds);
        assert.equal(page.transition?.advanceAfterMs,code==='P123'?4300:first.transition?.advanceAfterMs);
        assert.deepEqual(assets(current),original);
      }
    } finally { close(cold) }
    source.record.media = original;
  } finally { close(doc) }
});

for (const [code,suffix] of [['P151','dangling-slide-target'],['P153','truncated-package']]) {
  test(code+' | parse failure has an actionable location and the next valid document still opens', () => {
    const file = 'regressions/parser-source/pptx-36-'+suffix+'.pptx', damaged = read(file), before = sha256(damaged);
    const valid = fixture('P046');
    for (const collect of [false,true]) {
      assert.throws(() => open(file,damaged),error => {
        assert.equal(error.name,'PptxParseError');
        const {code:reason,location} = error.diagnostic;
        if (code==='P151') {
          assert.equal(reason,'broken-relationship');
          assert.equal(location.partPath,'package/dispatch.xml');
          assert.equal(location.target,'./hall/missing.xml');
          assert.ok(location.relationshipId);
        } else {
          assert.equal(reason,'invalid-archive');
          assert.equal(location.byteEnd,damaged.length);
          assert.ok(location.byteStart>=0 && location.byteStart<location.byteEnd);
        }
        report.rejections.push({code,collect,before,reason,location});
        return true;
      });
      if (collect) global.gc();
      const next = open(valid.file,valid.bytes);
      try {
        assert.equal(next.ast().presentation.slides.length,12);
        assert.equal(sha256(next.serialize()),valid.record.digest);
      } finally { close(next) }
      assert.equal(sha256(damaged),before);
      assert.equal(sha256(valid.bytes),valid.record.digest);
    }
    assert.equal(sha256(read(file)),before);
  });
}

test('P047 | repeat and evict transform previews without altering the AST or history', () => {
  const file = slideSamples.P047, input = read(file);
  for (const differentFirst of [false,true]) {
    const doc = open(file,input);
    try {
      const {bounds} = doc.ast().presentation.slides[2].elements.find(s => s.id==='8');
      const move = x => ({kind:'presentation.setShapeTransform',slideId:'258',shapeId:'8',bounds:{...bounds,x}});
      const initial = Object.freeze(move(12700));
      function receipts(label,commands) {
        const ast = doc.ast(), state = doc.state();
        const replies = commands.map(command => doc.preflight(command));
        assert.ok(replies.every(value => value.changed && value.baseRevision===state.revision && Object.isFrozen(value)));
        assert.equal(doc.ast(),ast);
        assert.deepEqual(doc.state(),state);
        const distinct = new Set(replies).size;
        assert.equal(distinct,label==='same' ? 1 : replies.length);
        report.previews.push({differentFirst,label,revision:state.revision,count:commands.length,distinct,
          hash:sha256(JSON.stringify(replies))});
        return replies[0];
      }
      const first = receipts('first',[initial]);
      const same = () => receipts('same',Array.from({length:80},() => structuredClone(initial)));
      if (!differentFirst) assert.equal(same(),first);
      receipts('different',Array.from({length:80},(_,i) => move(12701+i)));
      const evicted = receipts('again',[initial]);
      assert.deepEqual(evicted,first);
      assert.notEqual(evicted,first);
      if (differentFirst) assert.equal(same(),evicted);
      assert.ok(doc.apply(hide(doc.ast().presentation.slides[0])).changed);
      const edited = receipts('edited',[initial]);
      assert.ok(doc.undo());
      const undone = receipts('undo',[initial]);
      assert.ok(doc.redo());
      const redone = receipts('redo',[initial]);
      assert.equal(new Set([evicted,edited,undone,redone]).size,4);
      assert.throws(() => doc.preflight(initial,{baseRevision:0}),/stale/u);
    } finally { close(doc) }
  }
});
