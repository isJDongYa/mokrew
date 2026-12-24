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
// Verify authored transition choices and the fallback projected by each saved slide.
import assert from 'node:assert/strict';
import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { after, test } from 'node:test';
import { buildId, documentSamples, installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { applyWithHistory, archiveModes, validateParts, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2],'Pass the directory containing the transition sample and its static table');
const controls=resolve(process.argv[2]);
const { fixtures, sample, output }=documentSamples('pptx','transition-variants');
const out=mkdtempSync(join(output,'run-'));
const { createPptxDocumentSession:open }=await session();
const { readOoxmlArchive }=await installed('document/dist/opc/opc/package.js');
const folder='regressions/xsd-vendor-transitions';
const names=readdirSync(join(fixtures,folder)).filter(name=>name.endsWith('-transition-attributes.pptx'));
assert.equal(names.length,1);
const input=join(folder,names[0]);
const witness=JSON.parse(sample(input.replace('.pptx','.json')));
const source=sample(input);
assert.equal(sha(source),witness.sha256);
const directions = values => values.split(' ').map(direction => ({ direction }));
const lr = directions('l r'), side = directions('l d r u'), orient = directions('horz vert');
const io = directions('in out');
const presets = 'fallOver drape curtains wind prestige fracture crush peelOff pageCurlDouble pageCurlSingle airplane origami';
const list = [
  [3,'conveyor',lr], [7,'doors',orient], [9,'ferris',lr], [10,'flash',[{}]], [11,'flip',lr],
  [12,'flythrough',[{ direction:'out', hasBounce:true },{ direction:'in', hasBounce:false }], { hasBounce:1 }],
  [13,'gallery',lr], [14,'glitter',side.map((opt,i) => ({ ...opt, pattern:i%2 ? 'diamond':'hexagon' })),{ pattern:'strip' }],
  [15,'honeycomb',[{}]], [21,'pan',side],
  [22,'prism',side.map((opt,i) => ({ ...opt, isContent:i<2, isInverted:i%2===0 })), { isContent:'1' }],
  [23,'reveal',[{direction:'r',throughBlack:false},{direction:'l',throughBlack:true}], { throughBlack:'yes' }],
  [24,'ripple',directions('center lu ru ld rd')],
  [28,'shred',[{direction:'in',pattern:'strip'},{direction:'out',pattern:'rectangle'}],{ pattern:'hexagon' }],
  [29,'switch',lr], [30,'vortex',side], [31,'warp',io],
  [32,'wheelReverse',[0,1,8,4294967295].map(spokes => ({spokes})),{ spokes:4294967296 }],
  [33,'window',orient],
  [43,'prstTrans',presets.split(' ').map((preset,i) => ({ preset, invX:i%2===0, invY:i%3===0 })),{ preset:'missing' }],
  [47,'morph',['byObject','byChar','byWord'].map(morphOption => ({morphOption})),{ morphOption:'byLine' }],
];

function read(doc, page) {
  const select=(offset,snapshot)=>doc.preview({
    view:'pptx-agent-ast', selector:{scope:'timing',page,detail:true,offset,limit:100,snapshot},
  });
  const first=select(0);
  const plan=first.pptx.transitionPlayback;
  if (!plan || plan.matches.items.length===plan.matches.total) return first.pptx;
  const items=[...plan.matches.items];
  assert.ok(first.snapshot);
  while (items.length<plan.matches.total) {
    const next=select(items.length,first.snapshot);
    assert.equal(next.snapshot,first.snapshot);
    const block=next.pptx.transitionPlayback.matches;
    assert.equal(block.offset,items.length);
    assert.equal(block.total,plan.matches.total);
    assert.ok(block.items.length);
    items.push(...block.items);
  }
  assert.equal(items.length,plan.matches.total);
  return {...first.pptx,transitionPlayback:{...plan,matches:{items,total:items.length,offset:0}}};
}

test('Source declarations in the authored compatibility branches', () => {
  const doc = open(input, source);
  try {
    for (const {page,choices:[choice],fallback} of witness.slides) {
      const current = read(doc,page);
      assert.equal(current.transition.type, choice.owner);
      assert.equal(current.transitionFallback.type, fallback.type);
      assert.equal(current.transitionFallback.speed, 'med');
      for (const [key, value] of Object.entries(choice.attributes)) {
        const field = ({dir:'direction',option:'morphOption',thruBlk:'throughBlack',prst:'preset'})[key] ?? key;
        const expected = ['true','1'].includes(value) ? true : ['false','0'].includes(value) ? false : value;
        assert.equal(current.transition[field],expected);
      }
      const unit = /ms$/.test(choice.durationLiteral) ? 1 : /s$/.test(choice.durationLiteral) ? 1000 : 1;
      assert.equal(current.effectiveDurationMs, Number.parseFloat(choice.durationLiteral)*unit);
    }
  } finally { doc.close() }
});

for (const [index,type,variants,badOption] of list) {
  const key = 'MX-'+String(index).padStart(3,'0');
  test(key+' '+type, async () => {
    const name = type==='morph' ? 'pptx-47-transition-directions-and-morph.pptx' : input;
    const page = type==='morph' || type==='ripple' ? 3 : 2;
    const bytes = name===input ? source : sample(name);
    const original = readOoxmlArchive(bytes);
    const doc = open(name,bytes);
    const owner = doc.ast().presentation.slides[page-1];
    const fallback = owner.transitionFallback;
    const summary = {key,type,name,page,part:owner.partPath,sha256:sha(bytes),fallback,invalid:[],outputs:[]};
    const command = transition => ({kind:'presentation.setSlideTransition', slideId:owner.id, patch:true, transition});
    function change(transition) {
      applyWithHistory(doc,command(transition));
      assert.equal(doc.apply(command(transition)).changed,false);
    }
    async function save(label) {
      const active = doc.ast().presentation.slides[page-1];
      const agent = read(doc,page);
      assert.deepEqual(agent.transition,active.transition);
      assert.deepEqual(agent.transitionFallback,active.transitionFallback);
      assert.equal(agent.transitionPlayback.writable,true);
      if (active.transition.type==='morph') {
        const count = ({byWord:48,byChar:223,byObject:10})[active.transition.morphOption];
        assert.equal(agent.transitionPlayback.matches.total,count);
        const previous = doc.ast().presentation.slides[page-2];
        const {items:matches}=agent.transitionPlayback.matches;
        assert.equal(matches.length,count);
        for (const match of matches) {
          const a = previous.elements.find(element=>element.id===match.from);
          const b = active.elements.find(element=>element.id===match.to);
          assert.ok(a && b);
          if (match.length===undefined) assert.deepEqual([a.type,a.name],[b.type,b.name]);
          else assert.equal(a.text.slice(match.sourceStart,match.sourceStart+match.length),b.text.slice(match.targetStart,match.targetStart+match.length));
        }
      }
      for (const archiveMode of archiveModes) {
        const file = key+'-'+label+'-'+archiveMode+'.pptx';
        const path = join(out,file);
        const saved=writeCopy(doc,path,archiveMode,owner.partPath);
        const pieces = readOoxmlArchive(saved);
        assert.equal(pieces.size,original.size);
        for (const [path,data] of original) if (path!==owner.partPath) assert.deepEqual(pieces.get(path),data,path);
        const cold = open(path,saved);
        try {
          const result = read(cold,page);
          assert.deepEqual(result.transition,agent.transition);
          assert.deepEqual(result.transitionFallback,agent.transitionFallback);
          assert.deepEqual(result.transitionPlayback,agent.transitionPlayback);
          await validateParts(cold,owner.partPath);
          const {mode,matches} = result.transitionPlayback;
          summary.outputs.push({label,file,sha256:sha(saved),transition:result.transition,
            fallback:result.transitionFallback,mode,matches:matches.total});
        } finally { cold.close() }
      }
    }
    try {
      for (const invalid of [{ direction:'invalid' },{orientation:'vert'},badOption].filter(Boolean)) {
        const before = doc.ast();
        assert.throws(()=>doc.apply(command({type,...variants[0],...invalid})));
        assert.equal(doc.ast(),before);
        summary.invalid.push(invalid);
      }
      for (const [i,options] of variants.entries()) {
        const next = { type, ...options, durationMs:1000+i };
        change(next);
        const slide = doc.ast().presentation.slides[page-1];
        assert.deepEqual(slide.transition, { ...next, speed:owner.transition.speed, advanceOnClick:owner.transition.advanceOnClick });
        assert.deepEqual(slide.transitionFallback,fallback);
        await save(String(i));
      }
      change({type:'wipe',direction:'u'});
      const standard = doc.ast().presentation.slides[page-1].transition;
      assert.deepEqual(standard,{ type:'wipe', direction:'u', durationMs:999+variants.length,
        speed:owner.transition.speed, advanceOnClick:owner.transition.advanceOnClick });
      await save('replaced');
      assert.equal(sha(sample(name)),summary.sha256);
    } finally { doc.close() }
    writeFileSync(join(out,key+'.json'),JSON.stringify(summary)+'\n');
  });
}

test('Static entry effects replace the unwrapped first slide transition',()=>{
  const name='slide-transition.pptx';
  const table=readFileSync(join(controls,'slide-transition.oracle.json'));
  const oracle = JSON.parse(table);
  const source = readFileSync(join(controls,name));
  assert.equal(sha(source),oracle.sha256);
  const rows = oracle.entryEffectTable.filter(row => row.modernOnly);
  assert.equal(rows.length,95);
  const summary = {name,build:buildId(),sha256:sha(source),oracle:sha(table),rows:[]};
  const doc = open(name,source);
  const initial = doc.ast(), first = initial.presentation.slides[0];
  assert.equal(first.transition.type,'fade');
  const archives = readOoxmlArchive(source);
  try {
    for (const {element,entryEffect,variant,ns} of rows) {
      assert.ok(['p14','p15','p159'].includes(ns));
      const index = list.find(row=>row[1]===element)[0];
      const key = 'MX-'+String(index).padStart(3,'0');
      const attrs = Object.fromEntries(Object.entries(variant).map(([key,value]) => [
        ({dir:'direction',option:'morphOption',thruBlk:'throughBlack',prst:'preset'})[key] ?? key,
        key==='spokes' ? Number(value) : value==='1' ? true : value==='0' ? false : value,
      ]));
      const transition = { type:element, ...attrs, durationMs:1250 };
      const command = {kind:'presentation.setSlideTransition',slideId:first.id,transition,patch:true};
      assert.ok(doc.preflight(command).changed);
      assert.equal(doc.ast(),initial);
      assert.equal(doc.apply(command).changed,true);
      const edited=doc.ast();
      const active = read(doc,1);
      assert.deepEqual(active.transition,{...transition,speed:'fast',advanceOnClick:true});
      assert.deepEqual(active.transitionFallback,first.transition);
      assert.ok(doc.undo());
      assert.strictEqual(doc.ast(),initial);
      assert.ok(doc.redo());
      assert.equal(doc.ast(),edited);
      const writes = [];
      for (const archiveMode of archiveModes) {
        const file = key+'-entry-'+entryEffect+'-'+archiveMode+'.pptx';
        const path = join(out,file);
        const saved=writeCopy(doc,path,archiveMode,first.partPath);
        const parts = readOoxmlArchive(saved);
        assert.equal(parts.size,archives.size);
        for (const [part,payload] of archives) if (part!==first.partPath) assert.deepEqual(parts.get(part),payload,part);
        const cold = open(path,saved);
        try {
          const result = read(cold,1);
          assert.deepEqual(result.transition,active.transition);
          assert.deepEqual(result.transitionFallback,first.transition);
          assert.equal(result.transitionPlayback.writable,true);
        } finally { cold.close() }
        writes.push({file,sha256:sha(saved)});
      }
      assert.ok(doc.undo());
      assert.strictEqual(doc.ast(),initial);
      summary.rows.push({key,entryEffect,ns,element,variant,writes});
    }
    assert.equal(new Set(summary.rows.map(row=>row.key)).size,list.length);
  } finally { doc.close() }
  assert.deepEqual(readFileSync(join(controls,name)),source);
  assert.deepEqual(readFileSync(join(controls,'slide-transition.oracle.json')),table);
  writeFileSync(join(out,'entry-effects.json'),JSON.stringify(summary)+'\n');
});

after(()=>verifyParts('transition-parts',[fixtures,controls,out]));
