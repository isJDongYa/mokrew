// MS-PPTX §§2.2.1, 2.3, 2.4, 2.6. Test file semantics independently of
// whether a slideshow player implements a visual effect or uses its fallback.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR, '__echoink_document_fixtures__/pptx'));
const out = resolve(process.argv[3] ?? 'dist/test-results/pptx-office-transitions');
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
const { createPptxDocumentSession: open } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const input = 'regressions/xsd-vendor-transitions/ms-pptx-transition-attributes.pptx';
const witness = JSON.parse(readFileSync(join(fixtures, input.replace('.pptx', '.json'))));
const source = readFileSync(join(fixtures, input));
assert.equal(sha(source), witness.sha256);
mkdirSync(out, { recursive: true });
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
  return doc.preview({ view:'pptx-agent-ast', selector:{ scope:'timing', page, detail:true, limit:100 } }).pptx;
}

test('Office source declarations in the authored compatibility branches', () => {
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
    const bytes = name===input ? source : readFileSync(join(fixtures,name));
    const original = readOoxmlArchive(bytes);
    const doc = open(name,bytes);
    const owner = doc.ast().presentation.slides[page-1];
    const fallback = owner.transitionFallback;
    const summary = {key,type,name,page,part:owner.partPath,sha256:sha(bytes),fallback,invalid:[],outputs:[]};
    const command = transition => ({kind:'presentation.setSlideTransition', slideId:owner.id, patch:true, transition});
    function change(transition) {
      const before = doc.ast();
      assert.equal(doc.apply(command(transition)).changed,true);
      const live = doc.ast();
      assert.ok(doc.undo());
      assert.equal(doc.ast(),before);
      assert.ok(doc.redo());
      assert.equal(doc.ast(),live);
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
        for (const match of agent.transitionPlayback.matches.items) {
          const a = previous.elements.find(element=>element.id===match.from);
          const b = active.elements.find(element=>element.id===match.to);
          assert.ok(a && b);
          if (match.length===undefined) assert.deepEqual([a.type,a.name],[b.type,b.name]);
          else assert.equal(a.text.slice(match.sourceStart,match.sourceStart+match.length),b.text.slice(match.targetStart,match.targetStart+match.length));
        }
      }
      for (const archiveMode of ['incremental','full']) {
        const file = key+'-'+label+'-'+archiveMode+'.pptx';
        const path = join(out,file);
        writeFileSync(path,doc.serialize({archiveMode}));
        const saved = readFileSync(path);
        const pieces = readOoxmlArchive(saved);
        assert.equal(pieces.size,original.size);
        for (const [path,data] of original) if (path!==owner.partPath) assert.deepEqual(pieces.get(path),data,path);
        const cold = open(path,saved);
        try {
          const result = read(cold,page);
          assert.deepEqual(result.transition,agent.transition);
          assert.deepEqual(result.transitionFallback,agent.transitionFallback);
          assert.deepEqual(result.transitionPlayback,agent.transitionPlayback);
          for (const edition of ['ecma-2016','iso-2026']) {
            const schema = await cold.validateSchema({part:owner.partPath,edition});
            assert.equal(schema.invalidParts,0);
            assert.equal(schema.checkedParts,1);
          }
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
      assert.equal(doc.state().legacyFallbackCount,0);
      assert.equal(sha(readFileSync(join(fixtures,name))),summary.sha256);
    } finally { doc.close() }
    writeFileSync(join(out,key+'.json'),JSON.stringify(summary)+'\n');
  });
}

test('PowerPoint EntryEffect probe table on the unwrapped first slide', () => {
  const name = 'vendor-interop/powerpoint/slide-transition.pptx';
  const table = readFileSync(join(fixtures,name.replace('.pptx','.oracle.json')));
  const oracle = JSON.parse(table);
  const source = readFileSync(join(fixtures,name));
  assert.equal(sha(source),oracle.sha256);
  const rows = oracle.entryEffectTable.filter(row => row.modernOnly);
  const summary = {name,sha256:sha(source),oracle:sha(table),rows:[]};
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
      assert.equal(doc.apply(command).changed,true);
      const active = read(doc,1);
      assert.deepEqual(active.transition,{...transition,speed:'fast',advanceOnClick:true});
      assert.deepEqual(active.transitionFallback,first.transition);
      assert.ok(doc.undo());
      assert.strictEqual(doc.ast(),initial);
      assert.ok(doc.redo());
      const writes = [];
      for (const archiveMode of ['incremental','full']) {
        const file = key+'-entry-'+entryEffect+'-'+archiveMode+'.pptx';
        const path = join(out,file);
        writeFileSync(path,doc.serialize({archiveMode}));
        const saved = readFileSync(path);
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
    assert.equal(doc.state().legacyFallbackCount,0);
    assert.equal(new Set(summary.rows.map(row=>row.key)).size,list.length);
  } finally { doc.close() }
  writeFileSync(join(out,'entry-effects.json'),JSON.stringify(summary)+'\n');
});
