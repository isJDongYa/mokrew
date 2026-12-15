// Consume the original ProcessContent cases and the authored media-bookmark
// files from check-pptx-compatibility-edit.mjs. Keep both savepoints per generation.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { PPTX_EDITABLE_ANIMATIONS } = await load('growth.document.pptx/dist/engine/pptxRuntime/presentation/editorConstants.js');
const { OOXML_NAMESPACE: ns, SUPPORTED_PPTX_NAMESPACES } = await load('document/dist/opc/ooxml/namespaces.js');
const { parseOoxmlXml, findOoxmlElements, getOoxmlAttribute } = await load('document/dist/opc/ooxml/xmlAst.js');
const { processMarkupCompatibility } = await load('document/dist/opc/ooxml/mce.js');
const input = resolve(process.argv[2] ?? 'dist/test-results/pptx-compatibility-edit');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-compatibility-generations');
const part = 'ppt/slides/slide1.xml';
const base = new Set([...SUPPORTED_PPTX_NAMESPACES].filter(uri => uri !== ns.powerpoint2010));
const attr = (node,key) => getOoxmlAttribute(node,'',key);
const sha = value => createHash('sha256').update(value).digest('hex');
const hashes = bytes => Object.fromEntries(Object.entries(unzipSync(bytes)).map(([key,value]) => [key,sha(value)]));
const open = path => createPptxDocumentSession(path,readFileSync(path));
const first = session => session.ast().presentation.slides[0];
mkdirSync(output,{ recursive:true });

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

async function checkFile(label,doc) {
  const source = join(input,label + '.pptx');
  const initial = readFileSync(source);
  const result = { label,input:sha(initial),part,changes:[] };
  let oldHashes = hashes(initial);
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
        path = join(output,file);
        writeFileSync(path,bytes);
        const cold = open(path);
        try {
          assert.deepEqual(check(cold,doc,value),ids);
          const schema = await cold.validateSchema({part});
          assert.equal(schema.checkedParts,1);
          assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
          assert.equal(sha(cold.save()),sha(bytes));
        } finally { cold.close(); }
        result.changes.push({file,delay:value,before:oldHashes[part],after:next[part],output:sha(bytes)});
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
      assert.equal(session.state().legacyFallbackCount,0);
    } finally { session.close(); }
  }
  assert.equal(sha(readFileSync(source)),result.input);
  writeFileSync(join(output,label + '.json'),JSON.stringify(result,null,2) + '\n');
}

for (const [family,pml] of [['S',ns.strictPresentationml],['T',ns.presentationml]]) {
  for (const variant of ['wrap','nested']) {
    const label = variant + '-' + family + '-original';
    test('IO-10 ' + label,() => checkFile(label,{pml,nested:variant === 'nested'}));
  }
}
for (const preset of Object.keys(PPTX_EDITABLE_ANIMATIONS)) {
  const label = 'bookmark-' + preset + '-full';
  test('IO-10 ' + label,() => checkFile(label,{preset,pml:ns.presentationml}));
}
