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
// Run after check-pptx-pml-declarations.mjs with the same catalog and save directory.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { buildId, installed } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { open, readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
import { declarationSamples } from './pptx-checks/support/declaration-samples.mjs';
import { applyWithHistory, archiveModes, rejectEdit, validateParts, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { boundNode, checkProbes, preserveHosts } from './pptx-checks/support/typed-probes.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';
import './pptx-checks/timing-defaults.mjs';

const { readArchiveText } = await installed('document/dist/opc/opc/package.js');
const { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml } =
  await installed('document/dist/opc/ooxml/xmlAst.js');
const { directory, output, fixtures, sample, catalog } = declarationSamples('pml-targets');
const declarations = join(output, '..', 'pptx-pml-declarations');
const read = path => JSON.parse(readFileSync(path, 'utf8'));
const previous = read(join(declarations, 'catalogs.json'));
assert.equal(previous.build, buildId());
for (const file of ['声明与样例', '必填属性']) catalog(file);
assert.deepEqual(read(join(output, 'catalogs.json')), previous);
assert.equal(read(join(declarations, 'summary.json')).witnesses, 457);
const independent = mode => verifyParts('pml-target-parts', [mode, directory, fixtures, output]);
independent('plan');
const plans = read(join(output, 'cases.json'));
assert.equal(plans.length, 107);
const completed = new Set();
const get = (node, name) => getOoxmlAttribute(node, '', name);
function commandFor(model, witness, archive) {
  const {part, declaration:id} = witness;
  const actual = model.slides.find(s => s.partPath === part || s.notes?.partPath === part);
  const slide = actual ?? model.slides[0];
  const where = {slideId:slide.id};
  const text = '文稿 ' + id;
  const cmd = (kind,args) => ({kind:'presentation.' + kind,...args});
  const xml = parseOoxmlXml(readArchiveText(archive,part),part);
  const [root] = childOoxmlElements(xml);
  const ns = root.name.namespaceUri;
  const host = boundNode(xml, witness);
  const children = (node, tag) => findOoxmlElements(node,ns,tag);
  const deck = (action, target=part) => ({action,target,scope:'direct'});
  const retained = action => ({action,target:slide.partPath,scope:'preserve'});
  const neighbor = () => retained(cmd('setSlideMasterShapes',{...where,showMasterShapes:!slide.showMasterShapes}));
  switch (id) {
    case 'PM-015':
      return deck(cmd('addShape',{...where,shapeId:'90201',name:text,preset:'ellipse',
        bounds:{x:1100000,y:1300000,width:1000000,height:900000}}),slide.partPath);
    case 'PM-016':
    case 'PM-017':
      return deck(cmd('setSlideBackground',{...where,background:{color:'#348197'}}),slide.partPath);
    case 'PM-019': {
      const authorId = get(host,'authorId'), commentId = get(host,'idx');
      const page = model.slides.find(p => p.comments.some(c => c.id === commentId && c.authorId === authorId));
      return deck(cmd('updateComment',{slideId:page.id,commentId,authorId,text}));
    }
    case 'PM-023':
    case 'PM-083':
    case 'PM-084': {
      const page = model.slides.find(p => p.elements.some(e => e.type === 'shape'));
      const shape = page.elements.find(e => e.type === 'shape');
      return deck(cmd('setShapeName',{slideId:page.id,shapeId:shape.id,name:text}),page.partPath);
    }
    case 'PM-026': case 'PM-027': case 'PM-044': case 'PM-045': case 'PM-076': case 'PM-077': {
      const shapeId = get(children(host,'cNvPr')[0],'id');
      return deck(cmd('setShapeName',{...where,shapeId,name:text}));
    }
    case 'PM-046':
    case 'PM-047': {
      const page = model.slides.find(p => p.elements.some(e=>e.type === 'group'));
      if (page) return deck(cmd('setShapeName',{slideId:page.id,shapeId:page.elements.find(e=>e.type==='group').id,name:text}),page.partPath);
      // The Strict fixture locks grouping on each original shape. Keep the
      // lock and group two newly inserted, editable objects on the page.
      const shapeIds = ['90001','90002'];
      const setup = shapeIds.map((shapeId,i)=>cmd('addShape',{...where,shapeId,name:text + '-' + i,
        preset:'rect',bounds:{x:1200000+i*1400000,y:1100000,width:1000000,height:650000}}));
      return {...deck(cmd('groupShapes',{...where,shapeIds,name:text}),slide.partPath),setup};
    }
    case 'PM-050': case 'PM-061': {
      const master = [...model.notesMasters,...model.handoutMasters].find(m=>m.partPath===part);
      const shape = master.elements.find(e=>e.placeholder?.type==='hdr') ?? master.elements.find(e=>e.placeholder);
      if (shape) return deck(cmd('setAuxiliaryMasterPlaceholder',{masterPartPath:part,shapeId:shape.id,bounds:{x:1016000,y:254000,width:2300000,height:500000}}));
      return deck(cmd('setHandoutLayout',{masterPartPath:part,count:4}));
    }
    case 'PM-064':
      return deck(cmd('setNotesText',{...where,paragraphs:[{runs:[{text}]}]}));
    case 'PM-079':
      return deck(cmd('setSlideSize',{width:10000000,height:7000000,type:'custom'}));
    case 'PM-080': case 'PM-087':
      return deck(cmd('setShowProperties',{mode:'kiosk',restartMilliseconds:12000}));
    case 'PM-089':
      return deck(cmd('setSlideHidden',{...where,hidden:!slide.hidden}));
    case 'PM-092':
      return deck(cmd('renameSlideLayout',{layoutPartPath:part,name:text}));
    case 'PM-095':
      return deck(cmd('setSlideMasterPreserve',{masterPartPath:part,preserve:!model.masters.find(m=>m.partPath===part).preserve}));
    case 'PM-060': case 'PM-072': case 'PM-161':
      return {action:cmd('setViewProperties',{showGuides:!model.viewProperties.showGuides}),target:part,
        scope:id === 'PM-161' ? 'direct' : 'same-part'};
    case 'PM-098':
      return deck(cmd('replacePresentationFonts',{from:'+mj-lt',to:'Verdana'}));
  }
  if (['PM-018','PM-116','PM-118','PM-123'].includes(id)) {
    const shape = slide.elements.find(e=>e.type === 'shape' && e.text);
    const options = id === 'PM-116' ? {preset:'change-fill-color',color:'#6A3F78'}
      : id === 'PM-118' ? {preset:'motion-path',motionPath:'M 0 0 L 0.16 0.07 E'}
        : {preset:'appear',paragraphBuild:'p'};
    return deck(cmd('addAnimation',{...where,shapeId:shape.id,trigger:'onClick',durationMs:745,...options}),slide.partPath);
  }
  if (['PM-067','PM-110','PM-120','PM-122','PM-124','PM-131','PM-132','PM-137','PM-145'].includes(id)) {
    // Walk toward the nearest enclosing behavior or object with a real
    // target. Copy the drawing through the normal command to carry nested
    // time nodes, builds and local identity references together.
    const chain = [root];
    for (const index of witness.path) chain.push(childOoxmlElements(chain.at(-1))[index]);
    let shapeId;
    for (const candidate of chain.reverse()) {
      if (id === 'PM-067' && candidate.name.localName !== 'graphicFrame') continue;
      shapeId = id === 'PM-067' ? get(children(candidate,'cNvPr')[0],'id')
        : get(candidate,'spid') ?? get(children(candidate,'spTgt')[0],'spid');
      if (shapeId) break;
    }
    // A trigger can belong to a different drawing. Select the triggering
    // shapes alongside the target, leaving unrelated branches in place.
    const ids = new Set([shapeId]);
    for (const parent of chain.filter(node=>node.name.localName === 'cTn')) {
      for (const list of childOoxmlElements(parent).filter(node=>node.name.localName.endsWith('CondLst'))) {
        for (const trigger of children(list,'spTgt')) ids.add(get(trigger,'spid'));
      }
    }
    const owns = shape => ids.has(shape.id) || shape.children?.some(owns);
    const shapeIds = slide.elements.filter(owns).map(shape=>shape.id);
    assert.ok(shapeIds.length,id);
    return deck(cmd('duplicateShapes',{...where,shapeIds,dx:0,dy:0}),slide.partPath);
  }
  if (witness.xpath.includes('/p:timing')) {
    const effect = slide.animations.find(a=>a.id==='17') ?? slide.animations[0];
    const action = effect ? cmd('updateAnimation',{...where,animationId:effect.id,delayMs:423,durationMs:745})
      : cmd('addAnimation',{...where,shapeId:slide.elements.find(e=>e.type==='shape').id,preset:'fade',trigger:'onClick',durationMs:745});
    return {action,target:slide.partPath,scope:'timing'};
  }
  return neighbor();
}

function projection(model, action) {
  const page = model.slides.find(s=>s.id===action.slideId);
  switch (action.kind) {
    case 'presentation.updateComment': return page.comments.find(c=>c.id===action.commentId && c.authorId===action.authorId).text;
    case 'presentation.setSlideBackground': return page.directBackground;
    case 'presentation.duplicateShapes': case 'presentation.addShape': return page.elements.map(e=>e.id);
    case 'presentation.setShapeName': return page.elements.find(e=>e.id===action.shapeId)?.name;
    case 'presentation.groupShapes': return page.elements.find(e=>e.type==='group' && e.name===action.name)?.children.map(e=>e.id);
    case 'presentation.setHandoutLayout': return model.handoutMasters.find(m=>m.partPath===action.masterPartPath).elements.length;
    case 'presentation.setAuxiliaryMasterPlaceholder':
      return [...model.notesMasters,...model.handoutMasters].find(m=>m.partPath===action.masterPartPath).elements.find(e=>e.id===action.shapeId).bounds;
    case 'presentation.setNotesText': return page.notes?.text;
    case 'presentation.setSlideSize': return model.slideSize;
    case 'presentation.setShowProperties': return model.showProperties.mode;
    case 'presentation.setSlideHidden': return page.hidden;
    case 'presentation.renameSlideLayout': return model.layouts.find(l=>l.partPath===action.layoutPartPath).name;
    case 'presentation.setSlideMasterPreserve': return model.masters.find(m=>m.partPath===action.masterPartPath).preserve;
    case 'presentation.setViewProperties': return model.viewProperties.showGuides;
    case 'presentation.setSlideMasterShapes': return page.showMasterShapes;
    case 'presentation.addAnimation': return page.animations.map(a=>a.id);
    case 'presentation.updateAnimation': {
      const effect = page.animations.find(a=>a.id===action.animationId);
      return [effect.delayMs,effect.durationMs];
    }
    default: assert.fail(action.kind);
  }
}

function refused(bytes, file, witness) {
  const doc = open(file, bytes);
  try {
    const [slide] = doc.ast().presentation.slides;
    const change = { kind: 'presentation.setSlideHidden', slideId: slide.id, hidden: !slide.hidden };
    rejectEdit(doc, change, witness.family === 'S'
      ? error => error.code === 'pptx-modify-password-required'
      : /修改密码验证方式不受支持/u);
    assert.equal(doc.state().dirty, false);
    return { refused: true, preserved: [], writes: [] };
  } finally { doc.close() }
}

async function directed(bytes, file, archive, witness) {
  const doc = open(file, bytes);
  try {
    const { action, target, scope, setup = [] } = commandFor(doc.ast().presentation, witness, archive);
    for (const command of setup) applyWithHistory(doc, command);
    function inspect(session) {
      const ast = session.ast();
      return action.kind === 'presentation.replacePresentationFonts'
        ? ast.typefacesByPart[target].includes(action.to) : projection(ast.presentation, action);
    }
    const before = inspect(doc);
    applyWithHistory(doc, action);
    const after = inspect(doc);
    assert.notDeepEqual(before, after);
    const writes = [];
    for (const archiveMode of archiveModes) {
      const file = witness.case + '-target-' + archiveMode + '.pptx';
      const path = join(output, file);
      const saved = writeCopy(doc, path, archiveMode);
      const entries = readOoxmlArchive(saved);
      assert.notDeepEqual(entries.get(target), archive.get(target));
      if (target !== witness.part) assert.deepEqual(entries.get(witness.part), archive.get(witness.part));
      const cold = open(path, saved);
      try {
        assert.deepEqual(inspect(cold), after);
        const parts = [...new Set([target, witness.part])];
        const validation = await validateParts(cold, ...parts);
        writes.push({ file, sha256: sha256(saved), archiveMode, target, parts, validation });
      } finally { cold.close() }
    }
    return { action, setup, target, scope, before, after, writes };
  } finally { doc.close() }
}

for (const item of plans) {
  test([item.declaration, item.case, item.locked ? 'refused edit' : 'typed edit and preservation'].join(' '), async () => {
    const original = sample(item.original);
    assert.equal(sha256(original), item.originalHash);
    const file = item.locked ? join(fixtures, item.original) : join(declarations, item.file);
    const bytes = item.locked ? original : readFileSync(file);
    const hash = sha256(bytes);
    assert.equal(hash, item.hash);
    const result = { hash };
    if (item.locked) Object.assign(result, refused(bytes, file, item));
    else {
      const entries = readOoxmlArchive(bytes);
      result.probes = checkProbes(entries, item);
      result.preserved = await preserveHosts(bytes, [item.part], output, item.case);
      Object.assign(result, await directed(bytes, file, entries, item));
    }
    assert.equal(sha256(readFileSync(file)), hash);
    writeFileSync(join(output, item.case + '.json'), JSON.stringify(result) + '\n');
    completed.add(item.case);
  });
}

test('Independent checks on closed packages and timing defaults', () => {
  assert.equal(completed.size, plans.length);
  independent('verify');
});
