// Use the accepted X specimens from the declaration suite as real inputs.
// The original sample and the adjacent edit are both checked separately.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readArchiveText, writeArchiveText, readOoxmlArchive, writeOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml, serializeOoxmlXml } = await load('document/dist/opc/ooxml/xmlAst.js');
const { validateOoxmlSchema } = await load('document/dist/opc/ooxml/schemaValidation.js');
const { validatePptxLexical } = await load('growth.document.pptx/dist/engine/pptxRuntime/presentation/schemaReport.js');
const project = resolve(process.argv[2] ?? 'dist/test-results/pptx-standards/pml-shared');
const output = join(project,'targets');
mkdirSync(output,{recursive:true});
const sha = data => createHash('sha256').update(data).digest('hex');
const get = (node,name) => getOoxmlAttribute(node,'',name);
const plans = readdirSync(join(project,'plans')).filter(f=>/^P[89]\d+\.json$/u.test(f)).sort()
  .map(file => JSON.parse(readFileSync(join(project,'plans',file),'utf8')));
assert.equal(plans.length,107);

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
  const host = witness.path.reduce((current,index)=>childOoxmlElements(current)[index],root);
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
    case 'PM-058':
      return retained(cmd('setSlideHidden',{...where,hidden:!slide.hidden}));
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

// Bring the known test verifier into a Transitional fixture in order to
// exercise the portable, writable path alongside the unsupported legacy case.
function withPortableVerifier(original,part) {
  const entries = readOoxmlArchive(original);
  const strict = readOoxmlArchive(readFileSync(join(project,'input','X324.pptx')));
  const verifier = archive => {
    const xml = parseOoxmlXml(readArchiveText(archive,part),part);
    const root = childOoxmlElements(xml)[0];
    return [xml,childOoxmlElements(root,root.name.namespaceUri,'modifyVerifier')[0]];
  };
  const [xml,target] = verifier(entries);
  const [,source] = verifier(strict);
  target.attributes = source.attributes.map(a=>({...a}));
  writeArchiveText(entries,part,serializeOoxmlXml(xml));
  return writeOoxmlArchive(entries);
}

for (const plan of plans) test('Target ' + plan.witnesses[0].declaration + ' ' + plan.file.case,()=>{
  const witness = plan.witnesses[0];
  const source = join(project,'input',plan.file.name);
  const original = readFileSync(source);
  assert.equal(sha(original),plan.file.sha256);
  let data = original;
  if (plan.file.locked && witness.family==='T') {
    const legacy = createPptxDocumentSession(source,original);
    try { assert.throws(()=>legacy.assertEditable()); } finally {legacy.close()}
    data = withPortableVerifier(original,witness.part);
  }
  const archive = readOoxmlArchive(data);
  const doc = createPptxDocumentSession(source,data);
  const {action,scope,target,setup} = commandFor(doc.ast().presentation,witness,archive);
  const fixturePassword = 'Mokrew 口令🧪 sample';
  const result = {id:witness.declaration,case:plan.file.case,input:sha(data),scope,target,action,setup,writes:[]};
  try {
    if (plan.file.locked) {
      assert.throws(()=>doc.assertEditable());
      assert.throws(()=>doc.assertEditable(fixturePassword+'x'));
      doc.assertEditable(fixturePassword);
    }
    for (const command of setup ?? []) assert.equal(doc.apply(command).changed,true);
    const inspect = () => action.kind === 'presentation.replacePresentationFonts'
      ? doc.ast().typefacesByPart[target].includes(action.to) : undefined;
    const initialFont = inspect();
    const initial = doc.ast().presentation;
    assert.equal(doc.apply(action).changed,true);
    const staged = doc.ast().presentation;
    assert.ok(doc.undo());
    assert.deepEqual(doc.ast().presentation,initial);
    assert.ok(doc.redo());
    assert.deepEqual(doc.ast().presentation,staged);
    assert.equal(doc.state().legacyFallbackCount,0);
    result.before = initialFont ?? projection(initial,action);
    result.after = inspect() ?? projection(staged,action);
    assert.notDeepEqual(result.before,result.after);
    for (const archiveMode of ['incremental','full']) {
      const file = plan.file.case + '-target-' + archiveMode + '.pptx';
      const path = join(output,file);
      writeFileSync(path,doc.serialize({archiveMode}));
      const bytes = readFileSync(path);
      const saved = readOoxmlArchive(bytes);
      assert.notDeepEqual(saved.get(target),archive.get(target));
      if (target !== witness.part) assert.deepEqual(saved.get(witness.part),archive.get(witness.part));
      const cold = createPptxDocumentSession(path,bytes);
      try {
        if (plan.file.locked) {
          assert.throws(()=>cold.assertEditable());
          cold.assertEditable(fixturePassword);
        }
        const observed = action.kind === 'presentation.replacePresentationFonts'
          ? cold.ast().typefacesByPart[target].includes(action.to) : projection(cold.ast().presentation,action);
        assert.deepEqual(observed,result.after);
        const parts = [...new Set([target,witness.part])];
        const schema = validateOoxmlSchema(saved,parts.map(path=>({path,contentType:'application/xml'})),
          witness.family==='S'?'strict':'transitional',undefined,{validateLexical:validatePptxLexical});
        assert.equal(schema.checkedParts,parts.length);
        assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
        result.writes.push({file,sha256:sha(bytes),parts});
      } finally {cold.close()}
    }
  } finally {doc.close()}
  writeFileSync(join(output,plan.file.case + '.json'),JSON.stringify(result)+'\n');
});
