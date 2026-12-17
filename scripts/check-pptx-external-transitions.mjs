// Run against 23 External gallery choices plus the seven named variants on page 2.
// These are independent save/reopen witnesses, never inputs to the editor.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const input = resolve(process.argv[2]), output = resolve(process.argv[3]);
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession: open } = await import(pathToFileURL(join(runtime, 'session.js')));
const { readPptxAgentView } = await import(pathToFileURL(join(runtime, 'ast/agentView.js')));
const read = session => readPptxAgentView(session.ast(), { scope: 'timing', page: 2, detail: true }).pptx;
const hash = data => createHash('sha256').update(data).digest('hex');
const presets = ['none','morph','fade','cut','wipe','wedge','dissolve','newsflash','wheel','blinds','comb','pull',
  'split','randomBar','checker','push','cover','prism','prism','prstTrans','doors','prstTrans','random'];
const matrix = presets.map((type,i) => ['F' + String(i+3).padStart(2,'0'), { type,
  ...(i === 18 ? { isInverted:true } : i === 19 ? { preset:'airplane' } : i === 21 ? { preset:'peelOff' } : {}) }]);
matrix.push(['F07-alt5', { type:'strips',direction:'ld' }], ['F08-alt2',{ type:'zoom' }],
  ['F20-alt2',{ type:'prism',direction:'u' }],['F21-alt2',{ type:'prism',direction:'u',isInverted:true }],
  ['F22-alt2',{ type:'prstTrans',preset:'airplane',invX:true }],['F23-alt2',{ type:'doors' }],
  ['F24-alt2',{ type:'prstTrans',preset:'peelOff',invX:true }]);
const records = [];
mkdirSync(output, { recursive:true });
for (const [key,expected] of matrix) {
  const file = key+'.pptx', original = readFileSync(join(input,file)), source = open(file,original);
  const baseline = read(source);
  const effect = baseline.transition;
  for (const [name,value] of Object.entries(expected)) assert.equal(effect[name],value,key + ' ' + name);
  assert.equal(baseline.transitionPlayback.writable,true);
  assert.equal(source.lastCompilation(),undefined);
  const target = open('test.pptx',readFileSync(join(input,'F05.pptx')));
  const slideId = target.ast().presentation.slides[1].id;
  const change = (session, transition, patch = false) => session.apply({ kind:'presentation.setSlideTransition', slideId, transition, patch });
  const before = read(target).transition;
  if (effect.type === 'fade') change(target,{ type:'wipe' });
  change(target, effect);
  assert.deepEqual(read(target).transition,effect);
  target.undo();
  if (effect.type !== 'fade') assert.deepEqual(read(target).transition,before);
  target.redo();
  assert.deepEqual(read(target).transition,effect);
  assert.equal(target.lastCompilation(),undefined);
  change(source,{ advanceAfterMs:4321 },true);
  const outputs = {};
  for (const [role,session] of [['editExternal',source],['create',target]]) for (const archiveMode of ['incremental','full']) {
    const bytes = session.serialize({ archiveMode });
    const name = key+'-'+role+'-'+archiveMode+'.pptx';
    writeFileSync(join(output,name),bytes);
    const reopened = open(name,readFileSync(join(output,name)));
    const current = read(reopened);
    assert.deepEqual(current.transition,role === 'create' ? effect : { ...effect,advanceAfterMs:4321 },name);
    if (baseline.transitionFallback && role === 'editExternal') assert.equal(current.transitionFallback.type,baseline.transitionFallback.type);
    assert.equal(current.transitionPlayback.writable,true);
    outputs[name] = hash(bytes);
    reopened.close();
  }
  assert.equal(hash(readFileSync(join(input,file))),hash(original));
  records.push({ key, file, sha256:hash(original), effect, fallback:baseline.transitionFallback, outputs });
  console.log(key,effect.type,effect.durationMs);
  source.close();
  target.close();
}
const guard = open('guard.pptx',readFileSync(join(input,'F20.pptx')));
for (const invalid of [{type:'prism',direction:'lu'}, {type:'prstTrans',preset:'unknown'},
  {type:'doors',isInverted:true},{type:'prstTrans',preset:'airplane',invX:'yes'}]) {
  const original = guard.ast();
  assert.throws(() => guard.apply({ kind:'presentation.setSlideTransition', slideId:original.presentation.slides[1].id, transition:invalid }));
  assert.equal(guard.ast(),original);
}
guard.close();
writeFileSync(join(output,'external-transitions.json'),JSON.stringify({
  build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(), records,
},null,2)+'\n');
