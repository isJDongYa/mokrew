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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

export const sha = bytes => createHash('sha256').update(bytes).digest('hex');

const fixtures = new Map([
  ['alternate', 'arlington-reference-next/bfo-pdfa2-duplicate-layer-names.pdf'],
  ['folders', 'arlington-collection-folder-presentation/pdf20-collection-folder-presentation.pdf'],
  ['collections', 'arlington-authored/portfolio-collection-views.pdf'],
  ['84-shared', 'pdf-84-shared-form-instance-resources.pdf'],
  ['K095', 'pdf-core-mokrew-k095-rise-lines-20261214-ff36.pdf'],
  ['A', 'pdf-ui-visual-native-backgrounds-20261210.pdf'],
  ['H', 'pdf-ui-overlap-routing-20261210.pdf'],
  ['K108', 'pdf-core-mokrew-k108-flow-20261214-6c4f.pdf'],
  ['K113', 'pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf'],
]);

export function resolvePdfFixture(corpus,id) {
  if(/^arlington-[a-z0-9-]+\/[a-z0-9-]+\.pdf$/u.test(id))return id;
  if (fixtures.has(id)) return fixtures.get(id);
  const found=corpus.filter(file=>file.startsWith('pdf-'+String(id).padStart(2,'0')+'-') && file.endsWith('.pdf'));
  assert.equal(found.length,1,'fixture '+id+' '+found);
  return found[0];
}

// Replaying history issues fresh capabilities for the same attachment.
const immutable=value=>JSON.parse(JSON.stringify(value,(key,v)=>['revision','documentId','handle','pageHandle','resourceId'].includes(key)?undefined:v));
const hashJson=value=>sha(JSON.stringify(value));

async function capture(query,spec,context) {
  const overview=await query('overview');
  const pages=[];
  for(const {page} of overview.pages) {
    const {pageId,label,boxes,width,height,rotation,coordinates,streams}=await query('page',{page});
    const operations=[];
    for(const [streamIndex,{objectNumber,generationNumber}] of streams.entries()) {
      let cursor;
      const ops = [], cursors = new Set();
      do {
        assert.ok(!cursors.has(cursor), 'PDF content stream returned a repeated cursor');
        cursors.add(cursor);
        const batch=await query('content-stream',{page,objectNumber,generationNumber,streamIndex,cursor,limit:100});
        assert.equal(batch.opaque,false);
        ops.push(...batch.nodes.map(({nodeId,operator,operands})=>[nodeId,operator,hashJson(operands)]));
        cursor=batch.nextCursor;
      }while(cursor!==undefined);
      operations.push({objectNumber,generationNumber,ops});
    }
    const notes=(await query('annotations',{page,lastPage:page})).items.map(row=>row.annotation);
    const words=(await query('text',{page})).items.map(row=>row.text);
    pages.push({pageId,label,boxes,width,height,rotation,coordinates,operations,notes,words});
  }
  const details=spec.capture?await spec.capture(query,context):{};
  return immutable({pages,...details});
}

export async function exercisePdfEdit(env,spec,{fixture,sample,out,parse,save}) {
  const name=fixture(spec.file),before=sample(name);
  const {open,send}=env;
  let {id,path}=await open(name);
  const status=()=>send('document.status',{id});
  const query=(scope,params)=>env.query(id,scope,params);
  const step=(edit,revision)=>send('document.pdfEdit',{id,edit,revision});
  const apply=async edit=>step(edit,(await status()).revision);
  const snapshot=()=>capture(query,spec,prepare);
  const preview=async request=>(await send('document.preview',{id,...request})).content;
  const view=(page=1)=>preview({page,view:'workbench'});
  const resource=async resource=>Buffer.from((await send('document.resource',
    {id,resource,revision:(await status()).revision})).base64,'base64');
  const prepare={query,apply,env,status,path,sample,view,resource,preview};
  try {
    await spec.prepare?.(prepare);
    await env.observe?.('initial');
    const start=await status();
    const initial=await snapshot();
    const edit=typeof spec.edit==='function'?await spec.edit(initial,prepare):spec.edit;
    const rejected=[];
    async function reject(intent,revision,pattern) {
      const previous=await status();
      await assert.rejects(step(intent,revision),e=>{
        assert.match(e.message,pattern);
        rejected.push(e.message);return true;
      });
      assert.deepEqual(await status(),previous);
      assert.deepEqual(await snapshot(),initial);
      assert.deepEqual(readFileSync(path),before);
    }
    await reject(edit,start.revision-1,/版本|更新|revision|修改/u);
    for(const [invalid,pattern] of await spec.reject?.(initial,prepare)??[])await reject(invalid,start.revision,pattern);
    const {pdfChange:change,pdfTransaction:transaction}=await step(edit,start.revision);
    assert.ok(change.changed && change.changes.length && change.changedNodeIds.length);
    const edited=await status();
    assert.equal(edited.cursor,start.cursor+1);
    assert.equal(edited.revision,start.revision+1);
    await env.observe?.('committed');
    const committed=await snapshot();
    assert.notDeepEqual(committed,initial);
    const evidence={name,origin:sha(before),rejected,transaction,change,initial,committed};
    save(spec.id,evidence);
    await spec.verify(committed,initial,prepare);
    const undo=await send('document.command',{id,direction:'undo'});
    await env.observe?.('undo');
    assert.equal(undo.cursor,start.cursor);
    assert.deepEqual(await snapshot(),initial);
    const redo=await send('document.command',{id,direction:'redo'});
    await env.observe?.('redo');
    assert.equal(redo.cursor,edited.cursor);
    assert.deepEqual(await snapshot(),committed);
    assert.deepEqual(readFileSync(path),before);
    if (env.publish) id=await env.publish(name);
    else {
      await send('document.save',{id,revision:redo.revision});
      await send('document.discard',{id});
    }
    const bytes=readFileSync(path),ast=parse(bytes,{repairPageTree:false});
    assert.equal(ast.pageTreeRepairs.length,0);
    assert.deepEqual(ast.model.objectReferences.unresolved,[]);
    writeFileSync(join(out,spec.id+'.pdf'),bytes);
    if (!env.publish) id=(await send('document.open',{path,editor:true})).id;
    assert.equal((await status()).dirty,false);
    if (!env.publish) await send('document.mode',{id,edit:true});
    await env.observe?.('reopened');
    const reopened=await snapshot();
    const history=[start,edited,undo,redo].map(({cursor,revision,dirty})=>({cursor,revision,dirty}));
    save(spec.id,{...evidence,history,result:sha(bytes),reopened});
    await spec.verify(reopened,initial,{...prepare,ast,bytes});
    await spec.after?.(reopened,initial,{...prepare,ast,bytes});
    if(spec.followup) {
      await env.edit?.();
      const {pdfChange}=await apply(await spec.followup(prepare));
      await env.observe?.('followup');
      const updated=await snapshot();
      await spec.verifyFollowup(updated);
      await send('document.command',{id,direction:'undo'});
      await env.observe?.('followup-undo');
      assert.deepEqual(await snapshot(),reopened);
      await send('document.command',{id,direction:'redo'});
      await env.observe?.('followup-redo');
      assert.deepEqual(await snapshot(),updated);
      if(env.publish)id=await env.publish(name);
      else {
        await send('document.save',{id,revision:(await status()).revision});
        await send('document.discard',{id});
        id=(await send('document.open',{path,editor:true})).id;
      }
      await env.observe?.('followup-reopened');
      assert.equal((await status()).dirty,false);
      const file=readFileSync(path);
      const reopenedAst = parse(file, {repairPageTree:false});
      assert.deepEqual(reopenedAst.pageTreeRepairs, []);
      assert.deepEqual(reopenedAst.model.objectReferences.unresolved, []);
      const result=await snapshot();
      await spec.verifyFollowup(result);
      writeFileSync(join(out,spec.id+'-followup.pdf'),file);
      save(spec.id+'-followup',{change:pdfChange,reopened:result,result:sha(file)});
    }
  } finally {
    if (!env.publish) await send('document.discard',{id});
  }
}
