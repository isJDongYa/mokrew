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
import { fixtures, out, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const inputs=[
  ['pdf-36-lexical-objects-and-extensions.pdf','private-dictionary','none'],
  ['pdf-76-print-marks-and-tagged-destinations.pdf','PrinterMark','authored-appearance-only'],
  ['comparison-73-xfa-static-fallback.pdf','XFA','static-fallback'],
  ['comparison-73-xfa-dynamic-shell.pdf','XFA','no-dynamic-layout'],
  ['comparison-43-engineering-identifiers.pdf','engineering-profile','none'],
  ['arlington-authored-geospatial/pdf20-georeferenced-survey-map.pdf','geospatial','page-graphics-only'],
  ['arlington-rich-media-views/pdf17-adobe3-reservoir-console.pdf','RichMedia','authored-appearance-only'],
  ['pdf-68-passive-media-and-print-annotations.pdf','Movie','no-authored-appearance']
];
function verify(input,output,text) {
  return JSON.parse(execFileSync(verifier,['-c',`
import pikepdf as p,json,sys,hashlib,pymupdf as m
a,b,text=sys.argv[1:]
with m.open(b) as d: assert text in d[0].get_text(),d[0].get_text()[:122]
def fingerprint(o):
 if isinstance(o,p.Stream):
  return o.stream_dict.unparse(),hashlib.sha256(o.read_raw_bytes()).digest()
 return o.unparse(resolved=True) if isinstance(o,p.Object) else str(o)
with p.open(a) as src,p.open(b,attempt_recovery=False) as dst:
 c=src.pages[0].Contents
 changed={x.objgen for x in (c if isinstance(c,p.Array) else [c])}
 untouched=[]
 for o in src.objects:
  if not isinstance(o,p.Object) or o.objgen in changed:continue
  assert fingerprint(o)==fingerprint(dst.get_object(o.objgen)),(a,o.objgen)
  untouched.append(o.objgen)
 print(json.dumps(dict(content=list(changed),unchanged=untouched)))
`,input,output,text],{encoding:'utf8'}));
}

test('PDF-K-060 capability axes, separate from permissions, survive unrelated AST text transactions',()=>setup(async ctx=>{
  for(const [index,[name,feature,display]] of inputs.entries()) {
    const input=join(fixtures,name);
    const path=join(ctx.project,'feature-'+index+'.pdf');
    copyFileSync(input,path);
    const {id}=await ctx.send('document.open',{path,editor:true});
    await ctx.send('document.mode',{id,edit:true});
    const caps=async(doc=id)=>(await ctx.query(doc,'capabilities')).items;
    const items=await caps();
    assert.ok(items.some(i=>i.feature===feature && i.display===display),name);
    for(const i of items) {
      assert.equal(i.preserve,'native-on-unrelated-save');
      assert.equal(i.edit,'unsupported');
      assert.ok(i.query&&i.reason&&i.display&&i.nodeId);
    }
    assert.deepEqual((await ctx.query(id,'capabilities',{limit:1})).items,[items[0]]);
    const first=items.find(i=>i.feature===feature);
    const native=await ctx.query(id,'node',{nodeId:first.nodeId,path:first.path});
    assert.equal(native.node.nodeId,first.nodeId);
    const lines=async(doc=id)=>(await ctx.query(doc,'text',{page:1})).items;
    const before=await lines();
    const origin=sha(sample(name));
    if(name.startsWith('pdf-68')) {
      assert.ok(before.every(i=>i.reason==='shared-stream'));
      for(const key of ['Screen','Movie','3D','RichMedia','Sound','Watermark','Projection','TrapNet'])assert.ok(items.some(i=>i.feature===key));
      assert.equal(sha(readFileSync(path)),origin);
      save('shared-'+index,{name,items,origin});
      continue;
    }
    const {text,editTarget}=before.find(i=>i.editTarget);
    const edited='X'+text.slice(1);
    const {revision}=await ctx.send('document.status',{id});
    await ctx.tool('document_edit',{id,revision,edit:{operation:'replaceText',pageNumber:1,target:editTarget,text:edited}});
    assert.ok((await lines()).some(i=>i.text===edited));
    for(const direction of ['undo','redo']){
      await ctx.send('document.command',{id,direction});
      assert.ok((await lines()).some(i=>i.text===(direction==='undo'?text:edited)));
      assert.deepEqual(await caps(),items);
    }
    assert.equal(sha(readFileSync(path)),origin);
    await ctx.send('document.save',{id});
    await ctx.send('document.discard',{id});
    const opened=await ctx.send('document.open',{path,editor:true});
    assert.deepEqual(await caps(opened.id),items);
    assert.ok((await lines(opened.id)).some(i=>i.text===edited));
    const copy=join(out,'edited-'+index+'.pdf');
    copyFileSync(path,copy);
    const proof=verify(input,copy,edited);
    assert.ok(proof.unchanged.length>1);
    assert.equal(sha(sample(name)),origin);
    save('report-'+index,{name,origin,saved:sha(readFileSync(copy)),items,text,edited,proof});
  }
}));
