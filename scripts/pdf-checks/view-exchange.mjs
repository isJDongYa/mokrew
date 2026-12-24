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
import { environmentBonds } from './support/raster.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { engine, out, save, setup, sha } from './support/runtime.mjs';
import {ready} from './support/views.mjs';

test('PDF-KV2-015 alternate glyph coverage, original PDF encoding and width are independent',()=>setup(async ctx=>{
  await ready(ctx,87,async({name,source,q,view,apply,status,restored,saveAs})=>{
    const initial=await status();
    const row=async()=>(await q('text',{page:1})).items[0];
    const {text,editTarget:target}=await row();
    assert.equal(text,'LEFT RED TIDE RIGHT');
    const { resolvePdfSystemFont } = await engine('font/pdfSystemFonts');
    const file = process.env.MOKREW_TEST_PDF_LATIN_FONT ?? resolvePdfSystemFont('Arial', environmentBonds,
      face => face.trueTypeFont?.glyphIndexForCodePoint(0x03a9) > 0)?.path;
    assert.ok(file, 'Set MOKREW_TEST_PDF_LATIN_FONT to a TrueType font with K and Ω and Arial metrics');
    const fontBytes = readFileSync(file);
    const fontBase64=fontBytes.toString('base64');
    const edit=(text,end=6)=>({operation:'replaceTextWithFont',pageNumber:1,target,start:5,end,replacement:{text,fontBase64,fitOriginal:true}});
    const probe=(text,end)=>view('text-font-replacement',{edit:edit(text,end)});
    const fallback=await probe('Ω'),ordinary=await probe('K'),larger=await probe('Ω',8);
    assert.deepEqual([ordinary.originalCanEncode,ordinary.replacementCanRender,ordinary.fits],[true,true,true]);
    assert.deepEqual([fallback.originalCanEncode,fallback.replacementCanRender,fallback.fits],[false,true,false]);
    assert.deepEqual([larger.originalCanEncode,larger.replacementCanRender,larger.fits],[false,true,true]);
    await assert.rejects(probe('🔭'),/U\+1F52D/);
    await assert.rejects(apply(edit('Ω')),/宽度/);
    const malformed={operation:'replaceText',target,pageNumber:1,text:'K',start:5,end:6};
    await assert.rejects(view('inline-text-draft',{edit:malformed}),/replacements/);
    await assert.rejects(apply(malformed),/replacements/);
    assert.deepEqual(await status(),initial);assert.equal((await row()).text,text);
    const content=async()=>(await q('text',{page:1})).items.map(n=>n.text).join('');
    const original=await content();
    const verify=async()=>assert.equal(await content(),original.replace('RED','Ω'));
    await apply(edit('Ω',8));await verify();
    await restored(async()=>assert.equal(await content(),original),verify);
    const saved=await saveAs('KV2-015');await verify();
    save('KV2-015',{name,source,font:sha(fontBytes),fallback,ordinary,larger,saved,actual:await content()});
  });
}));

test('PDF-KV2-004 XFDF of a selected reply brings exactly its parent and survives undo and reopen',()=>setup(async ctx=>{
  await ready(ctx,18,async({name,source,q,view,apply,status,restored,saveAs})=>{
    const rows=async()=>(await q('annotations',{page:1})).items.map(a=>a.annotation);
    const before=await rows();
    assert.deepEqual(before.map(a=>a.id),['annot:12:0','annot:14:0']);
    await apply({operation:'addReplyAnnotation',pageNumber:1,parentAnnotationId:before[0].id,text:'Preview holder',
      x:170,y:580,width:20,height:20,replyType:'R',authorName:'Guest'});
    const read=async()=>{
      const old=await status();
      const reply=(await rows()).find(n=>n.contents==='Preview holder');
      assert.equal(reply.inReplyToRef,before[0].ref);
      const request={annotationIds:[reply.id],pageNumbers:[1]};
      const projected=await view('annotation-data',{...request,preview:true});
      const {xfdf}=await view('annotation-data',request);
      assert.equal(projected.xfdf,xfdf);
      assert.deepEqual(projected.rows.map(n=>[n.name,n.reply]),[['mokrew-12-0',undefined],['mokrew-19-0','mokrew-12-0']]);
      assert.match(xfdf,/inreplyto="mokrew-12-0"/);assert.doesNotMatch(xfdf,/Handoff outline/);
      assert.deepEqual(await status(),old);
      return projected;
    };
    const selected=await read();
    await restored(async()=>assert.equal((await rows()).length,2),read);
    const saved=await saveAs('KV2-004');
    const reopened=await read();
    assert.deepEqual(reopened.rows,selected.rows);
    const modified=xfdf=>/modified="([a-f0-9]{32})"/.exec(xfdf)[1];
    const current=modified(reopened.xfdf),prior=modified(selected.xfdf);
    assert.notEqual(current,prior);
    assert.equal(reopened.xfdf.replace('modified="'+current+'"','modified="'+prior+'"'),selected.xfdf);
    writeFileSync(join(out,'KV2-004.xfdf'),selected.xfdf);
    writeFileSync(join(out,'KV2-004-reopened.xfdf'),reopened.xfdf);
    save('KV2-004',{name,source,saved,selection:selected.rows,xfdf:sha(selected.xfdf),prior,current});
  });
}));

test('PDF-KV2-006 qualified names, nested and repeated widgets export only the effective value',()=>setup(async ctx=>{
  await ready(ctx,14,async({name,source,q,view,status})=>{
    const before=await status();
    const fields=(await q('fields')).items;
    const shift=fields.find(n=>n.name==='shift');
    assert.deepEqual([shift.widgets.length,shift.value],[2,'AM']);
    const memo=fields.find(n=>n.name==='inspection.memo');
    assert.equal(memo.value,'Bay 07\nOK');
    const {xfdf}=await view('form-data');
    assert.equal(xfdf.split('name="shift"').length,2);
    assert.match(xfdf,/<field name="shift"><value>AM<\/value><\/field>/);
    assert.match(xfdf,/<field name="inspection">\s*<field name="memo"><value>Bay 07\nOK<\/value>/);
    assert.deepEqual(await status(),before);
    writeFileSync(join(out,'KV2-006.xfdf'),xfdf);
    save('KV2-006',{name,source,shift,memo,xfdf:sha(xfdf)});
  });
}));

test('PDF-KV2-003 appearance declarations hold separate authored states and normal fallback',()=>setup(async ctx=>{
  await ready(ctx,74,async({name,source,view,status})=>{
    const before=await status();
    const {entries}=await view('annotation-appearances');
    const widget=entries.find(n=>n.id==='annot:49:0'),note=entries.find(n=>n.id==='annot:11:0');
    const states=e=>['N','R','D'].map(k=>e.appearances[k]);
    assert.deepEqual(states(widget).map(n=>n.reference),['43:0','45:0','47:0']);
    assert.ok(states(widget).every(n=>n.state==='Yes'&&n.source==='authored'));
    assert.deepEqual(states(note).map(n=>n.source),['authored','normal-fallback','normal-fallback']);
    assert.equal(entries.length,26);assert.deepEqual(await status(),before);
    save('KV2-003',{name,source,entries});
  });
}));

test('PDF-KV1-015 enumerate field triggers and inspect linked actions without dispatch',()=>setup(async ctx=>{
  await ready(ctx,64,async({name,source,view,status,q})=>{
    const before=await status();
    const fields=await q('fields',{page:1});
    const registry=await view('actions');
    const triggers=registry.actions.filter(n=>n.trigger.scope==='field'&&n.trigger.owner==='24:0');
    assert.deepEqual(triggers.map(n=>n.trigger.key),['K','F','V','C']);
    assert.ok(triggers.every(n=>n.action.type==='JavaScript'));
    const {action}=registry.actions.find(n=>n.trigger.key==='OpenAction');
    assert.deepEqual(action.next,['direct:2','9:0']);
    assert.equal(new Set(action.linkedActions.map(n=>n.id)).size,action.linkedActions.length);
    assert.deepEqual(await q('fields',{page:1}),fields);
    assert.deepEqual(await status(),before);
    save('KV1-015',{name,source,triggers,action,limited:registry.limited});
  });
}));
