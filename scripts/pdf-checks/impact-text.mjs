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
import { out, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';

const file='pdf-ui-visual-native-backgrounds-20261210.pdf';
const selector={page:1,order:'drawing',glyphDetails:true};
const styles=rows=>rows.map(r=>[r.fontName,r.fontSize,r.style,r.y,r.transform.slice(0,4)]);
const signatures=rows=>rows.map(r=>[r.text,r.x,r.y,r.width,r.glyphs.map(g=>g.origin),styles([r])]);
test('PDF-K-121/125 compare exact UI and Agent plans, conflict, cancel, disjoint mixed ranges and reopening',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const query=async active=>(await ctx.query(active,'text',selector)).items;
  const status=()=>ctx.send('document.status',{id});
  const first=await query(id),initial=await status();
  const bold=first.find(r=>r.text==='BOLD '),plain=first.find(r=>r.text==='Plain '),italic=first.find(r=>r.text==='Italic');
  const plan=async(edit,blocked)=>{
    const req={id,revision:initial.revision,edit};
    const editor=()=>ctx.send('document.preview',{...req,view:'pdf-edit-plan'});
    const agent=()=>ctx.tool('document_edit',{...req,previewOnly:true});
    if(blocked){
      const reasons=[];
      for(const execute of [editor,agent,()=>ctx.tool('document_edit',req)]){
        await assert.rejects(execute(),err=>{assert.match(err.message,blocked);reasons.push(err.message);return true});
      }
      return reasons;
    }
    const prediction=(await editor()).content;
    const other=(await agent()).content;
    assert.deepEqual(other.textImpact,JSON.parse(JSON.stringify(prediction.textImpact)));
    assert.equal(other.textImpact.truncated,false);
    assert.equal(other.textImpact.unit,'pt');
    return other.textImpact;
  };
  const change=(row,start,end,text,flow='inline')=>({operation:'replaceText',flow,pageNumber:1,target:row.editTarget,
    replacements:[{start,end,text}]});
  const blocked=await plan(change(bold,0,4,'BOLD PLUS','preserve-position'),/覆盖相邻文字.*范围 0–4.*需要.*可用.*多出.*行内续排/);
  const plans=[];
  for (const flow of ['inline','preserve-position']) {
    const effects=await plan(change(bold,0,4,'RED',flow));
    const moves=effects.changes.filter(c=>c.before?.order===first.indexOf(italic));
    assert.equal(moves.length,flow==='inline'?6:0);
    for (const {before,after,delta,kind} of moves){
      assert.equal(kind,'move');
      assert.equal(before.font,after.font);
      assert.ok(Math.abs(delta[0]+16.6)<.5);
      assert.equal(delta[1],0);
    }
    assert.equal(effects.substitutions,0);
    assert.ok(effects.changes.every(c=>[first.indexOf(bold),first.indexOf(italic)].includes((c.before??c.after).order)));
    assert.deepEqual(await status(),initial);
    assert.deepEqual(await query(id),first);
    assert.deepEqual(readFileSync(path),sample(file));
    plans.push(effects);
  }
  const edit={operation:'batch',edits:[change(plain,4,6,''),change(bold,0,2,''),change(italic,0,0,'X')]};
  const preview=await plan(edit);
  const expected=first.map(item=>({'Plain ':'Plai','BOLD ':'LD ','Italic':'XItalic'}[item.text]??item.text));
  await ctx.tool('document_edit',{id,revision:initial.revision,edit});
  const after=await query(id);
  assert.deepEqual(after.map(r=>r.text),expected);
  assert.deepEqual(styles(after),styles(first));
  for (const direction of ['undo','redo']){
    await ctx.send('document.command',{id,direction});
    assert.deepEqual(signatures(await query(id)),signatures(direction==='undo'?first:after));
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const doc=await ctx.send('document.open',{path,editor:true});
  const reopened=await query(doc.id);
  assert.deepEqual(signatures(reopened),signatures(after));
  assert.equal((await ctx.query(doc.id,'search',{query:'BOLD'})).items.length,0);
  const ref=execFileSync(verifier,['-c','import pymupdf as m,sys;print(m.open(sys.argv[1])[0].get_text())',path],{encoding:'utf8'});
  assert.match(ref,/Plai\s*LD\s*XItalic/);
  assert.doesNotMatch(ref,/BOLD/);
  copyFileSync(path,join(out,'mixed.pdf'));
  save('impact',{file,blocked,plans,preview,expected,ref,sha:sha(readFileSync(path))});
}));
