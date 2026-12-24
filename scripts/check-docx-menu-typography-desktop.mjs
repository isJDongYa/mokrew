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
import {characters,handbook} from './check-docx-character-width-desktop.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
export {handbook};

const routes={
  nativeInsertRuby:['拼音指南…','UI-N207'],nativeInsertEnclose:['带圈字符…','UI-N208'],
  nativeInsertCombine:['合并字符…','UI-N209'],nativeInsertDouble:['双行合一…','UI-N210'],
};
const panel='.form-popover form',modal='dialog.word-settings[open]';
const field=name=>panel+' [aria-label="'+name+'"]';
const submit=panel+' button[type=submit]';
const group=' [data-word-east-combine]';
const guide='.word-phonetic-preview';
const sample='.word-settings-preview';
export async function checkNativeTypography(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const [label,code]=routes[key];
  const {d,t,select,action,original,read,reopen,measure,selector,relax,note,id}=await characters(c,key);
  const before=await measure();
  const base=original.text.slice(2,5);
  assert.equal(base,'观测站');
  const focusRuby=async index=>{
    await d.observe(selector+' ruby');
    await d.node(selector,`(()=>{
      const leaf=n.querySelectorAll("ruby")[${index}].closest("[data-word-inline-length]");
      n.closest(".document-body").focus();
      const range=document.createRange(),selection=getSelection();
      range.selectNode(leaf);selection.removeAllRanges();selection.addRange(range);
      leaf.dispatchEvent(new PointerEvent("pointerup",{bubbles:true}));
    })()`);
    await relax();
  };
  const lines=parent=>d.node(parent+group,`({
    bracket:n.dataset.wordEastCombine,rows:Array.from(n.querySelectorAll(".word-east-combined-lines>span"),el=>el.textContent),
    size:parseFloat(getComputedStyle(n).fontSize)*.75,spacing:getComputedStyle(n).letterSpacing,
    rect:n.getBoundingClientRect().toJSON(),rowTops:[...n.querySelectorAll(".word-east-combined-lines>span")].map(el=>el.getBoundingClientRect().top)
  })`);
  const enclosure=parent=>d.node(parent+' [data-word-enclosure]',`({
    base:n.textContent,size:parseFloat(getComputedStyle(n).fontSize)*.75,symbol:n.dataset.wordEnclosure,
    ring:parseFloat(getComputedStyle(n,"::after").fontSize)*.75,width:n.getBoundingClientRect().width
  })`);
  const rows=parent=>d.node(parent,`Array.from(n.querySelectorAll("ruby"),ruby=>{
    const rt=ruby.querySelector("rt");return {
      text:rt.textContent,align:getComputedStyle(ruby).getPropertyValue("ruby-align"),
      size:parseFloat(getComputedStyle(rt).fontSize)*.75
    }
  })`);
  const cancel=async()=>{
    await d.press('Escape','Escape',27);await relax();
    assert.equal((await d.status()).cursor,0);
    assert.deepEqual(await read(),original);
  };
  const reading=async text=>{
    await d.node(field('读音'),'(n.focus(),n.select())');await c.call('Input.insertText',{text});await relax();
  };
  await runNativeMenu(c,key,async(press,entries)=>{
    const open=async (n=3,existing=false)=>{
      if(existing)await focusRuby(1);
      else assert.equal(await select(2,2+n),base.slice(0,n));
      await press('中文版式',label);
      assert.deepEqual(entries('中文版式').filter(e=>e.visible).map(e=>e.route.at(-1)),Object.values(routes).map(r=>r[0]));
      const dialog=key==='nativeInsertRuby'||key==='nativeInsertDouble'?submit:modal+' [name=action]';
      await d.observe(dialog).catch(async reason=>{
        note('missing',{labels:await c.evaluate('Array.from(document.querySelectorAll("dialog[open], .form-popover,.menu"),p=>p.textContent.slice(0,220))')});
        await c.shot('missing');throw reason;
      });
      await relax();
    };
    if(key==='nativeInsertRuby'){
      await open();await d.change(field('注音方式'),'characters');
      await reading('guān cè');assert.equal(await d.node(submit,'n.disabled'),true);
      await c.shot('incomplete');await cancel();
      const insert=await action('apply',async()=>{
        await open();await d.change(field('注音方式'),'characters');
        await reading('guān cē zhàn');await d.change(field('注音对齐'),'distributeSpace');
        await d.change(field('读音字号（pt）'),10);
        const preview=await rows(guide);note('reading-preview',{preview});
        assert.deepEqual(preview.map(x=>x.text),['guān','cē','zhàn']);
        assert.ok(preview.every(x=>x.align==='space-around'&&Math.abs(x.size-10)<.01));
        await c.shot('three');await d.click(submit+':enabled');
      });
      const values=p=>p.runs.filter(r=>r.ruby).map(r=>[r.text,r.ruby.annotation,r.ruby.fontSize,r.ruby.alignment]);
      assert.equal(insert.after.text,original.text);
      const expected=[['观','guān',10,'distributeSpace'],['测','cē',10,'distributeSpace'],['站','zhàn',10,'distributeSpace']];
      assert.deepEqual(values(insert.after),expected);
      const revise=await action('revise',async()=>{
        await open(1,true);assert.equal(await d.node(field('读音'),'n.value'),'cē');
        await reading('cè');await c.shot('single');await d.click(submit+':enabled');
      });
      expected[1][1]='cè';
      assert.deepEqual(values(revise.after),expected);
      await open(1,true);assert.equal(await d.node(field('读音'),'n.value'),'cè');
      await d.press('Escape','Escape',27);await relax();
      await reopen();
      const painted=await rows(selector);note('paper-ruby',{painted});
      assert.deepEqual(painted.map(x=>x.text),expected.map(x=>x[1]));
    }else if(key==='nativeInsertEnclose'){
      await open();assert.equal(await d.node(modal+' button[type=submit]','n.disabled'),true);
      await c.shot('limit');await cancel();
      const changed=await action('shrink',async()=>{
        await open(1);const large=await enclosure(sample);await c.shot('enlarge');
        await d.fill('fit','shrink');const small=await enclosure(sample);await c.shot('shrink');
        assert.ok(Math.abs(large.size-26)<.01&&Math.abs(small.size-17)<.01);
        assert.ok(large.ring>small.ring&&large.width>small.width);
        assert.equal(small.symbol,'○');
        note('preview-enclosure',{large,small});await d.submit();
      });
      assert.equal(changed.after.text,original.text);
      const painted=await enclosure(selector);note('painted',{painted});
      assert.equal(painted.base,'观');assert.ok(Math.abs(painted.size-17)<.01);
      assert.equal(await select(2,3),'观');
      const result=await t.read({scope:'search',query:'观测站'});
      assert.ok(result.items.some(hit=>hit.paragraphId===id&&hit.startOffset===2&&hit.endOffset===5));
      await c.shot('selected');await reopen();assert.deepEqual(await enclosure(selector),painted);
    }else {
      const combine=key==='nativeInsertCombine';
      const preview=combine?sample:'.word-two-lines-preview';
      const paint=async phase=>{
        await open();
        if(combine)await d.fill('glyphSize',21);
        const a=await lines(preview);
        if(combine)await d.fill('arrange','1');else await d.change(field('括号样式'),'round');
        const b=await lines(preview);note('arrange-'+phase,{a,b});
        for(const step of [a,b]){
          assert.deepEqual(step.rows,['观测','站']);assert.ok(step.rowTops[1]>step.rowTops[0]);
        }
        assert.equal(a.bracket,'none');assert.equal(b.bracket,combine?'none':'round');
        assert.ok(a.rect.width<b.rect.width);await c.shot('arrange-'+phase);
      };
      await paint('cancel');await cancel();
      const change=await action('double',async()=>{
        await paint('apply');if(combine)await d.submit();else await d.click(submit);
      });
      const applied=await lines(selector);note('paper-layout',{before,applied});
      assert.equal(change.after.text,original.text);
      assert.deepEqual(change.after.paragraphFormat,original.paragraphFormat);
      assert.deepEqual(applied.rows,['观测','站']);
      assert.equal(applied.bracket,combine?'none':'round');
      const originalWidth=before.marks[5][1]-before.marks[2][1];
      assert.ok(applied.rect.width<originalWidth);
      const prior=before.marks,now=change.paper.marks;
      assert.ok(Math.abs(now[1][2]-now[5][2])<1);
      assert.ok(Math.abs(prior[1][4]-now[1][4])<1);
      if(combine){
        const run=change.after.runs.find(r=>r.text===base);
        assert.equal(run.fontSize,21);assert.equal(run.characterSpacing,1);
      }
      await reopen();const restored=await lines(selector);
      assert.equal(restored.bracket,applied.bracket);assert.deepEqual(restored.rows,applied.rows);
      assert.ok(Math.abs(restored.rect.width-applied.rect.width)<1);
    }
  });
  c.passed(code);
}
