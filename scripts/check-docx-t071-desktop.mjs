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
import {readFileSync,statSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const t071Fixtures=['docx-17-paragraph-surfaces-and-tabs.docx','docx-10-section-columns-and-breaks.docx','docx-20-reservoir-table-register.docx'];
const ribbon='.document-ribbon:not([hidden])';
const action=label=>ribbon+' button[aria-label="'+label+'"]:enabled';
const toggle=action('显示格式标记');
const print='.word-print-preview[open]';
const hash=path=>createHash('sha256').update(readFileSync(path)).digest('hex');

export async function checkDocxT071(context) {
  const {evaluate,mouseClick,passed,project,mediaFixture,shot,until,resize,toggleMax,ui}=context;
  const {scenario,word,press,clickGlyph,line,select,record,status,observe}=localDocxDriver(context);
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async sel=>{await observe(sel);await mouseClick(sel);await idle()};
  const measure=async p=>evaluate(`(()=>{
    const node=${ui(p)},b=node.getBoundingClientRect(), page=node.closest('.office-page').getBoundingClientRect();
    return [b.left-page.left,b.top-page.top,b.width,b.height,node.textContent];
  })()`);
  const collect=()=>evaluate(`(()=>{
    const list={};
    for(const n of document.querySelectorAll('.document-body [data-word-format-mark]')){
      const key=n.dataset.wordFormatMark;
      if(!list[key])list[key]={count:0,sample:n.textContent};
      list[key].count++;
    }
    return list;
  })()`);
  await resize(1760,980);
  for(const [i,name] of t071Fixtures.entries()){
    const code=name.slice(5,7), source=join(mediaFixture,'__echoink_document_fixtures__','docx',name), copy=join(project,name);
    if(i)await toggleMax(false);
    await scenario(name);
    const original=hash(source), before=await word(), initial=await status();
    assert.notEqual(statSync(source).ino,statSync(copy).ino);
    assert.equal(original,hash(copy));
    const node=before.blocks[[4,5,5][i]], p=line(node.id.split(':').at(-1));
    const focus=['[data-word-tab]','[data-word-section-break-before]','[data-word-hard-break-before="page"]'][i];
    await clickGlyph(p,2);await click(ribbon+' [data-office-tab=home]');
    const range=await select(p,p,0,4,true);
    const geometry=await measure(p);
    const show=async()=>{
      await click(toggle);
      await observe('.word-format-marks');
      assert.equal(await evaluate(ui(toggle)+'.ariaPressed'),'true');
      assert.deepEqual(await measure(p),geometry);
    };
    const clean=()=>until(()=>evaluate('!document.querySelector(".word-format-marks,[data-word-format-mark]")'),'all markup removed');
    if(await evaluate(ui(toggle)+'.ariaPressed==="true"')){await click(toggle);await clean()}
    await show();
    await evaluate(`document.querySelector('.document-body ${focus}')?.scrollIntoView({block:'center'})`);
    await idle();
    if(i===2)await until(async()=>Boolean((await collect()).page),'manual break visible');
    const counts=await collect();
    console.log(code,JSON.stringify(counts));
    for(const name of [['space','paragraph','tab'],['column','section'],['page']][i])assert.ok(counts[name]?.count,name);
    assert.equal(await evaluate('getSelection().toString()'),range);
    await shot('t071-'+code+'-marks');
    await click(toggle);
    await clean();
    assert.deepEqual(await measure(p),geometry);
    assert.equal(await evaluate(ui(toggle)+'.ariaPressed'),'false');
    await shot('t071-'+code+'-hidden');
    await show();
    await click(action('打印预览'));
    await observe(print+' .word-print-paper');
    assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(print+' [data-word-format-mark],'+print+' .word-format-marks')+').length'),0);
    await shot('t071-'+code+'-print');
    await press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(print)),'exit preview');
    await click(toggle);await clean();
    const after=await status();
    assert.deepEqual([after.revision,after.cursor,after.dirty],[initial.revision,initial.cursor,initial.dirty]);
    assert.deepEqual(await word(),before);
    assert.equal(hash(source),original);
    assert.equal(hash(copy),original);
    record('t071-'+code,name,{counts,original,geometry,range,history:after.cursor});
  }
  passed('DOCX-T-071');
}
