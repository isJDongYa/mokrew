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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t011Fixtures = ['docx-16-character-formatting.docx', 'docx-17-paragraph-surfaces-and-tabs.docx',
  'docx-58-cedar-well-keyboard-history.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon + ' button[aria-label="' + label + '"]';
const combo = ribbon + ' input[aria-label="字号"]';
const hash = path => createHash('sha256').update(readFileSync(path)).digest('hex');

export async function checkDocxT011(context) {
  const { resize, toggleMax, until, evaluate, shot, mouseClick, passed, project, mediaFixture, saveDocument, reopenSavedOffice } = context;
  const { scenario, word, line, select, clickGlyph, typing, press, observe, history, status, fill, submit, cursor, record } = localDocxDriver(context);
  await resize(1760,980);
  for (const [i,name] of t011Fixtures.entries()) {
    if (i) await toggleMax(false);
    const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
    const sha = hash(source);
    const code = ['027','028','091'][i];
    const path = join(project, name);
    assert.equal(hash(path),sha);
    await scenario(name);
    const index = i===2 ? 1 : 2;
    const block = async () => (await word()).blocks[index];
    const original = await block(), p = line(original.id.split(':').at(-1));
    await clickGlyph(p,1);
    await mouseClick(ribbon+' [data-office-tab=home]');
    const base = (await status()).cursor;
    const size = b => b.runs[0].fontSize;
    const after = b => b.paragraphFormat?.spaceAfter;
    const steps = [];
    const check = async (label,n,points,gap) => {
      await until(async () => {
        const b = await block();
        return (await status()).cursor===base+n && size(b)===points && after(b)===gap;
      }, code+' '+label+' restores size and paragraph');
      const b = await block();
      assert.equal(b.text,original.text);
      await until(()=>evaluate('Math.abs(parseFloat(getComputedStyle(document.querySelector('+
        JSON.stringify(p+' .word-run')+')).fontSize) - '+(points*4/3)+') < 0.02'),code+' painted '+points+'pt');
      const toolbar = await evaluate('document.querySelector('+JSON.stringify(combo)+').value');
      steps.push({label,n,points,gap,toolbar});
      assert.equal(hash(path),sha);
    };
    const changed = 15.5;
    await select(p,p,0,4,true);
    // On D091 hold the real response after the server has committed. This
    // forces the next dialog to be submitted against the preceding screen.
    if (i===2) await evaluate(`(() => {
      const original = window.fetch;
      let release;
      const waiting = new Promise(resolve=>{release=resolve});
      window.t011 = { received:false, finish(){window.fetch=original; release()} };
      window.fetch = async function(url,options){
        const response = await original.call(this,url,options);
        if(url==='/api/action' && options?.method==='POST' && typeof options.body==='string'){
          const request = JSON.parse(options.body);
          if(request.action==='document.command' && request.args?.command?.kind==='word.setRunFormat') {
            window.t011.received=true;
            await waiting;
          }
        }
        return response;
      };
    })()`);
    await mouseClick(combo);
    await observe('.word-font-combo-menu input');
    await typing(String(changed));
    await press('Enter','Enter',13);
    if (i===2) {
      try {
        await until(()=>evaluate('window.t011.received'),'pending size response');
        assert.equal(size(await block()),changed);
        await mouseClick(action('段落设置'));
        await fill('spaceAfter','19');
        await mouseClick('dialog.word-settings[open] button[type=submit]');
        await until(()=>evaluate('document.querySelector("dialog.word-settings button[type=submit]")?.disabled'),'queued settings');
        await shot('t011-091-queued');
        steps.push({label:'queued spacing while size response pending'});
      } finally { await evaluate('window.t011.finish(); delete window.t011') }
      const result = await until(()=>evaluate('document.querySelector("dialog.word-settings .word-settings-error")?.textContent || !document.querySelector("dialog.word-settings[open]")'),'queued spacing result');
      assert.equal(result,true);
    } else {
      await check('size',1,changed,after(original));
      const changedText = await block();
      assert.equal(changedText.runs[0].text,original.text.slice(0,4));
      await mouseClick(action('段落设置'));
      await fill('spaceAfter','19');
      await press('Escape','Escape',27);
      await until(()=>evaluate('!document.querySelector("dialog.word-settings[open]")'),'cancel settings');
      await check('cancel',1,changed,after(original));
      await mouseClick(action('段落设置'));
      await fill('spaceAfter','19');
      await submit();
    }
    await check('spacing',2,changed,19);
    await history('撤销');
    await check('undo spacing',1,changed,after(original));
    await until(()=>evaluate('document.querySelector('+JSON.stringify(combo)+').value === "15.5"'),'size after undo spacing');
    await shot('t011-'+code+'-size');
    await history('撤销');
    await check('undo size',0,size(original),after(original));
    await observe(action('撤销')+':disabled');
    assert.deepEqual(await block(),original);
    await shot('t011-'+code+'-empty');
    await history('重做');
    await check('redo size',1,changed,after(original));
    await history('重做');
    await check('redo spacing',2,changed,19);
    await observe(action('重做')+':disabled');
    await shot('t012-'+code+'-restored');
    const branch = {};
    if (i===2) {
      await history('撤销');
      await check('before typing',1,changed,after(original));
      await observe(action('重做')+':enabled');
      await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
      await clickGlyph(p,2);
      branch.before = await until(async()=>{const c=await cursor();return c?.id===original.id && c.offset===2 && c.visible && c},'branch caret');
      await typing('新');
      await until(async()=>(await block()).text===original.text.slice(0,2)+'新'+original.text.slice(2),'new branch');
      branch.after = await until(async()=>{const c=await cursor();return c?.id===original.id && c.offset===3 && c.visible && c},'typed caret');
      assert.equal(branch.before.page,branch.after.page);
      await observe(action('重做')+':disabled');
      await history('撤销');
      await check('undo new branch',1,changed,after(original));
      await history('重做');
      await until(async()=>(await block()).text===original.text.slice(0,2)+'新'+original.text.slice(2),'redo typed branch');
      await observe(action('重做')+':disabled');
      await shot('t012-'+code+'-branch');
    }
    const view = b => ({text:b.text,size:size(b),gap:after(b),runs:b.runs.map(r=>[r.text,r.fontSize,r.fontFamily,r.bold,r.italic])});
    const expected = view(await block());
    await saveDocument();
    await reopenSavedOffice(name,p);
    assert.deepEqual(view(await block()),expected);
    assert.equal(hash(source),sha);
    await shot('t012-'+code+'-reopen');
    record('t011-'+code,name,{sha,original:view(original),steps,branch,expected,saved:hash(path)});
  }
  passed('DOCX-T-011','DOCX-T-012');
}
