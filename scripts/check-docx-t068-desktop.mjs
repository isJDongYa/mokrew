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
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t068Fixtures = ['docx-19-operating-procedures-numbering.docx','docx-17-paragraph-surfaces-and-tabs.docx'];
const hash = path => createHash('sha256').update(readFileSync(path)).digest('hex');
const ribbon = '.document-ribbon:not([hidden])';
const tab = id => ribbon+' [data-office-tab="'+id+'"]';
const action = label => ribbon+' button[aria-label="'+label+'"]';
const left = '.word-ruler-x:not([hidden]) [data-word-indent=left]:not([hidden])';
const increase = '增加缩进', decrease = '减少缩进';
const paragraphs = doc => doc.blocks.flatMap(b=>b.type==='paragraph'?[b]:b.rows.flatMap(r=>r.cells.flatMap(c=>c.blocks)));
const shape = b => {
  const f = b.paragraphFormat;
  return {text:b.text,style:b.styleId,level:b.numberingLevel,list:b.numberingId,label:b.listMarker?.text,
    left:f.leftIndent,chars:f.leftChars,right:f.rightIndent,rightChars:f.rightChars,hanging:f.hangingIndent,first:f.firstLineIndent,
    runs:b.runs.map(r=>[r.text,r.fontSize,r.asciiFont,r.eastAsiaFont,r.bold,r.italic,r.color])};
};
const state = doc => Object.fromEntries(paragraphs(doc).map(b=>[b.id.slice(-3),shape(b)]));
const assignments = doc => paragraphs(doc).map(b=>[b.text,b.styleId,shape(b).runs,b.paragraphFormat.rightIndent,b.paragraphFormat.rightChars]);
const marker = item => [item.list,item.level,item.label,item.left];
const id = n => n.toString(16).toUpperCase().padStart(3,'0');

export async function checkDocxT068(context) {
  const { evaluate, mediaFixture, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, shot, toggleMax, ui, until } = context;
  const { clickGlyph, command, history, line, observe, record, scenario, select, status, word } = localDocxDriver(context);
  const p = n => line('E0000'+id(n));
  const click = async selector => {await observe(selector); await mouseClick(selector)};
  const idle = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const clipboard = await installMemoryClipboard(context);
  try {
    await resize(1760,1002);
    for (const [index,name] of t068Fixtures.entries()) {
      const code = index?'17':'19';
      const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name), file = join(project,name);
      const a = statSync(source), b = statSync(file), original = hash(source);
      assert.ok(a.ino!==b.ino || a.dev!==b.dev);
      assert.equal(hash(file),original);
      if (index) await toggleMax(false);
      await scenario(name);
      const doc = await word(), initial = state(doc), spans = assignments(doc), steps = [];
      let cursor = (await status()).cursor;
      const geometry = async n => evaluate(`(()=>{
        const para=${ui(p(n))};
        if (!para) return;
        const page=para.closest('.office-page'), table=para.closest('table');
        const rect=node=>node.getBoundingClientRect();
        const scale=rect(page).width/page.offsetWidth;
        const x=node=>(rect(node).left-rect(page).left)/scale*.75;
        const mark=para.querySelector('.word-list-marker'), ruler=${ui(left)};
        return {left:parseFloat(getComputedStyle(para).marginLeft)*.75,x:x(para),label:mark?.dataset.listMarker,
          table:table && [x(table),rect(table).width/scale*.75],
          ruler:ruler && {x:x(ruler),value:Number(ruler.ariaValueNow),mixed:ruler.hasAttribute('data-word-indent-mixed')}};
      })()`);
      const paper = async (n,pt,label,ruler=false) => until(async()=>{
        const g = await geometry(n);
        return g && Math.abs(g.left-pt)<.1 && g.label===label && (!ruler || g.ruler?.value===pt) && g;
      },'paragraph '+id(n)+' '+pt+'pt with '+label);
      const act = async (phase,label,targets,verify,extra={}) => {
        const before = state(await word());
        const prior = cursor;
        if (label===increase || label===decrease || label==='编号') await click(action(label)+':enabled');
        else await command(label);
        await until(async()=>(await status()).cursor===prior+1,phase+' one step');
        await idle();
        const changed = await word(), after = state(changed);
        assert.deepEqual(assignments(changed),spans,phase+' retains text, style and right indent');
        const evidence = await verify(after);
        await shot('t068-'+code+'-'+phase);
        await history('撤销');
        await until(async()=>(await status()).cursor===prior,phase+' undo');
        assert.deepEqual(state(await word()),before,phase+' undo restores every list and indent');
        await history('重做');
        await until(async()=>(await status()).cursor===prior+1,phase+' redo');
        await idle();
        assert.deepEqual(state(await word()),after,phase+' redo');
        assert.equal(hash(file),original);
        steps.push({phase,label,cursor:++cursor,targets:targets.map(n=>({id:id(n),before:before[id(n)],after:after[id(n)]})),evidence,...extra});
        record('t068-'+code,null,{name,steps});
      };
      await clickGlyph(p(index?8:12),3);
      await click(tab('home'));
      if (!index) {
        // The last item under "2." follows a normal paragraph. Only the list
        // item should change level. The ordinary paragraph takes a 1-character step.
        assert.deepEqual(marker(initial['00D']),['201',0,'3.',24]);
        const range = await select(p(12),p(13),2,10,true);
        await act('mixed-list',increase,[12,13],async after=>{
          assert.deepEqual([after['00C'].chars,...marker(after['00D'])],[1,'201',1,'2.B)',48]);
          assert.deepEqual(after['00B'],initial['00B']);
          return [await paper(12,11),await paper(13,48,'2.B)')];
        },{range});
        await select(p(12),p(13),2,10,true);
        await act('mixed-back',decrease,[12,13],async after=>{
          assert.deepEqual([after['00C'].chars,...marker(after['00D'])],[0,'201',0,'3.',24]);
          return [await paper(12,0),await paper(13,24,'3.')];
        });
        const originalMarks = ['1.','1.A)','i.','ii.','1.B)','2.','2.A)','iii.'];
        const promoted = ['1.','1.A)','i.','1.B)','1.C)','2.','2.A)','ii.'];
        const levels = async (phase,label,up) => {
          await clickGlyph(p(7),5);
          await act(phase,label,[4,5,6,7,8,9,10,11],async after=>{
            assert.deepEqual(Array.from({length:8},(_,i)=>after[id(i+4)].label),up?promoted:originalMarks);
            assert.deepEqual(marker(after['007']),['201',up?1:2,up?'1.B)':'ii.',up?48:72]);
            return paper(7,up?48:72,up?'1.B)':'ii.');
          });
        };
        await levels('promote',decrease,true);
        await levels('demote',increase,false);
        await levels('search-up','提升列表级别',true);
        await levels('search-down','降低列表级别',false);
        await clickGlyph(p(11),4);
        await observe(action(increase)+':disabled');
        await click(action(increase));
        await idle();
        assert.equal((await status()).cursor,cursor);
        await clickGlyph(p(4),4);
        await observe(action(decrease)+':disabled');
        await click(action(decrease));
        await idle();
        assert.equal((await status()).cursor,cursor);
        await select(p(11),p(13),2,8,true);
        await act('mixed-limit',increase,[11,12,13],async after=>{
          assert.deepEqual(after['00B'],initial['00B']);
          assert.deepEqual([after['00C'].chars,...marker(after['00D'])],[1,'201',1,'2.B)',48]);
          return [await paper(11,72,'iii.'),await paper(12,11),await paper(13,48,'2.B)')];
        });

        const cell = 33;
        assert.equal(initial['021'].text,'Control desk');
        await clickGlyph(p(cell),3);
        await click(tab('home'));
        const origin = await geometry(cell);
        assert.ok(origin.table?.[1]>0);
        let list;
        for (const [phase,label,level,printed] of [
          ['cell-number','编号',0,'1.'],['cell-increase',increase,1,'1.1.'],
          ['cell-decrease',decrease,0,'1.'],['cell-final',increase,1,'1.1.'],
        ]) {
          await clickGlyph(p(cell),3);
          await act(phase,label,[cell],async after=>{
            list ??= after['021'].list;
            assert.ok(list);
            assert.deepEqual(marker(after['021']),[list,level,printed,36*(level+1)]);
            for (const other of [31,32,34,35,36]) assert.deepEqual(after[id(other)],initial[id(other)]);
            const g = await paper(cell,36*(level+1),printed);
            assert.deepEqual(g.table,origin.table);
            assert.ok(Math.abs(g.x-origin.x-36*(level+1))<.15);
            return g;
          });
        }
      } else {
        if (!await evaluate('Boolean('+ui(left)+')')) {
          await click(tab('view'));
          await click(action('标尺'));
          await observe(left);
          await click(tab('home'));
        }
        await clickGlyph(p(8),3);
        const origin = await paper(8,0,undefined,true);
        for (const [phase,label,step] of [['one',increase,1],['two',increase,2],['one-back',decrease,1]]) {
          await act(phase,label,[8],async after=>{
            assert.equal(after['008'].chars,step);
            assert.equal(after['008'].left,undefined);
            const g = await paper(8,11*step,undefined,true);
            assert.ok(Math.abs(g.x-origin.x-11*step)<.12);
            assert.ok(Math.abs(g.ruler.x-origin.ruler.x-11*step)<.25);
            return g;
          });
        }
        const range = await select(p(7),p(8),2,10,true);
        await act('mixed-sizes',increase,[7,8],async after=>{
          assert.deepEqual([after['007'].chars,after['008'].chars],[1,2]);
          const first=await paper(7,14), second=await paper(8,22);
          assert.ok(first.ruler?.mixed);
          return {first,second};
        },{range});
        const empty = p(13);
        await evaluate(ui(empty)+'.scrollIntoView({block:"center"})');
        await click(empty);
        await idle();
        assert.equal(initial['00D'].text,'');
        await act('empty',increase,[13],async after=>{
          assert.equal(after['00D'].chars,1);
          assert.equal(after['00D'].text,'');
          return paper(13,11,undefined,true);
        });
      }
      const final = state(await word());
      await saveDocument();
      const archive = unzipSync(readFileSync(file)), sourceParts = unzipSync(readFileSync(source));
      const changed = Object.keys(archive).filter(path=>!sourceParts[path] || !Buffer.from(archive[path]).equals(sourceParts[path]));
      assert.deepEqual(changed.sort(),index?['word/document.xml']:['word/document.xml','word/numbering.xml']);
      const xml = strFromU8(archive['word/document.xml']);
      assert.match(xml,/w:leftChars="100"/u);
      if (index) assert.match(xml,/w:leftChars="200"/u);
      await reopenSavedOffice(name,p(index?8:7));
      assert.deepEqual(state(await word()),final);
      if (index) {
        await paper(7,14); await paper(8,22); await paper(13,11);
      } else {
        await paper(7,72,'ii.'); await paper(13,48,'2.B)');
        const cell = await paper(33,72,'1.1.');
        assert.deepEqual(cell.table,steps.at(-1).evidence.table);
        await evaluate(ui(p(33))+'.scrollIntoView({block:"center"})');
      }
      await shot('t068-'+code+'-reopened');
      record('t068-'+code,name,{name,original,compiled:hash(file),changed,steps,final});
      assert.equal(hash(source),original);
    }
    assert.deepEqual(await clipboard.read(),{});
    passed('DOCX-T-068 and DOCX-T-069 plain, mixed, empty, nested and in-cell indentation with ruler and history');
  } finally {
    await clipboard.dispose();
  }
}
