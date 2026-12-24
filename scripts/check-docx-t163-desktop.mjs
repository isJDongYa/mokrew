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
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t163Fixtures = ['docx-01-operations-handbook.docx','docx-10-section-columns-and-breaks.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const paper = '.document-body .office-page';
const dialog = 'dialog.word-settings[open]';
const menu = '.overlay-layer [role=menu]';
const item = title => menu + ' [role^=menuitem][aria-label="' + title + '"]';
const titles = ['一栏','两栏','三栏','偏左','偏右','更多分栏'];
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const whole = w => w.blocks.map(b => b.text ?? b.type).join('');
const sections = w => w.sections.map(s => [s.startBlockIndex,s.endBlockIndex,s.pageLayout]);
const near = (x,y) => assert.ok(Math.abs(x-y) < .1, x + ' vs ' + y);

function menuState(root) {
  return [...document.querySelectorAll(root + ' [role^=menuitem]')].map(n => ({
    name:n.ariaLabel, checked:n.ariaChecked==='true', disabled:n.disabled, hint:n.getAttribute('aria-description'),
    widths:[...n.querySelectorAll('.word-column-preset > span')].map(s => s.getBoundingClientRect().width),
  }));
}

function paperState(root,id) {
  return [...document.querySelectorAll(root+' .word-section-flow[data-word-section="'+id+'"]')].map(band => {
    const area = band.getBoundingClientRect(), scale = area.width / parseFloat(getComputedStyle(band).width);
    return {
      page:Number(band.closest('[data-document-page]').dataset.documentPage),
      columns:[...band.querySelectorAll(':scope > .word-column')].map(c => {
        const r = c.getBoundingClientRect(), factor = .75/scale;
        return {x:(r.left-area.left)*factor, width:r.width*factor, gap:parseFloat(c.style.marginInlineEnd)*.75,
          rule:parseFloat(c.style.getPropertyValue('--word-column-rule')||0)*.75,
          content:[...c.querySelectorAll('[data-paragraph]')].map(p => p.textContent)};
      }),
    };
  });
}

export async function checkDocxT163(context) {
  const { resize, mouseClick, evaluate, ui, shot, until, project, mediaFixture, saveDocument, reopenSavedOffice, toggleMax, passed } = context;
  const { scenario, word, observe, clickGlyph, status, line, select, fill, submit, roundtrip, press, record } = localDocxDriver(context);
  const clipboard = await installMemoryClipboard(context);
  const click = async selector => { await observe(selector); await mouseClick(selector) };
  const read = key => evaluate(ui(dialog+' [name="'+key+'"]')+'.value');
  const close = async selector => {
    await press('Escape','Escape',27);
    await until(() => evaluate('!document.querySelector('+JSON.stringify(selector)+')'), 'dismiss ' + selector);
  };
  const more = async () => {
    await click(item('更多分栏')+':enabled');
    await observe(dialog+' [role=tab][aria-label="分栏"][aria-selected=true]');
    return {preset:await read('preset'), scope:await read('scope'), count:Number(await read('count')), spacing:Number(await read('spacing'))};
  };
  const verifyBand = async section => {
    const {columns:cols,width,margins,gutter} = section.pageLayout;
    const available = width-margins.left-margins.right-gutter;
    const equalWidth = (available-(cols.count-1)*cols.spacing)/cols.count;
    const rendered = await evaluate('('+paperState.toString()+')('+JSON.stringify(paper)+','+JSON.stringify(section.id)+')');
    assert.ok(rendered.length, 'missing continuous section ' + section.id);
    for (const band of rendered) {
      assert.equal(band.columns.length,cols.count);
      let offset = 0;
      for (const [n,c] of band.columns.entries()) {
        const gap = n===cols.count-1 ? 0 : cols.items?.[n]?.spacing ?? cols.spacing;
        near(c.x,offset);
        near(c.width,cols.items?.[n]?.width ?? equalWidth);
        near(c.gap,gap);
        near(c.rule,cols.separator ? gap/2 : 0);
        offset += c.width + c.gap;
      }
      near(offset,available);
    }
    return rendered;
  };
  try {
    await resize(1760,1002);
    for (const [many,name] of t163Fixtures.entries()) {
      const id = 't163-' + name.slice(5,7);
      const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
      const digest = hash(source);
      assert.equal(hash(join(project,name)),digest);
      await scenario(name);
      const original = await word(), baseline = await status();
      const anchor = line(many ? 'E0000005' : 'E0000004');
      const menus = [], steps = [];
      const activate = async target => {
        await observe(ribbon);
        await clickGlyph(target,2);
        await click(ribbon+' [data-office-tab=layout]');
      };
      const open = async (key,checked,blocked=false) => {
        await click(ribbon+' button[aria-label="分栏"]:enabled');
        await observe(item('更多分栏'));
        const entries = await evaluate('('+menuState.toString()+')('+JSON.stringify(menu)+')');
        assert.deepEqual(entries.map(n=>n.name),titles);
        assert.ok(entries.every(n=>n.disabled===blocked && (!blocked || n.hint?.includes('同一节'))));
        if (!blocked) assert.deepEqual(entries.filter(n=>n.checked).map(n=>n.name),checked?[checked]:[]);
        assert.deepEqual(entries.map(n=>n.widths.length),[1,2,3,2,2,0]);
        assert.ok(entries.flatMap(n=>n.widths).every(v=>v>0));
        near(entries[3].widths[0]/entries[3].widths[1],.5);
        near(entries[4].widths[0]/entries[4].widths[1],2);
        menus.push({key,entries});
        await shot(id+'-'+key+'-menu');
      };
      const apply = async (key,run,index,check) => {
        const before = await word();
        const cursor = (await status()).cursor;
        await run();
        await until(async () => (await status()).cursor===cursor+1, key+' writes a single undo step');
        const after = await word();
        check(after,before);
        const same = expected => w => JSON.stringify(sections(w))===JSON.stringify(sections(expected)) && whole(w)===whole(original);
        await roundtrip(same(before),same(after));
        const rendered = await verifyBand(after.sections[index]);
        if (many && index===1 && after.sections[1].pageLayout.columns.count>1) {
          assert.ok(rendered[0].columns[0].content.some(t=>t.startsWith('Column A')));
          assert.ok(rendered[0].columns[1].content.some(t=>t.startsWith('Column B')));
        }
        await shot(id+'-'+key);
        await saveDocument();
        await reopenSavedOffice(name,paper);
        const saved = await word();
        assert.deepEqual(sections(saved),sections(after));
        assert.equal(whole(saved),whole(original));
        assert.deepEqual(await verifyBand(saved.sections[index]),rendered);
        await shot(id+'-'+key+'-reopened');
        steps.push({key,cursor,after:sections(saved),rendered});
        await click('button.document-mode[aria-label="编辑"]');
      };

      const unsafe = many ? line('E0000001') : line('E0000015');
      await activate(unsafe);
      const blocked = await select(unsafe,many ? anchor : unsafe,0,4,true);
      await open(many ? 'cross-section' : 'cell',null,true);
      await close(menu);
      assert.equal((await status()).cursor,baseline.cursor);
      assert.deepEqual(sections(await word()),sections(original));
      const initial = many ? await verifyBand(original.sections[1]) : null;
      if (many) {
        assert.deepEqual(original.sections.map(s=>s.pageLayout.sectionStart),['nextPage','continuous','oddPage','evenPage','evenPage']);
        assert.deepEqual(initial[0].columns.map(c=>Math.round(c.width)),[190,260]);
        let previous;
        for (const [label,count,ratio] of [['两栏',2],['三栏',3],['偏左',2,.5],['偏右',2,2],['一栏',1]]) {
          await activate(anchor);
          await open(label,previous);
          await apply(label,()=>click(item(label)),1,(after,before) => {
            const cols = after.sections[1].pageLayout.columns;
            assert.equal(cols.count,count);
            assert.equal(cols.spacing,34);
            assert.equal(cols.separator,count>1);
            if (ratio) near(cols.items[0].width/cols.items[1].width,ratio);
            else assert.ok(!cols.items);
            const untouched = w=>sections(w).filter((s,i)=>i!==1);
            assert.deepEqual(untouched(after),untouched(before));
          });
          previous=label;
        }
        await activate(anchor);
        await open('custom','一栏');
        const details = await more();
        assert.deepEqual(details,{preset:'1',scope:'one',count:1,spacing:34});
        await fill('count',2);
        await fill('equal',false);
        await fill('s0',20);
        await fill('w0',174);
        await fill('separator',true);
        assert.equal(await read('w1'),'290');
        await shot(id+'-custom-draft');
        await apply('custom',submit,1,after => {
          assert.deepEqual(after.sections[1].pageLayout.columns.items,[{width:174,spacing:20},{width:290}]);
          assert.equal(after.sections[1].pageLayout.columns.separator,true);
        });
      }
      await activate(anchor);
      const end = many ? 38 : 9;
      const selected = await select(anchor,anchor,2,end,true);
      await open('selection',many ? null : '一栏');
      const scope = await more();
      assert.equal(scope.scope,'selection');
      await fill('preset','3');
      await fill('spacing',16);
      await shot(id+'-selection-draft');
      await close(dialog);
      await until(()=>evaluate('getSelection().direction==="backward" && getSelection().toString()==='+JSON.stringify(selected)), 'reverse selection after Escape');
      await open('selection-again',many ? null : '一栏');
      if (many) {
        assert.equal((await more()).scope,'selection');
        await fill('preset','3');
        await fill('spacing',16);
      }
      const sourceIndex = many ? 5 : 4;
      await apply('selection',many ? submit : ()=>click(item('两栏')),many+1,(after,before)=>{
        assert.equal(after.sections.length,before.sections.length+2);
        const range = after.sections[many+1];
        assert.deepEqual([range.startBlockIndex,range.endBlockIndex],[sourceIndex+1,sourceIndex+2]);
        assert.equal(after.blocks[range.startBlockIndex].text,selected);
        assert.equal(after.blocks.slice(sourceIndex,sourceIndex+3).map(p=>p.text).join(''),before.blocks[sourceIndex].text);
        assert.equal(range.pageLayout.sectionStart,'continuous');
        assert.equal(after.sections[many+2].pageLayout.sectionStart,'continuous');
        assert.equal(range.pageLayout.columns.count,many ? 3 : 2);
        assert.equal(range.pageLayout.columns.spacing,many ? 16 : 36);
        assert.deepEqual(after.sections[many].pageLayout.columns,before.sections[many].pageLayout.columns);
        assert.deepEqual(after.sections[many+2].pageLayout.columns,before.sections[many].pageLayout.columns);
        assert.deepEqual(after.sections.slice(many+3).map(s=>s.pageLayout),before.sections.slice(many+1).map(s=>s.pageLayout));
      });
      assert.equal(hash(source),digest);
      record(id,name,{name,digest,blocked,initial,selected,scope,steps,menus});
      await toggleMax(false);
    }
    assert.deepEqual(await clipboard.read(),{});
    passed('DOCX-T-163');
  } finally { await clipboard.dispose() }
}
