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

export const t049Fixtures = ['docx-04-multilingual-formatting.docx','docx-73-south-reach-theme-schemes.docx',
  'docx-73-south-reach-cell-border-priorities.docx'];
const hash = path => createHash('sha256').update(readFileSync(path)).digest('hex');
const ribbon = '.document-ribbon:not([hidden])';
const button = label => ' button[aria-label="'+label+'"]';
const main = ribbon+button('字体颜色');
const arrow = ribbon+button('字体颜色选项');
const panel = '.word-font-palette';
const hex = panel+' input[aria-label="十六进制颜色"]';
const more = panel+button('更多颜色');
const red = '#C00000';
const channels = color => color.slice(1).match(/../gu).map(n=>parseInt(n,16));
const rgb = color => 'rgb('+channels(color).join(', ')+')';
const inks = p => p.runs.flatMap(run=>run.text.split('').map(ch=>({
  ch, ink:run.color?.toUpperCase()??'', theme:run.themeColor??'', bold:!!run.bold, italic:!!run.italic,
  face:run.asciiFont, east:run.eastAsiaFont, size:run.fontSize, underline:run.underlineStyle,
})));
const colored = (before,from,to,ink,theme='') => before.map((item,i)=>i>=from&&i<to ? {...item,ink,theme} : item);

export async function checkDocxT049(context) {
  const { call, evaluate, mediaFixture, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize,
    saveDocument, shot, toggleMax, ui, until } = context;
  const { clickGlyph, history, line, observe, press, record, scenario, select, status, typing, word } = localDocxDriver(context);
  const click = async selector => { await observe(selector); await mouseClick(selector); };
  const idle = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const absent = selector => until(()=>evaluate('!'+ui(selector)),'dismiss '+selector);
  const bar = () => evaluate('getComputedStyle('+ui(main)+',"::after").backgroundColor');
  const selected = () => evaluate('({text:getSelection().toString(),direction:getSelection().direction})');
  const palette = async () => {
    await click(arrow+':enabled');
    await observe(panel+' [aria-label="自动"]');
    await evaluate('Promise.allSettled('+ui(panel)+'.getAnimations().map(animation=>animation.finished))');
    return evaluate(`[...${ui(panel)}.querySelectorAll('fieldset')].map(group=>({
      name:group.querySelector('legend').textContent,items:[...group.querySelectorAll('button')].map(node=>({
        title:node.ariaLabel,theme:node.dataset.wordThemeColor??'',pressed:node.ariaPressed==='true',
        rgb:getComputedStyle(node).backgroundColor,
      })),
    }))`);
  };
  const close = async () => {
    await press('Escape','Escape',27);
    await absent(panel);
    await until(()=>evaluate('!CSS.highlights.has("word-color-preview")'),'remove color preview');
  };
  const clipboard = await installMemoryClipboard(context);
  try {
    await resize(1760,1002);
    for (const [index,name] of t049Fixtures.entries()) {
      const code = ['04','73t','73'][index];
      const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name), file = join(project,name);
      const original = hash(source), a = statSync(source), b = statSync(file);
      assert.ok(a.ino!==b.ino || a.dev!==b.dev);
      assert.equal(hash(file),original);
      if (index) await toggleMax(false);
      await scenario(name);
      const initial = await word();
      const ids = [['E0000003','E0000004'],['00007357'],['E0000000']][index];
      const [p,q] = ids.map(line);
      const blocks = doc => ids.map(id=>doc.blocks.find(item=>item.id==='word:para:'+id));
      const model = doc => blocks(doc).map(inks);
      const log = [], menus = [];
      let current = model(initial), cursor = (await status()).cursor;
      await clickGlyph(p,2);
      await click(ribbon+' [data-office-tab="home"]');
      await observe(main+':enabled');
      assert.equal(await bar(),rgb('#FF0000'));
      const paint = async (phase,expected,at,disk=original) => {
        await until(async()=>(await status()).cursor===at,code+' '+phase+' history '+at);
        assert.deepEqual(model(await word()),expected,code+' '+phase+' character and formatting ranges '+JSON.stringify(await selected()));
        const paper = await until(async()=>{
          const runs = await evaluate(`(${JSON.stringify(ids.map(line))}).map(selector=>
            [...document.querySelectorAll(selector+' .word-run')].flatMap(node=>
              node.textContent.split('').map(ch=>[ch,getComputedStyle(node).color])))`);
          return runs.every((group,n)=>group.length===expected[n].length && group.every(([ch,c],i)=>{
            const item = expected[n][i];
            return ch===item.ch && (!item.ink.startsWith('#') || c===rgb(item.ink));
          })) && runs;
        },code+' '+phase+' painted text');
        assert.equal(hash(file),disk);
        log.push({phase,cursor:at,paper});
      };
      const commit = async (phase,expected,apply,range) => {
        await apply();
        await absent(panel);
        await paint(phase,expected,cursor+1);
        if (range) await until(async()=>{
          const actual = await selected();
          return actual.direction==='backward' && actual.text===range;
        },phase+' retains the full backward selection');
        await shot('t049-'+code+'-'+phase);
        await history('撤销'); await paint('undo-'+phase,current,cursor);
        await history('重做'); await paint('redo-'+phase,expected,++cursor);
        await idle();
        current = expected;
      };
      const [first,second] = blocks(initial);
      if (code==='04') {
        const span = await select(p,p,0,4,true);
        const groups = await palette();
        menus.push(groups);
        assert.deepEqual(groups.map(g=>g.name),['主题色','标准色','渐变填充']);
        const chip = panel+button(red);
        await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(chip)});
        await until(()=>evaluate('CSS.highlights.has("word-color-preview")'),'hover previews deep red');
        await shot('t049-04-hover');
        await close();
        assert.deepEqual(await selected(),{text:span,direction:'backward'});
        assert.equal((await status()).cursor,cursor);
        assert.equal(await bar(),rgb('#FF0000'));
        await palette();
        await commit('deep-red',[colored(current[0],0,4,red),current[1]],()=>click(chip),span);
        await select(q,q,0,2,true);
        await until(async()=>await bar()===rgb(red),'deep red retained when moving between paragraphs');
        await commit('second',[current[0],colored(current[1],0,2,red)],()=>click(main));
        const from=6, to=second.text.indexOf('Español')+3;
        const mixed = await select(p,q,from,to,true);
        assert.ok(mixed.includes('Bold') && mixed.endsWith('Esp'));
        await observe(arrow+'[data-word-mixed-color]');
        const selectedColors = await palette();
        menus.push(selectedColors);
        assert.equal(selectedColors.flatMap(g=>g.items).some(item=>item.pressed),false);
        await close();
        assert.deepEqual(await selected(),{text:mixed,direction:'backward'});
        await commit('mixed',[colored(current[0],from,first.text.length,red),colored(current[1],0,to,red)],()=>click(main),mixed);
        const point=5;
        await clickGlyph(p,point);
        await click(main);
        await idle();
        assert.equal((await status()).cursor,cursor);
        assert.deepEqual(model(await word()),current);
        const inserted = current[0].slice();
        inserted.splice(point,0,{...inserted[point],ch:'墨',ink:red});
        await commit('typing',[inserted,current[1]],()=>typing('墨'));
      } else if (code==='73t') {
        assert.equal(first.text,'Manual accent stays put');
        const accent = '#'+initial.themePalette.palette.accent1;
        assert.equal(accent,'#376698');
        const themeText = await select(p,p,0,6,true);
        const themed = await palette();
        menus.push(themed);
        assert.deepEqual(themed.map(g=>g.name),['主题色','标准色','渐变填充','最近使用']);
        assert.equal(themed[0].items.find(item=>item.theme==='accent1').rgb,rgb(accent));
        assert.equal(themed.find(g=>g.name==='最近使用').items[0].title,red);
        await shot('t049-73t-theme-menu');
        await commit('theme',[colored(current[0],0,6,accent,'accent1')],
          ()=>click(panel+' [data-word-theme-color="accent1"]'),themeText);
        const fixedText = await select(p,p,6,13,true);
        const pending = await palette();
        menus.push(pending);
        const fillHex = async value => {
          await click(hex);
          await evaluate(ui(hex)+'.select()');
          await typing(value);
          assert.equal(await evaluate(ui(hex)+'.value'),value);
        };
        await fillHex('xyz');
        assert.equal(await evaluate(ui(hex)+'.getAttribute("aria-invalid")'),'true');
        assert.equal(await evaluate(ui(panel+button('应用自定义颜色'))+'.disabled'),true);
        await close();
        await palette();
        await click(more);
        await observe(panel+'.word-more-colors');
        await fillHex('#2E63A1');
        await until(()=>evaluate('CSS.highlights.has("word-color-preview")'),'custom color preview');
        const channelValues = () => evaluate(`[...${ui(panel)}.querySelectorAll('input[type=number]')].map(n=>n.valueAsNumber)`);
        assert.deepEqual(await channelValues(),channels('#2E63A1'));
        await shot('t049-73t-preview');
        await click(panel+button('取消'));
        await absent(panel);
        assert.equal(await evaluate('CSS.highlights.has("word-color-preview")'),false);
        assert.deepEqual(await selected(),{text:fixedText,direction:'backward'});
        assert.equal(await bar(),rgb(accent));
        await paint('cancel-custom',current,cursor);
        const afterCancel = await palette();
        assert.deepEqual(afterCancel,pending);
        assert.ok(!afterCancel.find(g=>g.name==='最近使用').items.some(item=>item.title==='#2E63A1'));
        await click(more);
        await fillHex(accent);
        assert.deepEqual(await channelValues(),channels(accent));
        assert.equal(await evaluate('getComputedStyle('+ui('.word-custom-color-sample')+').backgroundColor'),rgb(accent));
        await shot('t049-73t-custom');
        await commit('fixed',[colored(current[0],6,13,accent)],()=>click(panel+button('确定')),fixedText);
        for (const [label,from,to,theme] of [['theme',0,6,'accent1'],['fixed',6,13,''],['mixed',0,13,null]]) {
          await select(p,p,from,to,true);
          const groups = await palette();
          menus.push(groups);
          assert.deepEqual(groups.find(g=>g.name==='最近使用').items.slice(0,2).map(item=>[item.title,item.theme]),[[accent,''],[accent,'accent1']]);
          const checked = groups.flatMap(g=>g.items.filter(item=>item.pressed));
          assert.deepEqual(checked.map(item=>item.theme),theme===null?[]:[theme]);
          assert.equal(await evaluate(ui(arrow)+'.hasAttribute("data-word-mixed-color")'),theme===null);
          await shot('t049-73t-'+label+'-active');
          await close();
        }
        for (const [label,from,to,action] of [['auto',14,19,'自动'],['clear',20,23,'无色']]) {
          const span = await select(p,p,from,to,true);
          assert.deepEqual(await selected(),{text:span,direction:'backward'});
          await palette();
          await commit(label,[colored(current[0],from,to,'')],()=>click(panel+button(action)),span);
        }
      } else {
        assert.equal(first.text,'South reach inspection boundaries');
        const accent = '#'+initial.themePalette.palette.accent1;
        assert.equal(accent,'#4F81BD');
        for (const [phase,from,to,ink,theme] of [['fixed',0,5,'#376698',''],['theme',6,11,accent,'accent1']]) {
          const text = await select(p,p,from,to,true);
          const groups = await palette();
          menus.push(groups);
          const recent = groups.find(g=>g.name==='最近使用');
          assert.ok(recent.items.some(item=>item.title===ink && item.theme===theme));
          await shot('t049-73-recent-menu-'+phase);
          const recentGroup = panel+' fieldset:last-of-type';
          await commit('recent-'+phase,[colored(current[0],from,to,ink,theme)],
            ()=>click(recentGroup+button(ink)),text);
        }
        const span = await select(p,p,12,22,true);
        assert.equal(await bar(),rgb(accent));
        await commit('reuse-theme',[colored(current[0],12,22,accent,'accent1')],()=>click(main),span);
      }
      await saveDocument();
      const saved = unzipSync(readFileSync(file)), untouched = unzipSync(readFileSync(source));
      assert.deepEqual(Object.keys(saved).sort(),Object.keys(untouched).sort());
      for (const part in saved) if (part!=='word/document.xml') assert.deepEqual(saved[part],untouched[part],part);
      const xml = strFromU8(saved['word/document.xml']);
      const nativeRun = text => {
        const run = [...xml.matchAll(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/gu)].find(m=>m[0].includes('>'+text+'</w:t>'))?.[0];
        assert.ok(run,'serialized run for '+text);
        return run;
      };
      if (code==='73t') {
        assert.match(nativeRun('Manual'),/<w:color\b[^>]*w:val="376698"[^>]*w:themeColor="accent1"/u);
        assert.match(nativeRun(' accent'),/<w:color w:val="376698"\s*\/>/iu);
        assert.match(nativeRun('stays'),/<w:color w:val="auto"\s*\/>/u);
        assert.doesNotMatch(nativeRun('put'),/<w:color\b/u);
      } else if (code==='73') {
        assert.match(nativeRun('South'),/<w:color w:val="376698"\s*\/>/iu);
        for (const token of ['reach','inspection']) {
          assert.match(nativeRun(token),/<w:color\b[^>]*w:val="4F81BD"[^>]*w:themeColor="accent1"/iu);
        }
      } else assert.match(xml,/<w:color w:val="C00000"\s*\/>/iu);
      const compiled = hash(file);
      assert.notEqual(compiled,original);
      await reopenSavedOffice(name,p);
      const reopened = await word();
      await paint('reopened',current,0,compiled);
      await shot('t049-'+code+'-reopened');
      record('t049-'+code,name,{name,ids,log,menus,after:blocks(reopened),source:original,compiled});
      assert.equal(hash(source),original);
    }
    assert.deepEqual(await clipboard.read(),{});
    passed('DOCX-T-049 and DOCX-T-050 font color split, themed and fixed colors, recent picks and custom cancellation');
  } finally {
    await clipboard.dispose();
  }
}
