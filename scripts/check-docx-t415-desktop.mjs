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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { chooseWorkbenchTheme, localDocxDriver } from './check-docx-visual-desktop.mjs';
import { collectDownloads, renderedPages } from './check-docx-theme-print-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t415Fixtures = ['docx-73-south-reach-cell-border-priorities.docx','docx-73-south-reach-theme-schemes.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const action = name => ribbon + ' button[aria-label="' + name + '"]';
const tab = id => ribbon + ' [data-office-tab="' + id + '"]';
const menu = '.overlay-layer [role=menu]';
const modal = 'dialog.word-settings[open]';
const sheet = '.document-body .office-page[data-document-page="1"]';
const palette = '.overlay-layer .word-font-palette';
const form = '.overlay-layer .form-popover';
const preview = 'dialog.word-print-preview[open][aria-label="导出 PDF"]';
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const rgb = value => 'rgb(' + value.replace('#','').match(/../g).map(v=>parseInt(v,16)).join(', ') + ')';

function paperState(root) {
  const page = document.querySelector(root);
  const authored = [...page.querySelectorAll('p[data-paragraph]')].filter(p=>!p.closest('header,footer')).map(p => {
    const run = p.querySelector('.word-run') ?? p;
    const css = getComputedStyle(run);
    return {id:p.dataset.paragraph,text:p.textContent,foreground:css.color,font:css.fontFamily,size:css.fontSize};
  });
  const tables = [...page.querySelectorAll('table')].map(t => ({
    title:t.ariaLabel, collapse:getComputedStyle(t).borderCollapse,
    rows:[...t.rows].map(row=>[...row.cells].map(cell=>{
      const style = getComputedStyle(cell);
      return ['top','right','bottom','left'].map(key => [
        style.getPropertyValue('border-'+key+'-style'),style.getPropertyValue('border-'+key+'-width'),
        style.getPropertyValue('border-'+key+'-color')]);
    })),
  }));
  return {background:getComputedStyle(page).backgroundColor,authored,tables};
}

function chromeState(selector) {
  const node = document.querySelector(selector);
  const style = getComputedStyle(node);
  const r = node.getBoundingClientRect();
  return {background:style.backgroundColor,ink:style.color,border:style.borderColor,
    opacity:Number(style.opacity),hovered:node.matches(':hover'),disabled:node.matches(':disabled'),
    visible:r.height>0 && r.width>0 && r.x>=0 && r.right<=innerWidth+1 && r.y>=0 && r.bottom<=innerHeight+1};
}

async function pdfColors(bytes) {
  const task = getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
  try {
    const page = await (await task.promise).getPage(1);
    const ops = await page.getOperatorList(), colors = new Set();
    ops.fnArray.forEach((op,i)=>{
      if (op===OPS.setFillRGBColor || op===OPS.setStrokeRGBColor) colors.add(String(ops.argsArray[i][0]).toUpperCase());
    });
    return [...colors].sort();
  } finally { await task.destroy() }
}

// The desktop exports through its local PDF service. Capture the resulting Blob in memory.
async function exportPaper(context, key, click, observe, exit, paperColor, baseline) {
  const { evaluate, shot, until, savedChecklistSamples, ui } = context;
  await evaluate('('+collectDownloads.toString()+')()');
  try {
    await click(action('导出 PDF'));
    await observe(preview+' [data-word-print-export-pdf]:enabled');
    assert.equal(await evaluate('document.querySelectorAll("dialog.word-print-preview .word-table-handles,dialog.word-print-preview .word-paragraph-grip").length'),0);
    const background = preview+' input[data-word-print-option="background"]';
    const paper = preview+' .word-print-sheets .word-print-sheet > .word-print-paper';
    const capture = async (id, color) => {
      await observe(preview+' [data-word-print-export-pdf]:enabled');
      await until(async ()=>await evaluate('getComputedStyle('+ui(paper)+').backgroundColor')===rgb(color),id+' paper color');
      // Match the editor at 100% so Chromium rounds thin borders to the same device pixels.
      await click(preview+' [data-word-print-zoom] + button');
      assert.equal(await evaluate(ui(preview+' [data-word-print-zoom]')+'.value'),'100%');
      const printed = await evaluate('('+paperState.toString()+')('+JSON.stringify(paper)+')');
      assert.deepEqual(printed,{...baseline,background:rgb(color)},id+' preview and authored content');
      await shot(id+'-pdf');
      await evaluate('window.docxThemePdf=null');
      await click(preview+' [data-word-print-export-pdf]:enabled');
      await until(()=>evaluate('typeof window.docxThemePdf==="string"'),id+' PDF download');
      const bytes = Buffer.from(await evaluate('window.docxThemePdf'),'base64');
      if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,id+'.pdf'),bytes);
      const pages = await renderedPages(bytes);
      const colors = await pdfColors(bytes);
      assert.equal(pages.length,1);
      assert.ok(colors.includes('#'+color),id+' missing #'+color);
      return {pages,colors};
    };
    assert.equal(await evaluate(ui(background)+'.checked'),false);
    let plain;
    if (paperColor) {
      plain = await capture(key+'-plain','FFFFFF');
      assert.ok(!plain.colors.includes('#'+paperColor));
      await click(background);
      await observe(background+':checked');
    }
    const result = await capture(key,paperColor??'FFFFFF');
    if (plain) {
      assert.equal(plain.pages[0].text,result.pages[0].text);
      assert.notEqual(plain.pages[0].raster,result.pages[0].raster);
    }
    await click(preview+' button[aria-label="关闭"]');
    await exit(preview,false);
    return {...result,plain};
  } finally { await evaluate('window.docxFinishTheme()') }
}

export async function checkDocxT415(context) {
  const { resize, mouseClick, mousePoint, evaluate, ui, shot, until, call, project, mediaFixture, toggleMax, passed } = context;
  const { scenario, word, clickGlyph, observe, status, line, select, press, record } = localDocxDriver(context);
  const clipboard = await installMemoryClipboard(context);
  const click = async selector => { await observe(selector); await mouseClick(selector) };
  const idle = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const read = (fn,selector) => evaluate('('+fn.toString()+')('+JSON.stringify(selector)+')');
  const exit = async (selector, escape=true) => {
    if (escape) await press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(selector)+')'),'dismiss '+selector);
  };
  const control = async selector => {
    await observe(selector);
    await idle();
    await until(async () => {
      const { opacity, disabled } = await read(chromeState,selector);
      return disabled ? opacity>0 : opacity===1;
    },selector+' fully visible');
    const info = await read(chromeState,selector);
    assert.ok(info.visible,selector+' '+JSON.stringify(info));
    return info;
  };
  try {
    await resize(2040,1002);
    for (const [themed,name] of t415Fixtures.entries()) {
      const id = themed ? 't415-73t' : 't415-73';
      const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
      const digest = hash(source);
      assert.equal(hash(join(project,name)),digest);
      await scenario(name);
      const original = await word(), start = await status();
      const {palette:authored,colorName} = original.themePalette;
      const target = line(themed?'00007351':'E0000000');
      const baseline = await read(paperState,sheet);
      const heading = original.blocks[0];
      assert.equal(baseline.background,rgb(original.pageBackground??'FFFFFF'));
      for (const b of original.blocks.filter(b=>b.type==='paragraph')) {
        const run = b.runs.find(r=>r.text);
        const actual = baseline.authored.find(p=>p.id===b.id);
        assert.equal(actual.text,b.text);
        if (run?.color) assert.equal(actual.foreground,rgb(run.color));
      }
      if (themed) {
        assert.equal(authored.accent1,'376698');
        assert.equal(heading.runs[0].color,'#'+authored.accent1);
      } else {
        const [collapsed,merged,spaced] = baseline.tables;
        const blue = rgb('234ED1');
        assert.equal(collapsed.rows[0][0][1][0],'double');
        assert.equal(collapsed.rows[0][0][1][2],blue);
        assert.deepEqual(collapsed.rows[0][0][1],collapsed.rows[0][1][3]);
        assert.equal(collapsed.rows[0][1][1][2],rgb('137340'));
        assert.equal(collapsed.rows[1][0][1][0],'hidden');
        assert.equal(merged.rows[1][0][0][2],blue);
        assert.equal(merged.rows[1][1][0][2],rgb('D83A21'));
        assert.equal(spaced.collapse,'separate');
        assert.equal(spaced.rows[0][0][1][2],rgb('D83A21'));
        assert.equal(spaced.rows[0][1][3][2],blue);
      }
      const unchanged = async () => {
        const now = await status();
        for (const k of ['revision','cursor','dirty','path','canUndo','canRedo']) assert.equal(now[k],start[k]);
        const actual = await word();
        assert.deepEqual(actual.themePalette,original.themePalette);
        assert.deepEqual(actual.blocks,original.blocks);
        assert.deepEqual(actual.sections,original.sections);
        assert.equal(actual.pageBackground,original.pageBackground);
        assert.deepEqual(await read(paperState,sheet),baseline);
        assert.equal(hash(join(project,name)),digest);
      };
      const variants = [];
      for (const theme of ['light','dark']) {
        const key = id+'-'+theme;
        await chooseWorkbenchTheme(context,theme);
        await observe(action('重做')+':disabled');
        await unchanged();
        const controls = {};
        const grip = themed ? '.word-paragraph-grip:not([hidden])' :
          '.word-table-handles:not([hidden]) [data-word-table-handle=move]:not([hidden])';
        const point = await clickGlyph(themed ? target : line('00007310'),2);
        await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
        await observe(grip);
        await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(grip)});
        controls.handle = await control(grip);
        assert.ok(controls.handle.hovered);
        controls.disabled = await control(action('重做'));
        assert.ok(controls.disabled.disabled && controls.disabled.opacity<1);
        controls.ribbon = await control(ribbon);
        await shot(key+'-handle');
        await clickGlyph(target,2);
        await click(tab('home'));
        const selected = await select(target,target,0,5,true);
        assert.equal(selected,heading.text.slice(0,5));
        await click(action('文字高亮选项'));
        await observe(menu+' [aria-label="黄色"]');
        controls.menu = await control(menu);
        await shot(key+'-highlight');
        await exit(menu);
        await click(action('字体颜色选项'));
        controls.palette = await control(palette);
        const chips = await evaluate('[...'+ui(palette)+'.querySelectorAll("fieldset:first-of-type [data-word-theme-color]:not([data-word-tint]):not([data-word-shade])")].map(n=>[n.dataset.wordThemeColor,getComputedStyle(n).backgroundColor])');
        const slots = {dk1:'dark1',lt1:'light1',dk2:'dark2',lt2:'light2',hlink:'hyperlink',folHlink:'followedHyperlink'};
        assert.equal(chips.length,12);
        assert.deepEqual(chips.sort(),Object.entries(authored).map(([key,value])=>[slots[key]??key,rgb(value)]).sort());
        assert.equal(await evaluate(ui(palette)+'.querySelectorAll("fieldset:first-of-type :is([data-word-tint],[data-word-shade])").length'),50);
        await shot(key+'-palette');
        await exit(palette);
        await click(action('字体设置'));
        controls.dialog = await control(modal);
        await shot(key+'-dialog');
        await exit(modal);
        await click(tab('design'));
        const pageInput = ribbon+' input[aria-label="页面颜色"]';
        await observe(pageInput);
        const pageColor = await evaluate(ui(pageInput)+'.value');
        if (original.pageBackground) assert.equal(pageColor,'#'+original.pageBackground.toLowerCase());
        const clearDisabled = await evaluate(ui(action('清除页面颜色'))+'.disabled');
        assert.equal(clearDisabled,!original.pageBackground);
        await click(action('主题颜色'));
        controls.scheme = await control(form);
        const scheme = await evaluate('[...'+ui(form)+'.querySelectorAll("input")].map(n=>[n.ariaLabel,n.value])');
        assert.equal(scheme[0][1],colorName);
        assert.deepEqual(scheme.slice(1).map(([,v])=>v.toUpperCase()),Object.values(authored).map(v=>'#'+v));
        await shot(key+'-scheme');
        await exit(form);
        await clickGlyph(target,2);
        await unchanged();
        const pdf = await exportPaper(context,key,click,observe,exit,original.pageBackground,baseline);
        const expectedColors = ['#'+(original.pageBackground??'FFFFFF'),'#'+authored.accent1,
          ...original.blocks.flatMap(b=>b.runs??[]).map(r=>r.color).filter(Boolean),
          ...(themed ? [] : ['#234ED1','#137340','#D83A21','#A13C83','#224466','#101030'])];
        for (const color of new Set(expectedColors)) assert.ok(pdf.colors.includes(color.toUpperCase()),key+' missing '+color+' '+JSON.stringify(pdf.colors));
        await unchanged();
        variants.push({theme,controls,chips,scheme,pageColor,clearDisabled,pdf});
      }
      const [light,dark] = variants;
      for (const key of ['handle','menu','palette','dialog','scheme','ribbon']) {
        assert.notEqual(light.controls[key].background,dark.controls[key].background,key+' follows workbench');
      }
      assert.notEqual(light.controls.disabled.ink,dark.controls.disabled.ink);
      assert.deepEqual(light.chips,dark.chips);
      assert.deepEqual(light.scheme,dark.scheme);
      // Chromium paints a workbench-colored underlay before fully opaque paper.
      // Compare visible PDF pixels, including paper, and the full extracted text.
      assert.deepEqual(light.pdf.pages,dark.pdf.pages);
      assert.deepEqual(light.pdf.plain?.pages,dark.pdf.plain?.pages);
      assert.equal(hash(source),digest);
      record(id,name,{name,digest,baseline,authored,variants});
      await toggleMax(false);
    }
    assert.deepEqual(await clipboard.read(),{});
    passed('DOCX-T-415');
  } finally { await clipboard.dispose() }
}
