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

export const t161Fixtures = ['docx-02-mixed-sections.docx','docx-11-section-caret.docx','docx-01-operations-handbook.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const paper = '.document-body .office-page[data-document-page]';
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const dimensions = ({width,height,orientation}) => [width,height,orientation];
const structure = w => w.sections.map(s => ({
  range: [s.startBlockIndex,s.endBlockIndex],
  layout: s.pageLayout,
  stories: [...s.headers,...s.footers].map(h => [h.partPath,h.type,h.inherited,h.blocks.map(b => b.text)]),
}));
const body = w => w.blocks.map(b => b.text ?? b.type);

function measure(root, anchor) {
  const node = document.querySelector(anchor).closest('.office-page');
  const pages = [...document.querySelectorAll(root)].map(p => {
    const box = p.getBoundingClientRect();
    const header = p.querySelector('header.word-page-story');
    const r = header?.getBoundingClientRect();
    const px = key => parseFloat(p.style.getPropertyValue('--page-' + key));
    const width = parseFloat(p.style.inlineSize);
    return {
      section:p.dataset.wordSection, index:Number(p.dataset.documentPage),
      width, height:parseFloat(p.style.minBlockSize), left:px('left'), right:px('right'),
      header:header && {text:header.innerText.trim(), x:(r.left-box.left)*width/box.width, width:r.width*width/box.width},
    };
  });
  return {pages, size:[node.getBoundingClientRect().width,node.getBoundingClientRect().height],
    rulers:[parseFloat(document.querySelector('.word-ruler-x:not([hidden])')?.style.width),
      parseFloat(document.querySelector('.word-ruler-y:not([hidden])')?.style.height)]};
}

// Both the direction and size menus must follow the same section after undo, redo and reopening.
export async function setupPaperTest(context, name, prefix) {
  const { evaluate, ui, until, mouseClick, mediaFixture, project, shot, saveDocument, reopenSavedOffice } = context;
  const { scenario, word, clickGlyph, observe, status, select, record, roundtrip, press } = localDocxDriver(context);
  const click = async selector => { await observe(selector); await mouseClick(selector) };
  const action = label => ribbon + ' button[aria-label="' + label + '"]';
  const item = label => '.overlay-layer [role^=menuitem][aria-label="' + label + '"]';
  const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
  const digest = hash(source);
  const id = prefix + '-' + name.slice(5,7);
  const stages = [];
  assert.equal(hash(join(project,name)), digest);
  await scenario(name);
  const original = await word();
  const index = original.sections.length > 1 ? 1 : 0;
  const target = original.sections[index];
  const anchor = paper + ' p[data-paragraph="' + original.blocks[target.startBlockIndex].id + '"]';
  const layout = w => w.sections[index].pageLayout;
  const frames = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const enter = async (reverse=false) => {
    await observe(ribbon);
    await clickGlyph(anchor,2);
    await click(ribbon + ' [data-office-tab=view]');
    if (await evaluate(ui(action('标尺')) + '.ariaPressed!=="true"')) await click(action('标尺'));
    await click(ribbon + ' [data-office-tab=layout]');
    await observe('.word-ruler-y:not([hidden])');
    await frames();
    if (!reverse) return;
    const range = await select(anchor, anchor, 0, 4, true);
    await observe(ribbon + ' .word-centimeters input:disabled');
    assert.equal(range, original.blocks[target.startBlockIndex].text.slice(0,4));
    return range;
  };
  const escape = async () => {
    await press('Escape','Escape',27);
    await until(() => evaluate('!document.querySelector(".overlay-layer [role=menu]")'), 'menu dismissed');
  };
  const geometry = async w => {
    await frames();
    const state = await evaluate('(' + measure.toString() + ')(' + JSON.stringify(paper) + ',' + JSON.stringify(anchor) + ')');
    const near = (a,b) => assert.ok(Math.abs(a-b) < 1, a + ' vs ' + b);
    state.rulers.forEach((v,i) => near(v,state.size[i]));
    for (const p of state.pages) {
      const s = w.sections.find(s => s.id === p.section);
      near(p.width, s.pageLayout.width*4/3);
      near(p.height, s.pageLayout.height*4/3);
      const first = state.pages.find(page => page.section===s.id) === p;
      const story = s.headers.find(h => h.type === (first && s.differentFirstPage ? 'first' : 'default'));
      assert.equal(p.header?.text ?? '', story?.blocks.map(b => b.text).join('') ?? '');
      if (p.header) {
        near(p.header.x, p.left);
        near(p.header.width, p.width - p.left - p.right);
      }
    }
    assert.ok(state.pages.some(p => p.section === target.id));
    return state;
  };
  const apply = async (key, expected, run) => {
    const before = await word(), old = dimensions(layout(before)), position = (await status()).cursor;
    const matches = d => w => dimensions(layout(w)).every((v,i) => v === d[i]);
    await run();
    await until(async () => matches(expected)(await word()), id + ' ' + key + ' applies to section ' + (index+1));
    assert.equal((await status()).cursor, position+1);
    await roundtrip(matches(old),matches(expected));
    const expectedStructure = structure(original);
    expectedStructure[index].layout = {...target.pageLayout, width:expected[0],height:expected[1],orientation:expected[2]};
    const verify = w => {
      assert.deepEqual(body(w), body(original));
      assert.deepEqual(structure(w), expectedStructure);
    };
    const changed = await word();
    verify(changed);
    const rendered = await geometry(changed);
    await shot(id + '-' + key);
    await saveDocument();
    await reopenSavedOffice(name, anchor);
    const saved = await word();
    verify(saved);
    await click('button.document-mode[aria-label="编辑"]');
    await enter();
    const reopened = await geometry(saved);
    assert.deepEqual(reopened.pages, rendered.pages);
    await shot(id + '-' + key + '-reopened');
    stages.push({key, old, expected, rendered, reopened});
  };
  const finish = details => {
    assert.equal(hash(source), digest);
    record(id, name, {name, digest, index, original:structure(original), stages, ...details});
  };
  return {id, original, layout, action, item, click, enter, escape, geometry, apply, finish, word, observe, status};
}

export async function checkDocxT161(context) {
  const { resize, evaluate, ui, shot, toggleMax, passed } = context;
  const clipboard = await installMemoryClipboard(context);
  try {
    await resize(2200,1002);
    for (const name of t161Fixtures) {
      const {id, original, layout, action, item, click, enter, escape, geometry, apply, finish, observe} =
        await setupPaperTest(context,name,'t161');
      const portrait = [612,792,'portrait'], landscape = [792,612,'landscape'];
      const menus = [];
      const direction = async (current, key) => {
        await observe(action(current + '纸张') + '[aria-pressed=true]');
        await click(action('纸张方向'));
        await observe(item(current) + '[role=menuitemradio][aria-checked=true]');
        const icons = [];
        for (const [label,glyph] of [['纵向','rectangle-vertical'],['横向','rectangle-horizontal']]) {
          for (const selector of [item(label),action(label + '纸张')]) {
            const info = await evaluate('(()=>{const node=' + ui(selector) +
              ';const icon=node.querySelector(".icon");return {checked:node.ariaChecked??node.ariaPressed,glyph:icon.style.getPropertyValue("--icon"),visible:icon.offsetWidth>0}})()');
            assert.equal(info.checked, String(current===label));
            assert.ok(info.visible && info.glyph.includes('/' + glyph + '.svg'));
            icons.push(info);
          }
        }
        menus.push({key,current,icons});
        await shot(id + '-' + key + '-menu');
      };
      await enter();
      const initial = await geometry(original);
      if (layout(original).orientation === 'landscape') {
        await direction('横向','initial');
        await escape();
        await apply('portrait-prep',portrait,() => click(action('纵向纸张')));
      }
      const selected = await enter(true);
      await direction('纵向','to-landscape');
      await apply('landscape',landscape,() => click(item('横向')));
      await direction('横向','to-portrait');
      await escape();
      await apply('portrait',portrait,() => click(action('纵向纸张')));
      await apply('landscape-button',landscape,() => click(action('横向纸张')));
      await direction('横向','back');
      await apply('portrait-menu',portrait,() => click(item('纵向')));
      finish({initial,selected,menus});
      await toggleMax(false);
    }
    assert.deepEqual(await clipboard.read(), {});
    passed('DOCX-T-161');
  } finally { await clipboard.dispose() }
}
