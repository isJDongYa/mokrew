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

export const t157Fixtures = ['docx-01-operations-handbook.docx', 'docx-12-footnotes-across-pages.docx',
  'docx-02-mixed-sections.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const field = ribbon + ' .word-centimeters input[aria-label="下（厘米）"]';
const paper = '.document-body .office-page';
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const cm = points => Number((points * 2.54 / 72).toFixed(2));
const margins = w => w.sections.map(s => cm(s.pageLayout.margins.bottom));
const content = w => ({blocks: w.blocks.map(({id, type, text, styleId}) => ({id, type, text, styleId})),
  notes: w.footnotes.map(({id, text}) => ({id, text})), footers: w.sections.map(s => s.footers)});

// Read the visible text rectangles, not just CSS padding. Record positions in
// points so the same assertions apply to reading, editing and zoomed pages.
function pageGeometry() {
  const points = value => Math.round(value * 100) / 100;
  const notes = {};
  const body = {};
  const pages = [...document.querySelectorAll('.document-body .office-page')].map(page => {
    const box = page.getBoundingClientRect();
    const unit = parseFloat(page.style.inlineSize) * .75 / box.width;
    const bounds = node => {
      const rect = node.getBoundingClientRect();
      return {top: points((rect.top - box.top) * unit), bottom: points((rect.bottom - box.top) * unit)};
    };
    const footer = page.querySelector('footer.word-page-story:not([data-empty])');
    const region = page.querySelector(':scope > .word-page-notes');
    const parts = [...page.querySelectorAll('.word-page-notes [data-word-note-key]')].map(n => {
      const id = n.dataset.wordNoteKey;
      const value = n.querySelector('.word-note-content').textContent;
      notes[id] = (notes[id] ?? '') + value;
      return {id, continued: n.hasAttribute('data-word-footnote-continuation'), ...bounds(n)};
    });
    const refs = [...page.querySelectorAll('a[data-word-note-ref]')].map(n => n.dataset.wordNoteRef);
    let last;
    for (const p of page.querySelectorAll('p[data-paragraph]')) {
      if (p.closest('.word-page-story,.word-page-notes,[hidden],[data-word-repeated-header]')) continue;
      const id = p.dataset.paragraph;
      body[id] = (body[id] ?? '') + p.textContent;
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      while (walker.nextNode()) {
        const node = walker.currentNode;
        const text = node.data.trimEnd();
        if (!text || node.parentElement.closest('button,[aria-hidden=true]')) continue;
        const range = new Range();
        range.setStart(node, text.length - 1);
        range.setEnd(node, text.length);
        if (!range.getBoundingClientRect().height) continue;
        const rect = bounds(range);
        if (!last || rect.bottom >= last.bottom) last = {id, tail: text.slice(-24), ...rect};
      }
    }
    return {number: Number(page.dataset.documentPage), label: page.dataset.pageLabel, section: page.dataset.section,
      height: points(box.height * unit), effective: points(parseFloat(page.style.getPropertyValue('--page-bottom')) * .75),
      last, refs, parts, noteRegion: region && bounds(region), footer: footer && {...bounds(footer), text: footer.textContent}};
  });
  return {pages, body, notes};
}

function verifyLayout(w, measured) {
  const {pages, body, notes} = measured;
  const near = (a, b, label) => assert.ok(Math.abs(a - b) <= .12, label + ': ' + a + ' vs ' + b);
  assert.ok(pages.length > 1);
  for (const [index, page] of pages.entries()) {
    const section = w.sections.find(s => s.id === page.section);
    const layout = section.pageLayout;
    const bottom = page.height - page.effective;
    const first = pages[index - 1]?.section !== page.section;
    const story = section.footers.find(s => s.type === (first && section.differentFirstPage ? 'first' : 'default'));
    assert.equal(page.number, index + 1);
    near(page.height, layout.height, 'paper height');
    near(page.effective, layout.margins.bottom, 'actual margin in points');
    assert.equal(Boolean(page.footer), Boolean(story));
    if (page.footer) {
      near(page.height - page.footer.bottom, layout.footerDistance, 'footer distance is independent of margin');
      assert.ok(page.footer.top >= bottom - .12 && page.footer.text.length > 0);
    }
    if (page.last) assert.ok(page.last.bottom <= (page.noteRegion?.top ?? bottom) + .12,
      'last body line overlaps a note or margin on page ' + page.number);
    if (page.noteRegion) {
      near(page.noteRegion.bottom, bottom, 'footnotes anchored to lower body edge');
      assert.ok(page.noteRegion.top >= layout.margins.top - .12);
      for (const [i, part] of page.parts.entries()) {
        assert.ok(part.top >= (page.parts[i - 1]?.bottom ?? page.noteRegion.top) - .12);
        assert.ok(part.bottom > part.top && part.bottom <= bottom + .12);
      }
    }
    assert.deepEqual(page.refs, page.parts.filter(p => !p.continued).map(p => p.id));
  }
  for (const p of w.blocks) if (p.type === 'paragraph' && p.text.trim()) assert.ok(body[p.id]?.trim(), p.id);
  for (const note of w.footnotes) {
    const key = 'footnote:' + note.id;
    assert.equal(notes[key], note.text, 'all continuations reassemble to the original note');
    const containing = pages.filter(page => page.parts.some(p => p.id === key));
    assert.equal(containing[0].refs.includes(key), true);
    assert.deepEqual(containing.map(p => p.number), containing.map((_, i) => containing[0].number + i));
  }
  assert.equal(pages.at(-1).last.id, w.blocks.at(-1).id);
}

function evidence({pages, body, notes}) {
  return {pages, paragraphs: Object.keys(body).length, notes: Object.entries(notes).map(([id, value]) =>
    ({id, length: value.length, sha256: createHash('sha256').update(value).digest('hex')}))};
}

export async function checkDocxT157(context) {
  const { resize, mouseClick, evaluate, ui, shot, until, project, mediaFixture, toggleMax, passed,
    saveDocument, reopenSavedOffice } = context;
  const { scenario, word, observe, clickGlyph, status, line, select, roundtrip, record, press, typing } = localDocxDriver(context);
  const geometry = () => evaluate('(' + pageGeometry.toString() + ')()');
  const click = async selector => { await observe(selector); await mouseClick(selector) };
  const enter = async value => {
    await click(field + ':enabled');
    await evaluate(ui(field) + '.select()');
    await typing(value.toFixed(2));
    await press('Enter', 'Enter', 13);
  };
  const settled = () => evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))');
  const focusBottom = async n => {
    const page = paper + '[data-document-page="' + n + '"]';
    await evaluate(ui(page) + '.scrollIntoView({block:"end",inline:"nearest"})');
  };
  await resize(1760, 1002);
  for (const name of t157Fixtures) {
    const id = 't157-' + name.slice(5, 7);
    const source = join(mediaFixture, '__echoink_document_fixtures__', 'docx', name);
    const digest = hash(source);
    const copy = join(project, name);
    assert.equal(hash(copy), digest);
    await scenario(name);
    const original = await word();
    const multi = original.sections.length > 1;
    const section = multi ? 1 : 0;
    const p = line(multi ? 'E000000C' : 'E0000004');
    await clickGlyph(p, 2);
    await click(ribbon + ' [data-office-tab=layout]');
    await observe(field + ':enabled');
    const value = () => evaluate(ui(field) + '.valueAsNumber');
    assert.equal(await value(), margins(original)[section]);
    const selected = await select(multi ? line('E0000003') : p, p, 0, multi ? 4 : 9, true);
    await observe(field + ':disabled');
    assert.ok(selected.length >= 4);
    await shot(id + '-selection');
    await clickGlyph(p, 2);
    await observe(field + ':enabled');
    const steps = [];
    const change = async (target, key) => {
      const before = margins(await word());
      const expected = [...before];
      expected[section] = target;
      const same = wanted => w => JSON.stringify(margins(w)) === JSON.stringify(wanted);
      const state = await status();
      if (key) {
        await click(field);
        await press(key, key, key === 'ArrowUp' ? 38 : 40);
      } else await enter(target);
      await until(async () => same(expected)(await word()), id + ' lower margin to ' + target);
      assert.equal((await status()).cursor, state.cursor + 1);
      await roundtrip(same(before), same(expected));
      await observe(field + ':enabled');
      assert.equal(await value(), target);
      steps.push({key: key ?? 'Enter', before, expected});
    };

    if (name === t157Fixtures[1]) await change(1.73);
    assert.equal(await value(), 1.73);
    const baseline = await word();
    const initial = await geometry();
    verifyLayout(baseline, initial);
    await focusBottom(initial.pages.find(page => page.section === baseline.sections[section].id).number);
    await shot(id + '-initial');
    if (!multi) {
      await change(1.83, 'ArrowUp');
      await change(1.73, 'ArrowDown');
    }
    await change(2);
    const changed = await word();
    const final = await geometry();
    verifyLayout(changed, final);
    assert.deepEqual(final.body, initial.body);
    assert.deepEqual(final.notes, initial.notes);
    assert.deepEqual(changed.sections.map(s => s.pageLayout), original.sections.map((s, i) => i !== section ? s.pageLayout :
      {...s.pageLayout, margins: {...s.pageLayout.margins, bottom: 56.7}}));
    assert.deepEqual(content(changed), content(original));
    if (name === t157Fixtures[1]) {
      assert.equal(initial.pages[0].last.id, 'word:para:E0000007');
      assert.equal(final.pages[0].last.id, 'word:para:E0000006');
      assert.deepEqual(initial.pages[0].refs, ['footnote:1']);
      assert.deepEqual(final.pages[1].refs, ['footnote:1', 'footnote:2']);
      assert.ok(final.pages.some(page => page.parts.some(part => part.continued)));
      await focusBottom(1);
      await shot(id + '-shifted-line');
      await focusBottom(3);
      await shot(id + '-continued');
    } else {
      assert.deepEqual(final.pages.map(page => page.last), initial.pages.map(page => page.last));
      if (multi) for (const i of [0, 2]) assert.deepEqual(final.pages[i], initial.pages[i]);
    }
    const bottomPage = final.pages.find(page => page.parts.length) ?? final.pages.find(page =>
      page.section === changed.sections[section].id);
    await focusBottom(bottomPage.number);
    await shot(id + '-bottom');
    const state = await status();
    await enter(99);
    const error = await until(() => evaluate('document.querySelector("#notice")?.textContent?.match(/[^。]*(?:纸张|边距)[^。]*/u)?.[0]'),
      'notice explains out-of-bounds bottom margin');
    assert.equal(await value(), 2);
    await shot(id + '-invalid');
    const invalid = await status();
    for (const key of ['revision','cursor','dirty']) assert.equal(invalid[key], state[key]);
    assert.deepEqual(await geometry(), final);
    await saveDocument();
    await reopenSavedOffice(name, paper);
    await settled();
    const reopened = await word();
    const saved = await geometry();
    verifyLayout(reopened, saved);
    assert.deepEqual(saved, final);
    record(id, name, {name, digest, savedHash: hash(copy), steps, initial: evidence(initial), final: evidence(final),
      rejected: {input: 99, error, cursor: invalid.cursor, revision: invalid.revision}, reopened: evidence(saved)});
    assert.deepEqual(margins(reopened), margins(changed));
    assert.deepEqual(content(reopened), content(original));
    assert.equal(hash(source), digest);
    await focusBottom(bottomPage.number);
    await shot(id + '-reopen');
    await toggleMax(false);
  }
  passed('DOCX-T-157');
}
