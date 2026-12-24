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
import { fileURLToPath } from 'node:url';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t021Fixtures = ['docx-04-multilingual-formatting.docx', 'docx-46-cedar-well-input-clipboard.docx'];
export const transferFixtures = ['docx-46-cedar-well-clipboard-source.docx', t021Fixtures[1]];
const ribbon = '.document-ribbon:not([hidden])';
const action = name => ribbon + ' button[aria-label="' + name + '"]';
const digest = path => createHash('sha256').update(readFileSync(path)).digest('hex');
export const styleByChar = paragraph => paragraph.runs.flatMap(run =>
  run.text.split('').map(() => [run.fontFamily, run.asciiFont, run.eastAsiaFont, run.complexScriptFont, run.fontSize, run.complexScriptFontSize, run.color ?? '', !!run.bold, !!run.italic, run.underlineStyle ?? 'none', run.href ?? '']));
export const paragraphView = p => ({ text:p.text, paragraph:p.directParagraphFormat, runs:p.runs.map(run =>
  [run.text, run.fontFamily, run.asciiFont, run.eastAsiaFont, run.complexScriptFont, run.fontSize, run.complexScriptFontSize, run.color ?? '', !!run.bold, !!run.italic, run.underlineStyle ?? 'none', run.href ?? '']) });

export function assertTestCopy(project, name) {
  const original = join(process.env.MOKREW_TEST1_DIR || process.env.MOKREW_TEST_FIXTURES ||
    fileURLToPath(new URL('../../../test_echo_code/test1/', import.meta.url)), '__echoink_document_fixtures__', 'docx', name);
  const copy = join(project, name), src = statSync(original), dst = statSync(copy), hash = digest(original);
  assert.ok(src.dev !== dst.dev || src.ino !== dst.ino);
  assert.equal(digest(copy), hash);
  return { hash, check() { assert.equal(digest(original), hash); return digest(copy) } };
}

// D070 and D071 deliberately define different styles with the same styleId.
export async function checkDocxT021Transfer(context) {
  const { mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, shot, toggleMax, until, evaluate } = context;
  const { cursor, clickGlyph, line, observe, press, record, roundtrip, scenario, select, status, word } = localDocxDriver(context);
  const [src, dst] = transferFixtures;
  const source = assertTestCopy(project, src), target = assertTestCopy(project, dst);
  const clipboard = await installMemoryClipboard(context);
  const item = name => '.overlay-layer [role=menuitem][aria-label="'+name+'"]:enabled';
  try {
    await resize(1760,980);
    await scenario(src);
    const input = await word(), initial = await status();
    const first = input.blocks[1], next = input.blocks[2];
    const left = line(first.id.split(':').at(-1)), right = line(next.id.split(':').at(-1));
    const stop = next.text.indexOf(' use');
    assert.ok(stop>0);
    assert.equal(first.text, 'Cross-document label');
    await clickGlyph(left,1);
    await select(left,right,0,stop,true);
    await observe(action('复制')+':enabled');
    await mouseClick(action('复制'));
    const data = await until(async()=>{const v=await clipboard.read();return v['text/html'] && v},'native rich source');
    assert.equal(data['text/plain'].replaceAll('\r\n','\n'), first.text+'\n'+next.text.slice(0,stop));
    assert.equal((await status()).revision,initial.revision);
    await shot('t021-transfer-source');
    await toggleMax(false);
    await scenario(dst);
    const original = await word(), base = await status();
    const at = 8, dest = original.blocks[at], p = line('00004609');
    const start = dest.text.indexOf('insertion'), end = start + 'insertion'.length;
    assert.equal(await select(p,p,start,end,true),'insertion');
    const arrow = ribbon+' .word-paste-split button[aria-label="粘贴选项"]';
    await mouseClick(arrow);
    for (const caption of ['保留源格式','匹配目标格式','仅保留文本','选择性粘贴']) await observe(item(caption));
    await mouseClick(item('选择性粘贴'));
    await observe(item('带格式文本（HTML）'));
    await observe(item('无格式文本'));
    await shot('t023-transfer-menu');
    await press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector(".overlay-layer [role=menu]") && getSelection().toString()==="insertion" && getSelection().direction==="backward"'),'cancel transfer');
    assert.equal((await status()).cursor,base.cursor);
    assert.deepEqual(await clipboard.read(),data);
    await mouseClick(action('粘贴'));
    await until(async()=>(await status()).cursor===base.cursor+1,'one transaction for both paragraphs');
    const check = doc => {
      const [a,b,c] = doc.blocks.slice(at,at+3);
      assert.equal(doc.blocks.length,original.blocks.length+1);
      assert.equal(a.text,dest.text.slice(0,start)+first.text);
      assert.equal(b.text,next.text.slice(0,stop)+dest.text.slice(end));
      assert.equal(c.text,original.blocks[at+1].text);
      assert.deepEqual(styleByChar(a).slice(start),styleByChar(first));
      assert.deepEqual(styleByChar(a).slice(0,start),styleByChar(dest).slice(0,start));
      assert.deepEqual(styleByChar(b).slice(stop),styleByChar(dest).slice(end));
      return [a,b,c].map(paragraphView);
    };
    const result = await word(), visible = check(result);
    const caret = await until(async()=>{const c=await cursor();return c?.id===result.blocks[at+1].id && c.offset===stop && c.visible && c},'caret after transfer');
    await shot('t021-transfer-destination');
    await roundtrip(w=>{assert.deepEqual(w.blocks,original.blocks);return true},w=>w.blocks[at].text===result.blocks[at].text);
    assert.deepEqual(check(await word()),visible);
    await saveDocument();
    await reopenSavedOffice(dst,p);
    assert.deepEqual(check(await word()),visible);
    assert.equal(source.check(),source.hash);
    assert.notEqual(target.check(),target.hash);
    await shot('t021-transfer-reopen');
    record('t021-transfer',dst,{source:source.hash,original:target.hash,compiled:target.check(),visible,caret});
    passed('DOCX-T-021-022-023 two paragraphs and conflicting named styles from D070 to D071');
  } finally { await clipboard.dispose() }
}

export async function copyMixedParagraphs(context, driver, clipboard, tag, link) {
  const { evaluate, mouseClick, shot, until } = context;
  const { clickGlyph, line, observe, select, status, word } = driver;
  const first = line('E0000003'), last = line('E0000004');
  await mouseClick(ribbon + ' [data-office-tab=home]');
  await clickGlyph(first, 2);
  await observe(action('复制') + ':disabled');
  const original = await word(), before = await status();
  const a = original.blocks[3], b = original.blocks[4];
  const from = a.text.indexOf('Normal'), stop = b.text.indexOf('café') + 'café'.length;
  assert.ok(from > 0 && stop > 10);
  const left = a.text.slice(from), right = b.text.slice(0, stop);
  const selected = await select(first, last, from, stop, tag === 't026');
  assert.equal(selected.replace(/[\r\n]/g, ''), left + right);
  await observe(action('复制') + ':enabled');
  await mouseClick(action('复制'));
  await until(async () => (await clipboard.read())['text/html'], 'copy writes HTML and plain text');
  const data = await clipboard.read(), html = data['text/html'];
  assert.equal(data['text/plain'].replace(/\r\n/g, '\n'), left + '\n' + right);
  const payload = await evaluate('(' + (html => {
    const document = new DOMParser().parseFromString(html, 'text/html');
    const nodes = [...document.querySelector('[data-echo-word-selection]').children];
    return { paragraphs: nodes.map(node => node.textContent), href: document.querySelector('a')?.getAttribute('href'),
      color: [...document.querySelectorAll('[style]')].some(el => el.style.color === 'rgb(23, 104, 95)') };
  }).toString() + ')(' + JSON.stringify(html) + ')');
  assert.deepEqual(payload.paragraphs, [left, right]);
  assert.equal(payload.color, true);
  if (link) assert.equal(payload.href, link);
  const after = await status();
  for (const key of ['revision', 'dirty', 'cursor', 'path']) assert.equal(after[key], before[key]);
  assert.deepEqual((await word()).blocks, original.blocks);
  await shot(tag + '-copied');
  return { left, right, data, before: { revision:before.revision, cursor:before.cursor }, after: { revision:after.revision, cursor:after.cursor },
    leftStyles: styleByChar(a).slice(from), rightStyles: styleByChar(b).slice(0, stop) };
}

export async function checkDocxT021(context) {
  const { evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, shot, toggleMax, until } = context;
  const driver = localDocxDriver(context);
  const { cursor, line, observe, record, roundtrip, scenario, select, status, word } = driver;
  const [source, destination] = t021Fixtures;
  const src = assertTestCopy(project, source), dst = assertTestCopy(project, destination);
  const clipboard = await installMemoryClipboard(context);
  try {
    await resize(1760, 980);
    await scenario(source);
    const copied = await copyMixedParagraphs(context, driver, clipboard, 't021');
    const { left, right, leftStyles, rightStyles } = copied;
    await toggleMax(false);
    await scenario(destination);
    await mouseClick(ribbon + ' [data-office-tab=home]');
    const original = await word(), baseline = await status();
    const at = 8, anchor = original.blocks[at], target = line('00004609');
    const from = anchor.text.indexOf('insertion'), end = from + 'insertion'.length;
    const prefix = anchor.text.slice(0, from), suffix = anchor.text.slice(end);
    assert.equal(await select(target, target, from, end, true), 'insertion');
    await observe(action('粘贴') + ':enabled');
    await shot('t021-destination');
    await mouseClick(action('粘贴'));
    await until(async () => (await status()).cursor === baseline.cursor + 1, 'one paste transaction');
    const edited = await word(), first = edited.blocks[at], second = edited.blocks[at + 1];
    assert.equal(edited.blocks.length, original.blocks.length + 1);
    assert.equal(first.text, prefix + left);
    assert.equal(second.text, right + suffix);
    assert.equal(edited.blocks[at + 2].text, original.blocks[at + 1].text);
    const initialStyles = styleByChar(anchor);
    assert.deepEqual(styleByChar(first), [...initialStyles.slice(0, from), ...leftStyles]);
    assert.deepEqual(styleByChar(second), [...rightStyles, ...initialStyles.slice(end)]);
    assert.deepEqual(first.directParagraphFormat, anchor.directParagraphFormat);
    assert.deepEqual(second.directParagraphFormat, anchor.directParagraphFormat);
    const caret = await until(async () => {
      const point = await cursor();
      return point?.id === second.id && point.offset === right.length && point.visible && point;
    }, 'caret immediately before the original suffix');
    await shot('t021-pasted');
    const view = w => w.blocks.slice(at, at + 3).map(paragraphView);
    const matches = (w, expected) => JSON.stringify(view(w)) === JSON.stringify(view(expected));
    await roundtrip(w => matches(w, original), w => matches(w, edited));
    assert.deepEqual(await clipboard.read(), copied.data);
    assert.equal(dst.check(), dst.hash);
    await saveDocument();
    await reopenSavedOffice(destination, target);
    const saved = await word();
    assert.deepEqual(view(saved), view(edited));
    assert.notEqual(dst.check(), dst.hash);
    assert.equal(src.check(), src.hash);
    await evaluate('document.querySelector(' + JSON.stringify(target) + ').scrollIntoView({block:"center"})');
    await shot('t021-reopened');
    record('t021-source', source, { sha256:src.hash, ...copied });
    record('t021-target', destination, { original:dst.hash, saved:dst.check(), from, end, caret, before:view(original), after:view(saved) });
    passed('DOCX-T-021 mixed paragraphs from 04 over a reverse-selected middle in 46, styles, caret, single undo/redo and reopen');
  } finally { await clipboard.dispose() }
}
