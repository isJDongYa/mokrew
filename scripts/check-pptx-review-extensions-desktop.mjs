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
import { pathToFileURL } from 'node:url';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

export const reviewExtensionFixtures = [
  'pptx-02-shapes-groups-and-layering.pptx', 'pptx-42-notes-and-handout-masters.pptx', 'pptx-61-native-blank-presentation.pptx',
];
const digest = path => createHash('sha256').update(readFileSync(path)).digest('hex');
const panel = '.office-slide-comparison[open]';

export async function chooseLocal(context, path) {
  const { evaluate, until, ui, project } = context;
  const picker = '.path-picker[open]';
  const address = ui(picker + ' .path-picker-toolbar input');
  const row = ui(picker + ' .path-picker-row[data-path=' + JSON.stringify(path) + ']');
  await until(() => evaluate('Boolean(' + address + ')'), 'open file picker');
  await evaluate('(() => {const field=' + address + ';field.value=' + JSON.stringify(project) + ';field.form.requestSubmit()})()');
  await context.waitForFolder(project);
  await until(() => evaluate('Boolean(' + row + ')'), 'list local comparison file');
  await evaluate(row + '.click()');
  await until(() => evaluate('!' + ui(picker + ' .path-picker-accept') + '.disabled'), 'enable comparison copy');
  await evaluate(ui(picker + ' .path-picker-accept') + '.click()');
  const state = await until(() => evaluate(`(() => {
    const dialog = ${ui(picker)};
    if (!dialog) return {closed:true};
    const error = dialog.querySelector('.path-picker-error:not([hidden])')?.textContent;
    return error ? {error} : null;
  })()`), 'close local picker');
  assert.ok(state.closed, state.error);
}

// The baseline is P047 opened in External, rotating group 8 to 27° on slide 3,
// then saved as group240/returned/w1.pptx. Never edit either input.
export async function checkReviewExtensions(context) {
  const { project, savedChecklistSamples, hit, evaluate, ui, until, resize, shot, passed } = context;
  const source = process.env.MOKREW_PPTX_REVIEW_SOURCE;
  assert.ok(source, 'set MOKREW_PPTX_REVIEW_SOURCE to the P047 External A handoff');
  const [name, masterName, blankName] = reviewExtensionFixtures;
  const unchangedSource = process.env.MOKREW_PPTX_REVIEW_UNEDITED;
  const unchangedCopy = join(project, 'comparison-p047-no-edit.pptx');
  if (unchangedSource) writeFileSync(unchangedCopy, readFileSync(unchangedSource), { flag: 'wx' });
  const blankSource = process.env.MOKREW_PPTX_REVIEW_BLANK;
  const blank = join(project, blankName), blankCopy = join(project, 'comparison-P107.pptx');
  if (blankSource) writeFileSync(blankCopy, readFileSync(blankSource), { flag: 'wx' });
  const masterSource = process.env.MOKREW_PPTX_REVIEW_MASTER;
  const master = join(project, masterName), masterCopy = join(project, 'comparison-P089.pptx');
  if (masterSource) writeFileSync(masterCopy, readFileSync(masterSource), { flag: 'wx' });
  const original = join(project, name), baseline = join(project, 'comparison-external-A.pptx');
  const control = join(project, 'comparison-identical.pptx');
  writeFileSync(baseline, readFileSync(source), { flag: 'wx' });
  writeFileSync(control, readFileSync(original), { flag: 'wx' });
  // Make a separate long list via the native AST. No XML/ZIP edits and no
  // mutation of the current or imported documents in the desktop session.
  const longCopy = join(project, 'comparison-paging.pptx');
  const { createPptxDocumentSession } = await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const copy = createPptxDocumentSession(original, readFileSync(original));
  try {
    for (let i = 0; i < 18; i++) copy.apply({ kind: 'presentation.duplicateSlide', slideId: '258' });
    writeFileSync(longCopy, copy.serialize(), { flag: 'wx' });
  } finally { copy.close() }
  const hiddenCopy = join(project, 'comparison-hidden.pptx');
  const hide = createPptxDocumentSession(original, readFileSync(original));
  try {
    hide.apply({ kind: 'presentation.setSlideHidden', slideId: '257', hidden: true });
    writeFileSync(hiddenCopy, hide.serialize(), { flag: 'wx' });
  } finally { hide.close() }
  const hashes = () => ({ hidden: digest(hiddenCopy),
    ...(unchangedSource && { unchangedSource: digest(unchangedSource), unchangedCopy: digest(unchangedCopy) }),
    ...(blankSource && { blank: digest(blank), blankSource: digest(blankSource), blankCopy: digest(blankCopy) }),
    source: digest(source), original: digest(original), baseline: digest(baseline), control: digest(control),
    paging: digest(longCopy), ...(masterSource && { master: digest(master), masterSource: digest(masterSource), masterCopy: digest(masterCopy) }) });
  const report = { before: hashes() };
  assert.equal(report.before.source, report.before.baseline);
  assert.equal(report.before.original, report.before.control);
  const g = pptxGuideDesktopDriver(context);
  const state = async () => {
    const { revision, dirty } = await g.status();
    return { revision, dirty };
  };
  const dismiss = async () => {
    await hit('close comparison', panel + ' header button');
    await until(() => evaluate('!' + ui(panel)), 'dismiss comparison');
  };
  const show = async (selector, key) => {
    await evaluate(ui(panel + ' ' + selector) + '.scrollIntoView({block:"center"})');
    await g.nextFrame();
    await shot('review-' + key);
  };
  const compare = async (path, key) => {
    await g.tab('审阅');
    await g.tool('文档比对');
    await chooseLocal(context, path);
    await g.wait(panel, 'display comparison');
    await g.nextFrame();
    report[key] = await evaluate('(() => {const d=' + ui(panel) + ';return {text:d.innerText,rows:[...d.querySelectorAll(".slide-comparison-row")].map(row=>({data:{...row.dataset},text:row.innerText,button:!!row.querySelector("button"),cells:[...row.querySelectorAll("span")].map(e=>e.innerText)}))}})()');
    await shot('review-' + (key === 'masters' ? 'p089-' : key === 'blank' ? 'p107-' : 'p047-') + key);
    return report[key];
  };
  try {
    await resize(1552, 990);
    await g.open(name);
    report.initial = await state();
    const same = await compare(control, 'identical');
    assert.match(same.text, /未发现上述内容差异/u);
    await dismiss();
    const result = await compare(baseline, 'rotated');
    assert.doesNotMatch(result.text, /未发现上述内容差异/u);
    const rows = result.rows.filter(r => r.data.comparisonKind);
    assert.equal(rows.length, 41);
    const links = rows.filter(r => r.data.comparisonKind === 'inheritance');
    assert.deepEqual(links.map(r => r.data.slideId), ['256', '257', '258']);
    for (const link of links) {
      assert.ok(link.button && link.data.page && !link.data.shapeId);
      const common = '幻灯片母版 · ppt/slideMasters/slideMaster1.xml\n版式 · ppt/slideLayouts/slideLayout6.xml\n主题（已变更） · ';
      assert.deepEqual(link.cells, [common + 'ppt/slideMasters/theme/theme2.xml', common + 'ppt/theme/theme1.xml']);
    }
    await show('[data-comparison-kind="inheritance"]', 'p047-inheritance');
    const props = rows.filter(r => r.data.comparisonKind === 'presentation');
    assert.equal(props.length, 2);
    assert.deepEqual(props.find(r => r.data.field === 'defaultImageDpi')?.cells, ['32767', '220']);
    assert.deepEqual(props.find(r => r.data.field === 'chartTrackingRefBased')?.cells, ['开启', '未设置']);
    for (const prop of props) {
      assert.equal(prop.data.hostKind, 'presentationProperties');
      assert.equal(prop.data.partPath, 'ppt/presProps.xml');
    }
    assert.doesNotMatch(result.text, /<(a16|p14|thm15):/u);
    const ext = rows.filter(r => r.data.comparisonKind === 'extension');
    assert.equal(ext.length, 35);
    assert.equal(ext.filter(r => r.data.hostKind === 'layout').length, 10);
    assert.equal(ext.filter(r => r.data.hostKind === 'theme').length, 2);
    assert.equal(ext.filter(r => r.data.hostKind === 'slide' && r.data.shapeId).length, 20);
    assert.equal(ext.filter(r => r.data.hostKind === 'slide' && !r.data.shapeId).length, 3);
    for (const r of [...props, ...ext]) {
      assert.ok(r.data.partPath);
      if (r.data.comparisonKind === 'extension') {
        const theme = r.data.hostKind === 'theme';
        const slide = r.data.hostKind === 'slide' && !r.data.shapeId;
        assert.equal(r.data.name, theme ? 'thm15:themeFamily' : slide ? 'p14:creationId' : 'a16:creationId');
        if (!slide) assert.ok(r.text.includes('内容摘要 (SHA-256)'));
        if (!theme) assert.ok(r.text.includes('创建标识'));
        assert.equal(r.cells[theme ? 0 : 1], '未设置');
        assert.match(r.cells[theme ? 1 : 0], slide ? /^\d+$/u : /^[0-9a-f]{64}$/u);
      }
      if (r.data.hostKind === 'slide') {
        assert.equal(r.data.slideId, String(255 + Number(r.data.page)));
        assert.ok(r.button);
      } else {
        assert.ok(!r.button && !r.data.page && !r.data.slideId && !r.data.shapeId, r.text);
      }
    }
    const transform = rows.filter(r => r.data.comparisonKind === 'transform');
    assert.equal(transform.length, 1);
    const [rotation] = transform;
    assert.equal(rotation.data.slideId, '258');
    assert.equal(rotation.data.shapeId, '8');
    assert.equal(rotation.data.page, '3');
    assert.match(rotation.cells[1], /27°/u);
    await show('[data-comparison-kind="transform"]', 'p047-rotation');
    await hit('jump to the matched group', panel + ' [data-comparison-kind="transform"] button');
    await g.wait('.document-body .slide-surface[data-document-page="3"]:not([hidden])', 'jump to slide 3');
    const page = '.document-body .slide-surface[data-document-page="3"]:not([hidden])';
    await g.wait(page + ' [data-slide-shape="8"].office-active-object', 'select the matched group on the current slide');
    const selected = async () => evaluate('Array.from(' + ui(page) + '.querySelectorAll(".office-active-object[data-slide-shape]"),e=>e.dataset.slideShape)');
    report.selectedGroup = await selected();
    assert.deepEqual(report.selectedGroup, ['8']);
    await g.nextFrame();
    await shot('review-p047-target');
    const repeated = await compare(baseline, 'repeated');
    assert.deepEqual(repeated.rows, result.rows);
    await hit('jump to the correct child despite matching slide-local IDs', panel +
      ' [data-comparison-kind="extension"][data-slide-id="258"][data-shape-id="5"] button');
    await g.wait(page + ' [data-slide-shape="5"].office-active-object', 'select the child inside the matched group');
    report.selectedChild = await selected();
    assert.deepEqual(report.selectedChild, ['5']);
    await shot('review-p047-child');
    if (unchangedSource) {
      assert.equal(report.before.unchangedSource, report.before.unchangedCopy);
      const unchanged = await compare(unchangedCopy, 'no-edit');
      const controlRows = unchanged.rows.filter(r => r.data.comparisonKind);
      assert.equal(controlRows.length, 40);
      assert.deepEqual(controlRows, rows.filter(r => r.data.comparisonKind !== 'transform'));
      await dismiss();
    }
    const hidden = await compare(hiddenCopy, 'hidden');
    const visibility = hidden.rows.filter(r => r.data.comparisonKind);
    assert.equal(visibility.length, 1);
    assert.equal(visibility[0].data.field, 'hidden');
    assert.equal(visibility[0].data.slideId, '257');
    assert.deepEqual(visibility[0].cells, ['可见', '已隐藏']);
    await hit('navigate to the slide whose baseline is hidden', panel + ' [data-field="hidden"] button');
    await g.wait('.document-body .slide-surface[data-document-page="2"]:not([hidden])', 'jump to slide 2');
    const paged = await compare(longCopy, 'paged');
    const subset = paged.rows.filter(r => r.data.comparisonKind);
    assert.equal(subset.length, 100);
    assert.equal(subset[0].data.comparisonKind, 'slide-ambiguous');
    assert.ok(!subset[0].button);
    assert.match(paged.text, /100 \/ 109/u);
    const nextButton = 'button[aria-label="显示更多差异"]';
    await show(nextButton, 'p047-more');
    await hit('read the next comparison page', panel + ' ' + nextButton);
    await until(() => evaluate(ui(panel + ' ' + nextButton) + '?.hidden'), 'reach the end of the comparison');
    report.complete = await evaluate('Array.from(' + ui(panel) +
      '.querySelectorAll("[data-comparison-kind]"),e=>({data:{...e.dataset},text:e.innerText,button:!!e.querySelector("button")}))');
    assert.equal(report.complete.length, 109);
    assert.deepEqual(report.complete.slice(0, 100), subset.map(({ data, text, button }) => ({ data, text, button })));
    const remaining = report.complete.slice(1);
    assert.ok(remaining.every(r => r.data.comparisonKind === 'extension' && !r.data.page && !r.button));
    assert.equal(new Set(remaining.map(r => r.data.partPath)).size, 18);
    assert.equal(new Set(remaining.map(r => r.text)).size, 108);
    await show('[data-comparison-kind]:last-child', 'p047-last');
    await dismiss();
    report.final = await state();
    assert.deepEqual(report.initial, report.final);
    if (masterSource) {
      assert.equal(report.before.masterSource, report.before.masterCopy);
      await context.toggleMax(false);
      await g.open(masterName);
      report.masterInitial = await state();
      const masters = await compare(masterCopy, 'masters');
      const properties = masters.rows.filter(r => ['extension', 'presentation'].includes(r.data.comparisonKind));
      const slides = masters.rows.filter(r => r.data.comparisonKind === 'slide');
      assert.equal(slides.length, 7);
      assert.equal(slides.filter(r => r.data.field === 'name' && r.cells[0] && r.cells[1] === '未设置').length, 6);
      assert.equal(slides.filter(r => r.data.field === 'transition' && r.data.slideId === '259').length, 1);
      assert.equal(properties.length, 23);
      assert.equal(properties.filter(r => r.data.comparisonKind === 'presentation').length, 3);
      assert.equal(properties.filter(r => r.data.comparisonKind === 'extension').length, 20);
      assert.ok(properties.every(r => !r.button && !r.data.page && !r.data.slideId && !r.data.shapeId));
      for (const [host, label] of [['master', '幻灯片母版'], ['handoutMaster', '讲义母版'], ['notesMaster', '备注母版']]) {
        const matches = properties.filter(r => r.data.hostKind === host);
        assert.equal(matches.length, 1);
        assert.equal(matches[0].data.name, 'p14:creationId');
        assert.ok(matches[0].text.includes(label));
        assert.equal(matches[0].cells[1], '未设置');
      }
      await show('[data-host-kind="handoutMaster"]', 'p089-hosts');
      await dismiss();
      report.masterFinal = await state();
      assert.deepEqual(report.masterInitial, report.masterFinal);
    }
    if (blankSource) {
      assert.equal(report.before.blankSource, report.before.blankCopy);
      await context.toggleMax(false);
      await g.open(blankName);
      report.blankInitial = await state();
      const comparison = await compare(blankCopy, 'blank');
      const names = comparison.rows.filter(r => r.data.comparisonKind === 'slide' && r.data.field === 'name');
      assert.equal(names.length, 1);
      assert.deepEqual(names[0].cells, ['Slide 1', '未设置']);
      assert.ok(names[0].button && names[0].data.slideId === '256');
      await dismiss();
      report.blankFinal = await state();
      assert.deepEqual(report.blankInitial, report.blankFinal);
    }
  } finally {
    report.final ??= await state().catch(() => null);
    report.after = hashes();
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'review-extensions.json'), JSON.stringify(report, null, 2) + '\n');
    assert.deepEqual(report.after, report.before);
    assert.deepEqual(report.final, report.initial);
  }
  passed('P047 review extensions and pagination');
  if (masterSource) passed('P089 master scopes');
  if (blankSource) passed('P107 explicit slide name');
}

export const reviewPictureFixtures = ['pptx-25-picture-sources-and-vector-graphics.pptx'];

export async function checkReviewPictures(context) {
  const { project, savedChecklistSamples, evaluate, ui, hit, resize, shot, passed } = context;
  const [name] = reviewPictureFixtures;
  const source = process.env.MOKREW_PPTX_REVIEW_PICTURE;
  assert.ok(source, 'set MOKREW_PPTX_REVIEW_PICTURE to the P072 unedited External copy');
  const original = join(project, name), baseline = join(project, 'comparison-P072.pptx');
  writeFileSync(baseline, readFileSync(source), { flag: 'wx' });
  const hashes = () => ({ source: digest(source), original: digest(original), baseline: digest(baseline) });
  const report = { before: hashes() };
  assert.equal(report.before.baseline, report.before.source);
  const g = pptxGuideDesktopDriver(context);
  const state = async () => {
    const { revision, dirty } = await g.status();
    return { revision, dirty };
  };
  try {
    await resize(1552, 990);
    await g.open(name);
    report.initial = await state();
    await g.tab('审阅');
    await g.tool('文档比对');
    await chooseLocal(context, baseline);
    await g.wait(panel, 'open P072 resource differences');
    await g.nextFrame();
    // No hyperlink, URL, or sensitive query may be serialized into our evidence.
    const exposed = await evaluate('(/(?:https?:|file:|mailto:|[?&][^= ]+=)/iu).test(' + ui(panel) + '.innerText)');
    assert.equal(exposed, false);
    await shot('review-p072');
    const rows = report.rows = await evaluate('Array.from(' + ui(panel) + '.querySelectorAll("[data-comparison-kind]"),e=>({data:{...e.dataset},text:e.innerText,cells:[...e.querySelectorAll("span")].map(s=>s.innerText)}))');
    const counts = report.counts = {};
    for (const {data} of rows) counts[data.comparisonKind] = (counts[data.comparisonKind] ?? 0) + 1;
    assert.deepEqual(counts, { presentation: 2, extension: 39, inheritance: 2, 'resource-path': 5, 'resource-content': 3, link: 1 });
    const resource = (page, id, field, kind, role, current, other) => {
      const matches = rows.filter(r => r.data.slideId === String(255 + page) && r.data.shapeId === id && r.data.field === field);
      assert.equal(matches.length, 1);
      const [r] = matches;
      assert.equal(r.data.comparisonKind, kind);
      assert.ok(r.text.includes(role));
      assert.deepEqual(r.cells, [current, other]);
    };
    const file = (path, sha) => 'ppt/media/' + path + '\nSHA-256 · ' + sha;
    const fallback = file('route-fallback.png','402a37bca4b267ad2e45e5bc9059e81bc7e23528276a61c91b0a30df65717256');
    const vector = file('route-original.svg','6e6c796d8613dc23f317294e4ec76fd1bf020e42bbdd2319e155af307bc131f8');
    const externalVector = vector.replace('route-original.svg','image2.svg');
    resource(1,'5','resourceId','resource-path','嵌入回退图',fallback,fallback.replace('route-fallback.png','image1.png'));
    resource(1,'5','vector','resource-path','矢量原件',vector,externalVector);
    const supplier = file('supplier-preview.png','1d900e42737cc4bba22f2a6911c1a5d8918e1a662832f54a104dbb9b21fe37eb');
    resource(1,'8','resourceId','resource-path','主要资源',supplier,supplier.replace('supplier-preview.png','image3.png'));
    const rendition = file('rendition.png','15bb071fdf2827d8f248f97901430d7e85c1f526d655ad69eafe37cbeecf2320');
    resource(2,'5','resourceId','resource-path','主要资源',rendition,rendition.replace('rendition.png','image4.png'));
    resource(2,'5','original','resource-content','原始资源',file('photo-source.png','01f9217f9a45a44d74fb5712af0b5e73cf3bb1664b6dd484bf7e8bc6300c4a7f'),'未设置');
    resource(2,'8','vector','resource-path','矢量原件',vector,externalVector);
    resource(2,'8','resourceId','resource-content','嵌入回退图',fallback,file('image6.png','8d21281f3153e54adfea8d12844242d5cf0aa11af76137fd90adbc9f505dd029'));
    resource(2,'11','resourceId','resource-content','嵌入回退图',fallback,'未设置');
    resource(2,'11','pictureSources.vectorLink','link','外部矢量图链接','SHA-256 · 9d0daae7dd7be79bae981eecdabe76b9136047ebf92e8a850aa9fedf51c712f9','未设置');
    const link = panel + ' [data-comparison-kind="link"]';
    await evaluate(ui(link) + '.scrollIntoView({block:"center"})');
    await g.nextFrame();
    await shot('review-p072-resource');
    report.scrolled = await evaluate('(() => {const d=' + ui(panel) + ',h=d.querySelector(".slide-comparison-heading"),b=d.getBoundingClientRect(),r=h.getBoundingClientRect(); return {offset:d.scrollTop, headerTop:r.top-b.top,headerBottom:r.bottom-b.top,lead:h.innerText,visible:h.contains(document.elementFromPoint(r.x+14,r.y+10))}})()');
    assert.ok(report.scrolled.offset > 0 && report.scrolled.visible && report.scrolled.headerTop >= 0 && report.scrolled.headerTop < 5);
    assert.match(report.scrolled.lead, /当前文稿.*对照稿 · comparison-P072.pptx/su);
    await hit('navigate to the original linked SVG fallback', link + ' button');
    await g.wait('.slide-surface[data-document-page="2"]:not([hidden]) [data-slide-shape="11"].office-active-object', 'select the correct linked picture');
    await shot('review-p072-target');
    report.selected = await evaluate('Array.from(document.querySelectorAll(\'.slide-surface[data-document-page="2"]:not([hidden]) [data-slide-shape].office-active-object\'),e=>e.dataset.slideShape)');
    assert.deepEqual(report.selected, ['11']);
  } finally {
    report.after = hashes();
    report.final = await state().catch(() => null);
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'review-pictures.json'), JSON.stringify(report, null, 2) + '\n');
    assert.deepEqual(report.before, report.after);
    assert.deepEqual(report.initial, report.final);
  }
  passed('P072 review picture resources');
}
