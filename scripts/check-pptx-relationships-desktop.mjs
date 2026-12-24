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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const directory = 'regressions/relationship-witnesses/';
const authored = [
  ['strict-metadata', 'rServer', 'ppt/slideUpdateInfo/_rels/slideUpdateInfo1.xml.rels',
    'External', '../shared/relationship-reference.pptx#state', '[data-slide-text-object]'],
  ['strict-drawings', 'rChartDrawing', 'ppt/charts/relationship/_rels/chart.xml.rels',
    'Internal', 'ppt/charts/relationship/chart-drawings.xml', '.office-chart'],
  ['transitional-metadata', 'rRelationshipChanges', 'package/_rels/dispatch.xml.rels',
    'Internal', 'ppt/relationship-changes.xml', '.office-chart'],
];
const observed3d = 'pptx-81-reusable-survey-prism-model.pptx';
const smartTags = [['strict-smart-tags', 'rStrictSmartTags'], ['transitional-smart-tags', 'rTransitionalSmartTags']];
const smartTagsType = 'http://schemas.microsoft.com/office/2006/relationships/smartTags';
const smartTagsPart = 'ppt/smartTags/authoringStore.bin';
export const pptxRelationshipFixtures = [...[...authored, ...smartTags]
  .map(([name]) => directory + 'pptx-relationships-' + name + '.pptx'), observed3d];

const first = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const panel = '.presentation-package-dialog[open]';
const content = panel + ' .workbook-package-records';

export async function checkPptxRelationshipsDesktop(context) {
  const { project, savedChecklistSamples, openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, valueOf, resize, shot, toggleMax, passed } = context;
  const edit = async () => {
    if (!(await evaluate('Boolean(' + ui(ribbon) + ')'))) await hit('edit the selected presentation', '.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(ribbon+' .office-file-menu')+')'),'show edit toolbar');
  };
  const close = () => hit('close the package inspector', panel + ' button[aria-label="关闭"]');
  const open = async () => {
    await hit('show the presentation File actions', ribbon + ' .office-file-menu');
    await hit('inspect the native package', '[role=menuitem][aria-label="检查演示文稿封装"]');
    await hit('show source relationship records', panel + ' [data-presentation-package-section="relationships"]');
  };
  const policy = async key => {
    await hit('inspect owner and target rules',panel+' [data-presentation-package-section="relationship-rules"]');
    await valueOf(panel+' input[type=search]',key);
    await hit('locate the exact role '+key,panel+' button[aria-label="查找"]');
    const implicit=key==='rServer'||key==='rRelationshipChanges';
    const expected={ruleResult:'符合已检查规则',relationshipUse:implicit?'隐式':'显式',
      roleCount:key==='rIdEmbeddedPrism'?'2':'1',referenceCount:implicit?'0':'1',
      roleLimit:key==='rServer'?'1':key==='rIdEmbeddedPrism'?'按对象关联':'0..1'};
    for(const [field,value] of Object.entries(expected)) {
      await until(()=>evaluate(ui(content+' [data-package-field='+field+']')+'?.textContent === '+JSON.stringify(value)),
        'verify '+key+' '+field+'='+value);
    }
  };
  const relation = async (identifier, mode, target, type) => {
    await valueOf(panel + ' input[type=search]', identifier);
    await hit('filter the native relationship ' + identifier, panel + ' button[aria-label="查找"]');
    await until(() => evaluate(`(() => {
      const records = ${ui(content)};
      const text = records?.textContent ?? '';
      return ${JSON.stringify([identifier, mode, target, type].filter(Boolean))}.every(value => text.includes(value));
    })()`), 'render each exact relationship field ' + identifier);
  };
  const fill = () => until(() => evaluate(`(() => {
    const slide = ${ui(first)};
    return slide && getComputedStyle(slide).backgroundColor === 'rgb(185, 212, 227)';
  })()`), 'render the compiled slide background');
  const parts = file => unzipSync(readFileSync(join(project, file)));

  await resize(1560, 980);
  const examples = [
    ...authored.map(([name, key, rel, mode, target, element]) =>
      ['pptx-relationships-' + name + '.pptx', key, rel, mode, target, element]),
    [observed3d, 'rIdEmbeddedPrism', 'ppt/slides/_rels/slide1.xml.rels', 'Internal',
      'ppt/media/survey-prism.glb', '[data-slide-text-object] img'],
    ...smartTags.map(([name, id]) => [`pptx-relationships-${name}.pptx`, id, 'ppt/_rels/presentation.xml.rels',
      'Internal', smartTagsPart, '[data-slide-text-object]', smartTagsType]),
  ];
  for (const [name, key, relPath, mode, target, element, type] of examples) {
    const original = parts(name);
    await openOffice(name, first);
    await until(() => evaluate(`Boolean(${ui(first + ' ' + element)})`), 'render fixture content ' + name);
    await edit();
    await open();
    await relation(key, mode, target, type);
    await shot('relationships-' + key + '-source');
    await policy(key);
    await shot('relationships-' + key + '-rules');
    await close();
    await hit('open the native Design controls', ribbon + ' [role=tab][aria-label="设计"]');
    await valueOf(ribbon + ' input[aria-label="背景颜色"]', '#b9d4e3');
    await fill();
    await saveDocument();
    await reopenSavedOffice(name, first);
    await fill();
    await until(() => evaluate(`Boolean(${ui(first + ' ' + element)})`), 'render fixture content after a cold reopen ' + name);
    const saved = parts(name);
    assert.deepEqual(saved[relPath], original[relPath], relPath);
    if (type === smartTagsType) assert.deepEqual(saved[smartTagsPart], original[smartTagsPart], smartTagsPart);
    assert.ok(Object.keys(original).some(part => !Buffer.from(original[part]).equals(Buffer.from(saved[part]))), name);
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, name));
    await shot('relationships-' + key + '-cold-canvas');
    await edit();
    await open();
    await relation(key, mode, target, type);
    await shot('relationships-' + key + '-cold-inspector');
    await policy(key);
    await close();
    await toggleMax(false);
  }
  passed('PPTX-relationship-role-inspector-and-canvas');
  passed('PPTX-SmartTags-strict-and-transitional-relationship-cold-inspector');
}
