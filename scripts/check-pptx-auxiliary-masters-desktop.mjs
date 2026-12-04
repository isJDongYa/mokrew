import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-42-notes-and-handout-masters.pptx';
export const pptxAuxiliaryMastersFixtures = [name];

export async function checkPptxAuxiliaryMastersDesktop(context) {
  const { openOffice, reopenSavedOffice, evaluate, until, hit, ui, valueOf, resize, shot,
    waitForForm, saveDocument, project, savedChecklistSamples, passed } = context;
  const paper = kind => `.office-master-paper[data-master-canvas="${kind}"]`;
  const ph = (kind, role) => paper(kind) + ` .office-master-placeholder[data-placeholder-type="${role}"]`;
  const command = label => `button[aria-label="${label}"]:not(:disabled)`;
  const assertCanvas = async kind => {
    await until(() => evaluate(`(() => {
      const canvas = ${ui(paper(kind))};
      const size = canvas?.getBoundingClientRect();
      return size?.height > 20 && Math.abs(size.width / size.height - .75) < .015;
    })()`), kind + ' master opens an actual portrait canvas');
    for (const role of ['hdr', 'dt', 'ftr', 'sldNum']) {
      await until(() => evaluate(`Boolean(${ui(ph(kind, role))})`), kind + ' master ' + role + ' overlay');
    }
  };
  const assertText = (kind, contents) => until(() => evaluate(
    `Array.from(${ui(paper(kind))}?.querySelectorAll('.slide-shape') ?? []).some(shape =>
      shape.textContent.includes(${JSON.stringify(contents)}))`), 'rendered master text: ' + contents);
  const enter = async kind => {
    await hit('open master selection', '[role=tab][aria-label="视图"]');
    await hit('open ' + kind + ' editing view', command(kind === 'notes' ? '备注母版' : '讲义母版'));
    await assertCanvas(kind);
  };
  const close = () => hit('return to the slide from the master', command('关闭母版视图'));
  const assertLeft = x => until(() => evaluate(
    `Math.abs(parseFloat(${ui(ph('notes', 'hdr'))}?.style.left) - ${x / 6_858_000 * 100}) < .01`),
  'native notes header has the expected physical position');
  const counts = '.document-ribbon select[aria-label="每页幻灯片数"]';
  const assertHandout = count => until(() => evaluate(`(() => {
    const layout = ${ui(paper('handout') + ' .office-handout-master-layout')};
    return layout?.dataset.handoutCount === '${count}'
      && layout.querySelectorAll(':scope > .slide-surface').length === ${count}
      && layout.firstElementChild.textContent.includes('Layout color mapping');
  })()`), count + ' actual slide canvases in the handout');
  const edit = () => hit('enter native presentation edit mode', 'button.document-mode[aria-label="编辑"]');

  await resize(1536, 968);
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  await edit();
  await enter('notes');
  await assertText('notes', 'Inspection reference');
  await assertText('notes', 'Field operations · Notes');
  await assertLeft(635_000);
  await hit('select the notes header placeholder', ph('notes', 'hdr'));
  await hit('edit native placeholder coordinates', command('移动占位符'));
  const coordinate = '.form-popover input[aria-label="左（pt）"]';
  await evaluate(`(() => {
    const number = ${ui(coordinate)}; number.value = '80'; number.form.requestSubmit();
  })()`);
  await waitForForm();
  await assertLeft(1_016_000);
  await shot('checklist-pptx-42-notes-master-header-moved');
  await close();
  await enter('handout');
  await assertText('handout', 'Harbor inspection');
  await assertText('handout', 'Field operations · Handout');
  await assertHandout(3);
  await valueOf(counts, '4');
  await assertHandout(4);
  await shot('checklist-pptx-42-handout-four-slides');
  await close();
  await saveDocument();
  const stored = unzipSync(readFileSync(join(project, name)));
  assert.match(Buffer.from(stored['ppt/notesMasters/notesMaster1.xml']).toString(), /<a:off x="1016000" y="405000"/u);
  assert.match(Buffer.from(stored['ppt/presProps.xml']).toString(), /<p:prnPr prnWhat="handouts4"/u);
  await reopenSavedOffice(name, '.slide-surface[data-document-page="1"]');
  await edit();
  await enter('notes');
  await assertLeft(1_016_000);
  await close();
  await enter('handout');
  await assertHandout(4);
  await close();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-42-auxiliary-masters-desktop-reopened.pptx'));
  }
  passed('PPTX-E075', 'PPTX-E076', 'PPTX-E346');
}
