import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const name = 'pptx-42-notes-and-handout-masters.pptx';
export const pptxAuxiliaryMastersFixtures = [name];

export async function checkPptxAuxiliaryMastersDesktop(context) {
  const { openOffice, reopenSavedOffice, evaluate, until, hit, ui, valueOf, resize, shot,
    waitForForm, saveDocument, project, savedChecklistSamples, passed, call, mouseClick } = context;
  const g = pptxGuideDesktopDriver(context);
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
  const edit = async () => {
    await hit('enter native presentation edit mode', 'button.document-mode[aria-label="编辑"]');
    await g.wait('button.document-mode[aria-label="只读"]:not([aria-busy])','paint the editable document and its navigation');
  };

  await resize(1536, 968);
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  await edit();
  const model = await g.deck();
  const slide = model.slides[1];
  const drawing = slide.elements.find(item => item.type==='shape' && item.bounds?.width > 100000);
  assert.ok(drawing);
  const screen = '.document-body .slide-surface[data-document-page="2"]:not([hidden])';
  const selected = screen + ' [data-slide-shape=' + JSON.stringify(drawing.id) + ']';
  const goto = async () => {
    const row = '.office-nav button[data-slide-number="2"]';
    await g.wait(row,'show the second native thumbnail in the editor');
    await evaluate(ui(row) + '.scrollIntoView({block:"nearest"})');
    await g.nextFrame();
    await mouseClick(row);
  };
  await goto();
  await hit('select an actual drawing in the ordinary slide', selected);
  await evaluate(ui(selected) + '.focus({preventScroll:true})');
  await g.wait(selected+'.office-active-object','select the native drawing before switching master views');
  const viewport = () => evaluate(`(() => {
    const body = ${ui('.document-body')};
    const frame = body.getBoundingClientRect(), slide = ${ui(screen)}?.getBoundingClientRect();
    if (!slide) return;
    const x = frame.left+body.clientLeft+body.clientWidth/2;
    const y = frame.top+body.clientTop+body.clientHeight/2;
    return {x,y,left:(x-slide.left)/slide.width,top:(y-slide.top)/slide.height,width:slide.width,height:slide.height,
      scrollX:body.scrollLeft,scrollY:body.scrollTop};
  })()`);
  await valueOf('.slide-status-tools input[data-zoom]','180%');
  const enlarged = await until(async () => {
    const position = await viewport();
    return position?.width>1900 && position;
  },'zoom the ordinary slide before opening its masters');
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',x:enlarged.x,y:enlarged.y,deltaX:122,deltaY:82});
  const start = await until(async () => {
    const current = await viewport();
    return Math.abs(current.scrollX-enlarged.scrollX)>20 && Math.abs(current.scrollY-enlarged.scrollY)>20 && current;
  },'pan the ordinary slide away from the initial point on both axes');
  const restored = {};
  async function assertNormalVision(kind) {
    await g.wait(selected+'.office-active-object','restore the ordinary slide selection after closing '+kind);
    await until(() => evaluate('document.activeElement === ' + ui(selected)), 'return keyboard focus to the ordinary drawing after closing '+kind);
    restored[kind] = await until(async () => {
      const now = await viewport();
      const dx = (now.left-start.left)*now.width, dy = (now.top-start.top)*now.height;
      return Math.abs(dx)<=2 && Math.abs(dy)<=2 && Math.abs(now.width-start.width)<=1 && {dx,dy};
    },'restore the zoom and both axes of the ordinary canvas after closing '+kind);
  }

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
  await g.history('撤销');
  await assertLeft(635_000);
  await g.history('重做');
  await assertLeft(1_016_000);
  await shot('checklist-pptx-42-notes-master-header-moved');
  await close();
  await assertNormalVision('notes');
  await shot('pptx-013-returned-view-after-notes-master');
  await enter('handout');
  await assertText('handout', 'Harbor inspection');
  await assertText('handout', 'Field operations · Handout');
  await assertHandout(3);
  await valueOf(counts, '4');
  await assertHandout(4);
  await g.history('撤销');
  await assertHandout(3);
  await g.history('重做');
  await assertHandout(4);
  await shot('checklist-pptx-42-handout-four-slides');
  await close();
  await assertNormalVision('handout');
  await g.tab('视图');
  await g.tool('幻灯片母版');
  const layout = '.office-master-nav [data-master-kind="layout"][data-master-part=' + JSON.stringify(slide.layout.partPath) + ']';
  await g.wait(layout,'locate the ordinary slide layout in the native master hierarchy');
  await mouseClick(layout);
  await g.wait('.office-master-paper[aria-label="版式画布"]','show the native layout behind the ordinary slide');
  await close();
  await assertNormalVision('layout');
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
  await goto();
  await g.wait(screen,'restore the saved ordinary slide for playback');
  await g.present();
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface[data-slide-id=' + JSON.stringify(slide.id) + ']';
  await g.wait(stage,'show the original slide after saving both auxiliary masters');
  await shot('pptx-013-ordinary-slide-after-master-edits');
  await g.cancel();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-42-auxiliary-masters-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-013-master-viewport-proof.json'),JSON.stringify({slide:slide.id,drawing:drawing.id,start,restored},null,2)+'\n');
  }
  passed('PPTX-E075', 'PPTX-E076', 'PPTX-E346');
  passed('PPTX-013 notes and handout masters restore editor selection, focus and view after real writes');
}
