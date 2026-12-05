import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const target = 'pptx-15-section-organization.pptx';
const donor = 'pptx-16-cross-file-slide-import.pptx';
const pictureDeck = 'pptx-06-embedded-pictures-and-links.pptx';
const witness = mode => 'native-import-witness-' + mode + '.pptx';
const page = number => '.office-center .document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const primary = 'Source control desk';
const handoff = 'Handoff record';
const navigation = number => '.office-nav [data-slide-number="' + number + '"]';
const picker = '.document-reading-controls select.slide-picker';
const ribbon = '.document-ribbon:not([hidden])';
const selectTheme = '.form-popover select[aria-label="主题"]';
const samplePoints = [[.18,.22],[.32,.75],[.72,.21],[.83,.77]];

export const pptxSlideImportFixtures = [target, donor, pictureDeck];

export function preparePptxSlideImportCopies(project) {
  for (const theme of ['source','destination','picture']) copyFileSync(join(project, target), join(project, witness(theme)));
}

export async function checkPptxImportSlidesDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, pickerRow, pickerButton, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForFolder } = context;
  const deck = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument() })).content.presentation;
  const edit = () => hit('enter the existing native presentation editor', 'button.document-mode[aria-label="编辑"]');
  const expectContent = async (number, title) => until(() => evaluate(ui(page(number)) + '?.textContent.includes('
    + JSON.stringify(title) + ')'), 'render ' + title + ' on page ' + number);

  async function importCurrent(theme, file, selectedPages) {
    await hit('open existing slide insertion tools', ribbon + ' [role=tab][aria-label="开始"]');
    await hit('open the new-slide menu', ribbon + ' button[aria-label="新建幻灯片"]');
    await hit('select Insert slides from presentation', '[role=menuitem][aria-label="从文稿插入幻灯片"]');
    await until(() => evaluate(`Boolean(${ui(selectTheme)})`), 'display slide numbers and both theme options');
    await evaluate(`(() => {
      const theme = ${ui(selectTheme)};
      theme.value = ${JSON.stringify(theme)};
      theme.form.querySelector('input').value = ${JSON.stringify(selectedPages)};
      theme.form.requestSubmit();
    })()`);
    await waitForFolder(project);
    const row = pickerRow(join(project, file));
    await until(() => evaluate(`Boolean(${row})`), 'choose the actual donor file from the workspace');
    await evaluate(`${row}.click(); ${pickerButton('确认')}.click()`);
    await until(() => evaluate(`!${context.pathPicker}`), 'complete the folder-picker import');
  }

  async function selectReadingPage(number) {
    const single = '.document-reading-controls button[aria-label="单页查看"]';
    if (await evaluate(`Boolean(${ui(single)})`)) await hit('open one complete page in the reader', single);
    await until(() => evaluate(`Boolean(${ui(picker)})`), 'make the native page picker available');
    const fit = '.document-reading-controls button[aria-label="适应整页"]';
    if (await evaluate(`Boolean(${ui(fit)})`)) await hit('fit import witness on screen', fit);
    await valueOf(picker, String(number));
  }

  function colorAt(number, color) {
    return until(() => evaluate(`Array.from(${ui(page(number))}?.querySelectorAll('.slide-shape, .office-slide-geometry > path') ?? [])
      .some(shape => {
        const style = getComputedStyle(shape);
        return [style.backgroundColor,style.fill].includes(${JSON.stringify(color)});
      })`), 'paint the actual slide swatch as ' + color);
  }

  async function links(start) {
    const action = (number, label) => page(number) + ' .office-slide-link[aria-label=' + JSON.stringify(label) + ']';
    await expectContent(start, primary);
    await hit('follow the copied internal jump to the new handoff slide', action(start, 'Open handoff record'));
    await expectContent(start + 1, handoff);
    assert.equal(await evaluate(ui(picker) + '?.value'), String(start + 1));
    await hit('follow the copied return action to the new dispatch slide', action(start + 1, 'Return to control desk'));
    await expectContent(start, primary);
    assert.equal(await evaluate(ui(picker) + '?.value'), String(start));
  }

  async function semanticLinks(theme, expected) {
    const { slides } = await deck();
    const [first, source, destination] = slides;
    assert.deepEqual([source.name,destination.name], [primary,handoff]);
    assert.deepEqual([source.theme.colors.accent1,destination.theme.colors.accent1], [expected,expected]);
    assert.equal(source.master.partPath === first.master.partPath, theme === 'destination');
    const rels = [];
    for (const [start, end] of [[source,destination],[destination,source]]) {
      const shape = start.elements.find(item => item.clickAction?.kind === 'slide');
      assert.equal(shape?.clickAction.target, end.partPath);
      const current = (await host.runtime.dispatch('document.preview', { id:await activeDocument(),
        view:'pptx-agent-ast', selector:{ scope:'shape', slideId:start.id, shapeId:shape.id } })).content.pptx;
      assert.equal(current.shape.clickAction.target, end.partPath);
      rels.push({ slide:start.id, part:start.partPath, relationshipId:shape.clickAction.relationshipId,
        targetSlide:end.id, targetPart:end.partPath });
    }
    return { theme, expected, master:source.master.partPath, links:rels };
  }

  await resize(1760, 1040);
  for (const [theme, htmlColor, nativeColor] of [
    ['source','rgb(21, 96, 130)','#156082'], ['destination','rgb(79, 129, 189)','#4F81BD'],
  ]) {
    const name = witness(theme);
    const file = join(project,name);
    const original = readFileSync(file);
    await openOffice(name, page(1));
    await edit();
    await importCurrent(theme, donor, '1,2');
    await expectContent(2, primary);
    await colorAt(2, htmlColor);
    assert.deepEqual(readFileSync(file), original);
    const live = await semanticLinks(theme, nativeColor);
    await shot('pptx-16-import-' + theme + '-live');
    await saveDocument();
    await reopenSavedOffice(name, page(1));
    await selectReadingPage(2);
    await links(2);
    await colorAt(2, htmlColor);
    const cold = await semanticLinks(theme, nativeColor);
    assert.deepEqual(cold, live);
    await shot('pptx-16-import-' + theme + '-cold');
    if (savedChecklistSamples) {
      copyFileSync(file, join(savedChecklistSamples, 'pptx-16-desktop-import-' + theme + '-cold.pptx'));
      writeFileSync(join(savedChecklistSamples, 'pptx-16-desktop-import-' + theme + '.json'), JSON.stringify({ live,cold },null,2) + '\n');
    }
    await toggleMax(false);
  }

  const name = witness('picture');
  await openOffice(name, page(1));
  await edit();
  await importCurrent('destination', pictureDeck, '');
  const slides = (await deck()).slides;
  const picturePage = slides.findIndex(slide => slide.elements.some(shape => shape.type === 'image' && shape.resourceId?.includes('-import'))) + 1;
  assert.ok(picturePage > 1);
  const pictured = slides[picturePage - 1].elements.find(shape => shape.type === 'image' && shape.resourceId?.includes('-import'));
  if (picturePage !== 2) await hit('open the imported slide with a bitmap', navigation(picturePage));
  const image = page(picturePage) + ' [data-slide-text-object="slide:' + pictured.id + '"] .slide-picture-frame > img';
  const pixels = async () => until(() => evaluate(`(() => {
    const image = ${ui(image)};
    if (!image?.complete || image.naturalWidth < 10) return null;
    const canvas = document.createElement('canvas');
    canvas.width = image.naturalWidth;
    canvas.height = image.naturalHeight;
    const graphics = canvas.getContext('2d');
    graphics.drawImage(image,0,0);
    return { size:[canvas.width,canvas.height],
      samples:${JSON.stringify(samplePoints)}.map(([x,y]) =>
        Array.from(graphics.getImageData(Math.floor(canvas.width*x),Math.floor(canvas.height*y),1,1).data)) };
  })()`), 'decode real transferred image bytes on the slide canvas');
  const livePicture = await pixels();
  const original = unzipSync(readFileSync(join(project, pictureDeck)));
  const sourceImage = await loadImage(Buffer.from(original[pictured.resourceId.replace(/-import\d+/u, '')]));
  const sourceCanvas = createCanvas(sourceImage.width, sourceImage.height);
  const graphics = sourceCanvas.getContext('2d');
  graphics.drawImage(sourceImage, 0, 0);
  const sourcePixels = samplePoints.map(([x,y]) => Array.from(graphics.getImageData(Math.floor(sourceImage.width*x),
    Math.floor(sourceImage.height*y),1,1).data));
  assert.deepEqual(livePicture, { size:[sourceImage.width,sourceImage.height], samples:sourcePixels });
  await shot('pptx-06-import-picture-live');
  await saveDocument();
  await reopenSavedOffice(name, page(1));
  await selectReadingPage(picturePage);
  assert.deepEqual(await pixels(), livePicture);
  await shot('pptx-06-import-picture-cold');
  if (savedChecklistSamples) {
    copyFileSync(join(project,name), join(savedChecklistSamples,'pptx-06-desktop-import-picture-cold.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-06-desktop-import-picture.json'), JSON.stringify(livePicture,null,2) + '\n');
  }
  passed('PPTX-E055','PPTX-E056','PPTX-E057','PPTX-E058');
}
