import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const fixture = 'pptx-34-native-picture-batch-and-export.pptx';
export const pptxPictureBatchFixtures = [fixture];
const mutationFile = row => 'pptx-34-' + row.toLowerCase() + '-desktop-cold.pptx';
const exportName = 'pptx-34-export-source.pptx';
export function preparePptxPictureBatchCopies(project) {
  for (const name of ['E248', 'E249', 'E250', 'E251'].map(mutationFile).concat(exportName)) {
    copyFileSync(join(project, fixture), join(project, name));
  }
}
const selected = ['4', '5'];
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const asBuffer = bytes => Buffer.from(bytes);
const rgba = (canvas, x, y) => [...canvas.getImageData(x, y, 1, 1).data];
async function canvasFor(bytes) {
  const image = await loadImage(asBuffer(bytes));
  const ctx = createCanvas(image.width, image.height).getContext('2d');
  ctx.drawImage(image, 0, 0);
  return ctx;
}

export async function checkPptxPictureBatchDesktop(ctx) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot, waitForForm,
    project, savedChecklistSamples, passed, activeDocument, host, call, toggleMax } = ctx;
  const originalPath = join(project, fixture);
  const archive = unzipSync(readFileSync(originalPath));
  const original = [archive['ppt/media/image1.png'], archive['ppt/media/image2.jpg']];
  const reference = await Promise.all(original.map(canvasFor));
  const output = savedChecklistSamples ?? project;
  mkdirSync(output, { recursive: true });
  const evidence = {};
  const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape = id => paper + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
  const selectable = id => paper + ' [data-slide-shape=' + JSON.stringify(id) + ']';
  const action = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const preview = async selector => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'pptx-agent-ast', selector: { page: 1, ...selector },
  })).content;
  const picture = async id => (await preview({ scope: 'shape', shapeId: id })).pptx.shape;
  const slidePictures = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'workbench',
  })).content.presentation.slides[0].elements.filter(item => item.type === 'image');
  const revision = async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).revision;
  const form = async (label, fields) => {
    await hit(label, action(label));
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
      for (const [title,value] of Object.entries(${JSON.stringify(fields)})) {
        form.querySelector('[aria-label=' + JSON.stringify(title) + ']').value = value;
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const choose = async (ids = selected) => {
    await hit('select picture ' + ids[0], selectable(ids[0]));
    for (const id of ids.slice(1)) await evaluate(`${ui(selectable(id))}.dispatchEvent(new MouseEvent('click',{bubbles:true,shiftKey:true}))`);
    await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper + ' [data-slide-shape].office-active-object')}),
      item => item.dataset.slideShape).sort().join(',') === ${JSON.stringify([...ids].sort().join(','))}`), 'the exact native pictures are selected');
    await hit('open picture ribbon', '[role=tab][aria-label="图片工具"]');
  };
  const openEdit = async name => {
    await openOffice(name, paper);
    await hit('edit pictures', '.document-mode[aria-label="编辑"]');
    await choose();
  };
  const painted = async (id, expected) => {
    const source = await until(() => evaluate(`(() => {
      const image = ${ui(shape(id) + ' img')};
      return image?.complete && image.naturalWidth && image.currentSrc.startsWith('data:') ? image.currentSrc : '';
    })()`), 'visible picture ' + id + ' has decoded raster');
    const bytes = Buffer.from(source.split(',')[1], 'base64');
    if (expected) assert.deepEqual(bytes, asBuffer(expected));
    return bytes;
  };
  const rotation = () => until(() => evaluate(`[${selected.map(id => ui(shape(id))).join(',')}]
    .every(node => node?.style.transform.includes('90'))`), 'both chosen pictures visibly rotate');
  const sourceUnchanged = items => {
    assert.equal(items[2].resourceId, 'ppt/media/image1.png');
  };
  const verifyPixels = async (row, bytes, index) => {
    const raster = await canvasFor(bytes);
    const expected = reference[index];
    assert.deepEqual([raster.canvas.width, raster.canvas.height], [expected.canvas.width, expected.canvas.height]);
    const width = raster.canvas.width, height = raster.canvas.height;
    if (row === 'E249') {
      const corner = rgba(raster, 1, 1), center = rgba(raster, width >> 1, height >> 1);
      assert.equal(corner[3], 0);
      assert.equal(center[3], 255);
      const edge = x => {
        const column = raster.getImageData(x, 0, 1, height).data;
        return column.findIndex((value, index) => index % 4 === 3 && value > 200) >> 2;
      };
      const slope = edge(Math.floor(width / 4)) - edge(Math.floor(width * 3 / 4));
      assert.ok(slope >= 15 && slope <= 26, String(slope));
      return { corner, center, slope };
    }
    const untouched = rgba(raster, 15, 15), label = rgba(raster, width - 16, height - 20);
    assert.deepEqual(untouched, rgba(expected, 15, 15));
    assert.ok(label[0] < 130 && label[1] < 140 && label[3] === 255, JSON.stringify(label));
    const mark = raster.getImageData(width - 82, height - 45, 54, 24).data;
    const glyphPixels = mark.filter((value, index) => index % 4 === 0 && value > 170).length;
    const backgroundPixels = mark.filter((value, index) => index % 4 === 0 && value < 130).length;
    assert.ok(glyphPixels >= 40 && backgroundPixels >= 200, 'watermark glyphs contrast with its plate');
    return { label, untouched, glyphPixels, backgroundPixels };
  };

  await resize(1690, 1050);
  for (const [row, label, fields] of [
    ['E248', '批量旋转', { '每张旋转角度（°）': '90' }],
    ['E249', '批量校正倾斜', { '校正角度（°，−20 到 20）': '-7' }],
    ['E250', '批量添加水印', { 水印文字: 'QA 17B', '水印不透明度 (%)': '70' }],
    ['E251', '拼接所选图片', { 拼接方向: 'horizontal', 新图片名称: 'Pump pair panorama' }],
  ]) {
    const name = mutationFile(row);
    await openEdit(name);
    const baseline = await Promise.all(selected.map(picture));
    const beforeRevision = await revision();
    await form(label, fields);
    const items = await until(async () => {
      const current = await slidePictures();
      return (row === 'E248' ? current.slice(0, 2).every(item => item.rotation === 90)
        : row === 'E251' ? current.length === 4 && current[3].name === fields.新图片名称
          : current.slice(0, 2).every((item, i) => item.resourceId !== baseline[i].resourceId)) && current;
    }, row + ' updates the native AST');
    assert.equal(await revision(), beforeRevision + 1);
    const live = await Promise.all(selected.map(picture));
    sourceUnchanged(items);
    assert.deepEqual(live.map(item => item.bounds), baseline.map(item => item.bounds));
    if (row === 'E248') {
      assert.deepEqual(live.map(item => item.resourceId), baseline.map(item => item.resourceId));
      await rotation();
      evidence[row] = { rotation: live.map(item => item.rotation), bounds: live.map(item => item.bounds) };
    } else if (row === 'E251') {
      const panorama = items[3];
      assert.ok(panorama.bounds.y > Math.max(...items.slice(0, 3).map(item => item.bounds.y + item.bounds.height)));
      const pixels = await canvasFor(await painted(panorama.id));
      assert.deepEqual([pixels.canvas.width, pixels.canvas.height], [680, 235]);
      const left = rgba(pixels, 150, 120), right = rgba(pixels, 360 + 140, 120);
      assert.deepEqual(left, rgba(reference[0], 150, 120));
      assert.deepEqual(right, rgba(reference[1], 140, 120));
      evidence[row] = { id: panorama.id, part: panorama.resourceId, left, right };
    } else {
      const samples = [];
      for (const [i, id] of selected.entries()) {
        const bytes = await painted(id);
        samples.push({ id, sha256: sha(bytes), ...(await verifyPixels(row, bytes, i)) });
      }
      evidence[row] = samples;
    }
    await shot('checklist-pptx-34-' + row.toLowerCase() + '-live');
    await saveDocument();
    const saved = unzipSync(readFileSync(join(project, name)));
    assert.deepEqual(saved['ppt/slides/slide2.xml'], archive['ppt/slides/slide2.xml']);
    assert.deepEqual(saved['ppt/media/image1.png'], original[0]);
    await reopenSavedOffice(name, paper);
    if (row === 'E248') await rotation();
    else if (row === 'E251') await painted(evidence[row].id, saved[evidence[row].part]);
    else for (const [i, id] of selected.entries()) {
      const actual = await painted(id, saved[live[i].resourceId]);
      assert.equal(sha(actual), evidence[row][i].sha256);
    }
    if (row === 'E248') assert.deepEqual((await Promise.all(selected.map(picture))).map(item => item.rotation), [90, 90]);
    await shot('checklist-pptx-34-' + row.toLowerCase() + '-cold');
    if (savedChecklistSamples) copyFileSync(join(project, name), join(output, name));
    passed('PPTX-' + row);
    await toggleMax(false);
  }

  await openEdit(exportName);
  const before = await revision();
  const download = async (folder, filename, options) => {
    const directory = join(output, 'downloads', folder);
    mkdirSync(directory, { recursive: true });
    await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: directory });
    try {
      await form('导出所选图片', options);
      return await until(() => existsSync(join(directory, filename)) && readFileSync(join(directory, filename)), 'actual download ' + filename);
    } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  };
  const preserved = unzipSync(await download('source', 'slide-pictures.zip', { 输出格式: 'source', 文件命名: 'original' }));
  assert.deepEqual(Object.keys(preserved), ['Intake lineup.png', 'Filter lineup.jpg']);
  assert.deepEqual(asBuffer(preserved['Intake lineup.png']), asBuffer(original[0]));
  assert.deepEqual(asBuffer(preserved['Filter lineup.jpg']), asBuffer(original[1]));
  const converted = unzipSync(await download('converted', 'slide-pictures.zip', {
    输出格式: 'image/webp', 文件命名: 'numbered', 序号前缀: 'Audit 17B',
  }));
  assert.deepEqual(Object.keys(converted), ['Audit 17B-01.webp', 'Audit 17B-02.webp']);
  const convertedEvidence = [];
  for (const [index, bytes] of Object.values(converted).entries()) {
    assert.equal(asBuffer(bytes).toString('ascii', 8, 12), 'WEBP');
    const raster = await canvasFor(bytes), source = reference[index];
    assert.deepEqual([raster.canvas.width, raster.canvas.height], [source.canvas.width, source.canvas.height]);
    const convertedPixel = rgba(raster, 60, 105), sourcePixel = rgba(source, 60, 105);
    assert.ok(convertedPixel.every((value, i) => Math.abs(value - sourcePixel[i]) <= 16));
    convertedEvidence.push({ width: raster.canvas.width, height: raster.canvas.height, convertedPixel, sourcePixel });
  }
  await choose(['5']);
  const png = await download('single', 'Filter lineup.png', { 输出格式: 'image/png', 文件命名: 'original' });
  assert.equal(png.toString('ascii', 1, 4), 'PNG');
  const single = await canvasFor(png);
  assert.deepEqual([single.canvas.width, single.canvas.height], [320, 235]);
  assert.equal(await revision(), before);
  assert.equal(sha(readFileSync(join(project, exportName))), sha(readFileSync(originalPath)));
  evidence.exports = { source: Object.keys(preserved), converted: convertedEvidence, revision: before };
  writeFileSync(join(output, 'raster-samples.json'), JSON.stringify(evidence, null, 2) + '\n');
  passed('PPTX-E252', 'PPTX-E253', 'PPTX-E254', 'PPTX-E255');
}
