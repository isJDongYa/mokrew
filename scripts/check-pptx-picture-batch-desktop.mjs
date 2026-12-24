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
import { downloadedZip } from './document-check.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync, zipSync } from 'fflate';

const fixture = 'pptx-34-native-picture-batch-and-export.pptx';
export const pptxPictureBatchFixtures = [fixture];
const mutationFile = row => 'pptx-34-' + row.toLowerCase() + '-desktop-cold.pptx';
const duplicateName = 'pptx-34-duplicate-names.pptx';
const exportName = 'pptx-34-export-source.pptx';
export function preparePptxPictureBatchCopies(project) {
  for (const name of ['E248', 'E249', 'E250', 'E251', 'E251V', 'S60', 'S58', 'S59', 'S57', 'S53', 'S55', 'S47', 'S54ratio','S54fixed','S53unit','S57bg','S57clear',
    'S56cw','S56ccw','S56h','S56v','S41scale'].map(mutationFile).concat(exportName)) {
    copyFileSync(join(project, fixture), join(project, name));
  }
  const duplicates = unzipSync(readFileSync(join(project, fixture)));
  const slidePart = 'ppt/slides/slide1.xml';
  duplicates[slidePart] = Buffer.from(Buffer.from(duplicates[slidePart]).toString()
    .replaceAll('Intake lineup', 'Sample').replaceAll('Filter lineup', 'sample')
    .replace(/Shared photo control(.*?<p:blipFill>.*?)<a:stretch>/su,'sample$1<a:srcRect l="-5000"/><a:stretch>'));
  const transparent = createCanvas(360,220);
  const stamp = transparent.getContext('2d');
  stamp.fillStyle = '#888833'; stamp.fillRect(40,40,200,120);
  duplicates['ppt/media/image1.png'] = transparent.encodeSync('png');
  writeFileSync(join(project, duplicateName), zipSync(duplicates));
  const tilted = unzipSync(readFileSync(join(project, fixture)));
  for (const [file, angle] of [['image1.png', -8], ['image2.jpg', 6]]) {
    const canvas = createCanvas(600, 420);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = 'white'; ctx.fillRect(0,0,600,420);
    ctx.translate(300,210); ctx.rotate(angle * Math.PI / 180); ctx.fillStyle = '#252525';
    for (let y = -110; y <= 110; y += 22) for (let x = -225; x < 200; x += 62) ctx.fillRect(x,y,48,8);
    tilted['ppt/media/' + file] = canvas.encodeSync(angle < 0 ? 'png' : 'jpeg');
  }
  writeFileSync(join(project, mutationFile('S55auto')), zipSync(tilted));
  const mark = createCanvas(30,30);
  const ink = mark.getContext('2d'); ink.fillStyle = '#c125a9'; ink.fillRect(0,0,30,30);
  writeFileSync(join(project, 'pptx-34-watermark.png'), mark.encodeSync('png'));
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
  const preview = async selector => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'pptx-agent-ast', selector: { page: 1, ...selector },
  })).content;
  const picture = async id => (await preview({ scope: 'shape', shapeId: id })).pptx.shape;
  const slidePictures = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'workbench',
  })).content.presentation.slides[0].elements.filter(item => item.type === 'image');
  const revision = async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).revision;
  const pictureCommand = async label => {
    const group = label==='导出所选图片'?'导出':'批量处理';
    const command = 'button[data-office-command][aria-label='+JSON.stringify(label)+']:not(:disabled)';
    const ribbon = '.document-ribbon:not([hidden]) ';
    const button = await until(()=>evaluate(`(() => {
      const visible=selector=>{
        const item=document.querySelector(selector);
        return item && !item.closest('[inert]') && item.checkVisibility({visibilityProperty:true}) && item;
      };
      for(const selector of ${JSON.stringify([ribbon+command,'.office-group-popup '+command])}) {
        if(visible(selector)) return selector;
      }
      const entry=visible(${JSON.stringify('[role=menuitem][aria-label='+JSON.stringify(group)+']')});
      const more=visible(${JSON.stringify(ribbon+'.office-group-trigger[aria-label='+JSON.stringify(group)+']')});
      const overflow=visible(${JSON.stringify(ribbon+'.office-group-overflow')});
      (entry || more || overflow)?.click();
    })()`),'find visible '+label);
    await evaluate(ui(button)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    await ctx.mouseClick(button);
  };
  const batchAction = async label => {
    await pictureCommand('批量处理');
    await hit(label,'[role=menuitem][aria-label='+JSON.stringify(label)+']:not(:disabled)');
  };
  const form = async (label, fields) => {
    if (label) await pictureCommand(label);
    await until(()=>evaluate('Boolean('+ui('.form-popover form,form.form-popover')+')'),'show the '+label+' form');
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form') || document.querySelector('form.form-popover');
      for (const [title,value] of Object.entries(${JSON.stringify(fields)})) {
        const item = form.querySelector('[aria-label=' + JSON.stringify(title) + ']');
        item.value = value;
        item.dispatchEvent(new Event('input',{bubbles:true}));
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
    await hit('open picture ribbon', '.document-ribbon:not([hidden]) [role=tab][aria-label="图片工具"]');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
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
  if (ctx.pictureOptionsOnly) return pictureOptions({ ...ctx, openEdit, batchAction, slidePictures, revision,
    choose, output, painted, paper });
  if (ctx.pictureExportOnly) return runExports();
  if (ctx.pictureDeckOnly) return pictureDeck({ ...ctx, openEdit, batchAction, revision, choose, output, paper });
  for (const [row, label, fields] of [
    ['E248', '批量旋转', { '每张旋转角度（°）': '90' }],
    ['E249', '批量校正倾斜', { '校正角度（°，−20 到 20）': '-7' }],
    ['E250', '批量添加水印', { 水印文字: 'QA 17B', '水印不透明度 (%)': '70' }],
    ['E251', '拼接所选图片', { 拼接方向: 'horizontal', 新图片名称: 'Pump pair panorama' }],
    ['E251V', '拼接所选图片', { 拼接方向: 'vertical', 新图片名称: 'Pump pair portrait' }],
  ]) {
    const name = mutationFile(row);
    await openEdit(name);
    const baseline = await Promise.all(selected.map(picture));
    const beforeRevision = await revision();
    const stitched = row.startsWith('E251');
    const horizontal = row==='E251';
    if (stitched) {
      const dialog = 'dialog[open][aria-label="拼接所选图片"]';
      const configure = async () => {
        await pictureCommand(label);
        await until(() => evaluate('Boolean(' + ui(dialog) + ')'), 'show stitching preview');
        await evaluate(`(() => {
          const modal = ${ui(dialog)};
          const control = modal.querySelectorAll('select')[1];
          control.value = ${JSON.stringify(fields.拼接方向)};
          modal.querySelector('[aria-label="新图片名称"]').value = ${JSON.stringify(fields.新图片名称)};
          control.dispatchEvent(new Event('input', {bubbles:true}));
        })()`);
        const preview = await evaluate(ui(dialog + ' [role="status"]') + '.textContent');
        assert.ok(preview.endsWith(horizontal?'680 × 235 px':'320 × 443 px'),preview);
      };
      await configure();
      await hit('cancel stitching',dialog + ' footer button[aria-label="取消"]');
      await until(() => evaluate('!' + ui(dialog)), 'dismiss the preview');
      assert.equal(await revision(),beforeRevision);
      assert.deepEqual(await Promise.all(selected.map(picture)),baseline);
      await configure();
      await hit('apply the new PNG',dialog + ' button[aria-label="插入拼接图片"]');
    } else await form(label, fields);
    const items = await until(async () => {
      const current = await slidePictures();
      return (row === 'E248' ? current.slice(0, 2).every(item => item.rotation === 90)
        : stitched ? current.length === 4 && current[3].name === fields.新图片名称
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
    } else if (stitched) {
      const panorama = items[3];
      assert.ok(panorama.bounds.y > Math.max(...items.slice(0, 3).map(item => item.bounds.y + item.bounds.height)));
      const pixels = await canvasFor(await painted(panorama.id));
      assert.deepEqual([pixels.canvas.width, pixels.canvas.height], horizontal ? [680, 235] : [320,443]);
      const left = horizontal ? rgba(pixels,150,120) : rgba(pixels,133,106);
      const right = horizontal ? rgba(pixels,500,120) : rgba(pixels,140,328);
      assert.deepEqual(left, rgba(reference[0], 150, 120));
      assert.deepEqual(right, rgba(reference[1], 140, 120));
      assert.deepEqual(live.map(item => item.resourceId),baseline.map(item=>item.resourceId));
      evidence[row] = { id: panorama.id, part: panorama.resourceId, direction: fields.拼接方向,
        width: pixels.canvas.width, height: pixels.canvas.height, first:left, second:right };
      await hit('undo stitched image','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(async () => (await slidePictures()).length === 3,'remove only stitched picture');
      await hit('redo stitched image','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
      await until(async () => (await slidePictures())[3]?.resourceId === panorama.resourceId, 'redo the same media');
      assert.deepEqual(await slidePictures(),items);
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
    else if (stitched) await painted(evidence[row].id, saved[evidence[row].part]);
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

  const panel = 'dialog.pptx-picture-adjustment[open]';
  const confirm = panel + ' button[aria-label="应用到所选图片"]:not(:disabled)';
  const history = async label => hit(label, '.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)');
  for (const [row, label, options] of [
    ['S54fixed', '按尺寸裁剪图片', {'裁剪宽度':'249','裁剪高度':'460','圆角半径（px）':'30'}],
    ['S54ratio', '按尺寸裁剪图片', {'裁剪方式':'1','裁剪宽度':'4','裁剪高度':'3','水平位置 (%)':'0'}],
    ['S56cw','旋转与翻转图片',{'旋转与翻转':'0'}],
    ['S56ccw','旋转与翻转图片',{'旋转与翻转':'1'}],
    ['S56h','旋转与翻转图片',{'旋转与翻转':'2'}],
    ['S56v','旋转与翻转图片',{'旋转与翻转':'3'}],
    ['S57clear', '移除或替换背景', { '背景填充': '0' }],
    ['S57bg', '移除或替换背景', { '背景填充': '2' }],
    ['S41scale','修改图片尺寸',{'缩放比例 (%)':'50'}],
    ['S53unit', '修改图片尺寸', { '尺寸模式':'1','单位':'2','宽度':'25.4','高度':'50.8','等比适应指定范围':false }],
    ['S60', '锐化', { '锐化强度 (%)': '95' }],
    ['S58', '给图片加文字', { '文字内容': 'Filter B', '字色': '#eb1224', '位置': '2' }],
    ['S59', '文字和图片水印', { '文字内容': 'Local proof', '平铺': true, '位置': '9', '水平位置 (%)': '42', '角度 (°)': '-22' }],
    ['S57', '移除或替换背景', { '背景填充': '1', '背景颜色': '#af6560' }],
    ['S53', '修改图片尺寸', { '尺寸模式':'1','宽度': '180', '高度': '180' }],
    ['S47', '文字和图片水印', { '水印类型': '1', '平铺': true, '不透明度 (%)': '100' }],
    ['S55auto', '自动矫正', {}],
    ['S55', '自动矫正', { '逐张自动判断': false, '手动角度 (°)': '-4' }],
  ]) {
    const name = mutationFile(row);
    await openEdit(name);
    const before = await revision();
    const initial = unzipSync(readFileSync(join(project, name)));
    const start = await slidePictures();
    const show = async () => {
      await batchAction(label);
      await until(() => evaluate('Boolean(' + ui(panel) + ')'), 'open ' + label);
      await evaluate(`(() => {
        const panel = ${ui(panel)};
        for (const [label,value] of Object.entries(${JSON.stringify(options)})) {
          const entry = panel.querySelector('[aria-label=' + JSON.stringify(label) + ']');
          if (entry.type === 'checkbox') entry.checked = value;
          else entry.value = value;
          entry.dispatchEvent(new Event('input', { bubbles: true }));
        }
      })()`);
      if (row === 'S54fixed' || row === 'S53unit') await hit('exchange the two dimensions',panel+' [aria-label="交换宽高"]');
      if (row === 'S47' || row === 'S57bg') {
        const { root } = await call('DOM.getDocument');
        const { nodeId } = await call('DOM.querySelector', { nodeId: root.nodeId, selector: panel + ' input[type="file"]' });
        await call('DOM.setFileInputFiles', { nodeId, files: [join(project, 'pptx-34-watermark.png')] });
      }
      await until(() => evaluate('Boolean(' + ui(confirm) + ')'), 'render ' + label);
      if (row === 'S55auto') {
        const status = ui(panel + ' [role="status"]');
        for (const [index, angle] of [[0,8],[1,-6],[0,8]]) {
          await evaluate(`(() => {
            const select = ${ui(panel + ' [aria-label="预览图片"]')};
            select.value = '${index}'; select.dispatchEvent(new Event('input', { bubbles: true }));
          })()`);
          await until(() => evaluate('Boolean(' + ui(confirm) + ')'), 'estimate each correction');
          const result = await evaluate(status + '.textContent');
          assert.ok(Math.abs(parseFloat(result.split(' ').at(-1)) - angle) < .21, result);
        }
      }
    };
    await show();
    await hit('cancel ' + label, panel + ' header button');
    await until(() => evaluate('!' + ui(panel)), 'cancel preview');
    assert.equal(await revision(), before);
    assert.deepEqual(await slidePictures(), start);
    await show();
    const preview = await evaluate(ui(panel + ' img') + '.src');
    const path = join(output, 'downloads', row);
    mkdirSync(path, { recursive: true });
    await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: path });
    let files;
    try {
      await hit('export only ' + label, panel + ' button[aria-label="导出副本"]');
      const file = join(path, 'slide-pictures.zip');
      files = unzipSync(await until(() => downloadedZip(file), 'download ' + name));
    } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
    assert.equal(await revision(), before);
    assert.deepEqual(Object.keys(files), ['Intake lineup.png', 'Filter lineup.png']);
    assert.deepEqual(Buffer.from(preview.split(',')[1], 'base64'), Buffer.from(Object.values(files)[0]));
    await shot('pptx-picture-preview-' + row);
    await hit('apply ' + label, confirm);
    const applied = await until(async () => {
      const pictures = await slidePictures();
      return pictures.slice(0,2).every((item,i) => item.resourceId !== start[i].resourceId) && pictures;
    }, 'commit one picture transaction');
    sourceUnchanged(applied);
    assert.equal(await revision(), before + 1);
    await history('撤销');
    await until(async () => (await slidePictures()).every((item,i) => item.resourceId === start[i].resourceId), 'undo ' + label);
    await history('重做');
    await until(async () => (await slidePictures()).every((item,i) => item.resourceId === applied[i].resourceId), 'redo ' + label);
    await saveDocument();
    const saved = unzipSync(readFileSync(join(project, name)));
    assert.deepEqual(saved['ppt/media/image1.png'], initial['ppt/media/image1.png']);
    assert.deepEqual(saved['ppt/slides/slide2.xml'], archive['ppt/slides/slide2.xml']);
    await reopenSavedOffice(name, paper);
    evidence[row] = [];
    for (const [i, id] of selected.entries()) {
      const bytes = saved[applied[i].resourceId];
      assert.deepEqual(bytes, Object.values(files)[i]);
      await painted(id, bytes);
      const canvas = await canvasFor(bytes);
      if (row === 'S57') assert.deepEqual(rgba(canvas,0,0), [175,101,96,255]);
      if (row === 'S57bg') assert.deepEqual(rgba(canvas,0,0), [193,37,169,255]);
      if (row === 'S57clear') {
        assert.equal(rgba(canvas,0,0)[3],0);
        assert.ok(canvas.getImageData(0,0,canvas.canvas.width,canvas.canvas.height).data.some((c,j) => j%4===3 && c===255));
      }
      if (row === 'S41scale') assert.deepEqual([canvas.canvas.width,canvas.canvas.height],
        [Math.round(reference[i].canvas.width / 2),Math.round(reference[i].canvas.height / 2)]);
      if (row === 'S53unit') assert.deepEqual([canvas.canvas.width,canvas.canvas.height],[192,96]);
      if (row === 'S54fixed') {
        assert.deepEqual([canvas.canvas.width,canvas.canvas.height],[460,249]);
        assert.equal(rgba(canvas,0,0)[3],0);
      }
      if (row === 'S54ratio') {
        assert.deepEqual([canvas.canvas.width,canvas.canvas.height],[313,235]);
        for(let x=0;x<313;x+=17)assert.deepEqual(rgba(canvas,x,100),rgba(reference[i],x,100));
      }
      if (row.startsWith('S56')) {
        const { width:w,height:h }=reference[i].canvas;
        const turned = row==='S56cw'||row==='S56ccw';
        assert.deepEqual([canvas.canvas.width,canvas.canvas.height],turned?[h,w]:[w,h]);
        const dest = {
          S56cw:(x,y)=>[h-y-1,x], S56ccw:(x,y)=>[y,w-x-1], S56h:(x,y)=>[w-x-1,y], S56v:(x,y)=>[x,h-y-1],
        }[row];
        for(let x=0;x<w;x+=11)for(let y=0;y<h;y+=13) assert.deepEqual(rgba(canvas,...dest(x,y)),rgba(reference[i],x,y));
      }
      if (row === 'S53') assert.equal(canvas.canvas.width, 180);
      if (row === 'S47') assert.deepEqual(rgba(canvas, canvas.canvas.width >> 1, canvas.canvas.height >> 1), [193,37,169,255]);
      if (row === 'S55auto') {
        const edge = x => canvas.getImageData(x,50,1,250).data.findIndex((v,i) => i%4 === 0 && v < 100) >> 2;
        assert.ok(edge(130) > 0 && Math.abs(edge(130) - edge(402)) <= 1);
      }
      const w=canvas.canvas.width, h=canvas.canvas.height;
      const edges = [[0,0],[w-1,0],[0,h-1],[w-1,h-1],[w>>1,h>>1]].map(([x,y]) => rgba(canvas,x,y)[3]);
      if (row.startsWith('S55')) assert.deepEqual(edges,[0,0,0,0,255]);
      evidence[row].push({ id, width:w, height:h, alpha:edges, hash: sha(bytes) });
    }
    if (savedChecklistSamples) copyFileSync(join(project, name), join(output, name));
    writeFileSync(join(output, 'raster-samples.json'), JSON.stringify(evidence, null, 2) + '\n');
    passed('PPTX-U-' + row + ' adjustment');
    await toggleMax(false);
  }
  return runExports();

  async function runExports() {
    await openEdit(exportName);
    const before = await revision();
    const download = async (folder, filename, options, opened = false) => {
      const directory = join(output, 'downloads', folder);
      mkdirSync(directory, { recursive: true });
      await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: directory });
      try {
        await form(opened ? '' : '导出所选图片', options);
        return await until(() => {
          const path=join(directory,filename);
          if(!existsSync(path))return;
          const bytes=readFileSync(path);
          if(filename.endsWith('.zip')&&!bytes.subarray(-22).includes(Buffer.from([80,75,5,6])))return;
          if(filename.endsWith('.png')&&!bytes.subarray(-12).includes(Buffer.from('IEND')))return;
          return bytes.length&&bytes;
        },'actual download '+filename);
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
    const setInput = (panel, label, value) => evaluate(`(() => {
      const input = ${ui(panel + ' [aria-label='+JSON.stringify(label)+']')};
      input.value = ${JSON.stringify(value)};
      input.dispatchEvent(new Event('input',{bubbles:true}));
    })()`);
    const dialog = '.pptx-picture-export';
    const names = () => evaluate('Array.from(document.querySelectorAll(".pptx-export-names > div > span"),node=>node.textContent)');
    const menu = async (entry, format, naming) => {
      await batchAction(entry);
      assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".pptx-picture-export select"), c=>c.value)'),['selected',format,naming]);
    };
    await choose();
    await menu('导出图片','source','original');
    assert.deepEqual(await names(),Object.keys(preserved));
    const fromMenu = unzipSync(await download('source-menu','slide-pictures.zip',{},true));
    assert.deepEqual(fromMenu,preserved);
    await menu('导出并重命名','source','numbered');
    await setInput(dialog,'序号前缀','  ');
    await hit('reject empty prefix',dialog+' [type=submit]');
    assert.ok(await evaluate(ui(dialog+' [role=alert]')+'.textContent.includes("前缀")'));
    await setInput(dialog,'序号前缀','校样');
    await setInput(dialog,'起始序号','12');
    await setInput(dialog,'序号间隔','0');
    assert.deepEqual(await names(),[]);
    await setInput(dialog,'序号间隔','3');
    assert.deepEqual(await names(),['校样-12.png','校样-15.jpg']);
    await hit('swap planned outputs',dialog+' [aria-label="上移 校样-15.jpg"]');
    const planned = await names();
    assert.deepEqual(planned,['校样-12.jpg','校样-15.png']);
    assert.equal(existsSync(join(output,'downloads','renamed','slide-pictures.zip')),false);
    const renamed = unzipSync(await download('renamed','slide-pictures.zip',{},true));
    assert.deepEqual(Object.keys(renamed),planned);
    assert.deepEqual(renamed[planned[0]], original[1]);
    assert.deepEqual(renamed[planned[1]], original[0]);
    await batchAction('压缩体积');
    const compression = 'dialog.slide-compress[open]';
    assert.equal(await evaluate(ui(compression+' [aria-label="压缩方式"]')+'.value'),'each');
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".slide-compress-row:has(input:checked)"), c=>c.dataset.picture)'),['256:4','256:5']);
    await setInput(compression,'压缩方式','resolution');
    await setInput(compression,'分辨率','0');
    await setInput(compression,'最长边（像素）','160');
    const qualities = [];
    for(const rate of ['20','75','20']) {
      await setInput(compression,'JPEG 品质 (%)',rate);
      const bytes = await until(()=>evaluate('Number('+ui('.slide-compress-row[data-picture="256:5"]')+'.dataset.outputBytes)'),'JPEG estimated bytes');
      qualities.push(bytes);
    }
    assert.ok(qualities[0]<qualities[1] && qualities[0]===qualities[2],JSON.stringify(qualities));
    await hit('discard JPEG preview',compression+' [aria-label=取消]');
    await hit('quit preview',compression+' [aria-label=放弃并退出]');
    assert.equal(await revision(),before);
    assert.equal(sha(readFileSync(join(project, exportName))),sha(readFileSync(originalPath)));
    const copyPath = join(project,duplicateName);
    const sourceHash = sha(readFileSync(copyPath));
    await hit('return to read mode','.document-mode[aria-label="只读"]');
    await until(()=>evaluate('Boolean('+ui('.document-mode[aria-label="编辑"]')+')'),'return to reader');
    await toggleMax(false);
    await openEdit(duplicateName);
    const duplicateRevision = await revision();
    const flatten = {};
    for (const format of ['png','jpeg']) {
      await menu('导出并转换格式','image/png','original');
      await setInput(dialog,'输出格式','image/'+format);
      assert.equal(await evaluate(ui(dialog+' small')+'.hidden'),format!=='jpeg');
      const ext = format === 'png' ? 'png' : 'jpg';
      const expected = ['Sample.'+ext,'sample-2.'+ext];
      assert.deepEqual(await names(),expected);
      const archive = unzipSync(await download('duplicates-'+format,'slide-pictures.zip',{},true));
      assert.deepEqual(Object.keys(archive),expected);
      for(const file of expected) assert.equal(Buffer.from(archive[file]).toString('hex',0,2),format==='png'?'8950':'ffd8');
      const first = await canvasFor(archive[expected[0]]);
      const corner = rgba(first,0,0);
      assert.deepEqual(corner,format==='png'?[0,0,0,0]:[255,255,255,255]);
      assert.ok(rgba(first,91,67)[0]<155);
      flatten[format] = {expected,corner};
    }
    await batchAction('压缩体积');
    const ctl = label => compression+' [aria-label='+JSON.stringify(label)+']';
    const queue = async () => until(()=>evaluate(`(() => {
      const ready = [...document.querySelectorAll('.slide-compress-row:has(input:checked)')];
      return ready.every(element=>element.dataset.outputBytes) &&
        ready.map(element => [element.dataset.picture,Number(element.dataset.outputBytes)]);
    })()`), 'pending pictures finish');
    const check = id => hit('toggle picture '+id,compression+' [data-picture="256:'+id+'"] input');
    assert.equal((await queue()).length,2);
    await check('5');
    assert.deepEqual((await queue()).map(item=>item[0]),['256:4']);
    await hit('empty queue',ctl('清空队列'));
    assert.equal(await evaluate(ui(ctl('导出副本'))+'.disabled'),true);
    await check('6');
    assert.equal((await queue()).length,1);
    await hit('reset to active pictures',ctl('重置'));
    assert.deepEqual((await queue()).map(item=>item[0]),['256:4','256:5']);
    await check('6');
    await hit('see tiles',ctl('图块视图'));
    await queue();
    await until(()=>evaluate('document.querySelectorAll(".slide-compress-tiles img").length===3'),'three preview tiles');
    await hit('force unsupported negative crop',ctl('删除图片裁剪区域'));
    const retry = ctl('重试')+':not([hidden])';
    await until(()=>evaluate('Boolean('+ui(retry)+')'),'retry for negative crop');
    for (const action of ['导出副本','压缩']) assert.equal(await evaluate(ui(ctl(action))+'.disabled'),true);
    await check('6');
    await queue();
    assert.equal(await evaluate(ui(ctl('导出副本'))+'.disabled'),false);
    await hit('keep pixels outside the crop',ctl('删除图片裁剪区域'));
    await hit('retry third picture',retry);
    assert.equal((await queue()).length,3);
    await evaluate('(()=>{const s='+ui(ctl('压缩程度'))+';s.value="65";s.dispatchEvent(new Event("change"))})()');
    const balanced = await queue();
    assert.equal(await evaluate(ui(ctl('JPEG 品质 (%)'))+'.value'),'65');
    await setInput(compression,'压缩方式','each');
    await setInput(compression,'目标体积','0.9');
    const estimates = await queue();
    assert.ok(estimates.length===3 && estimates.every(pair=>pair[1]<0.9*1024),JSON.stringify(estimates));
    const queueFolder = join(output,'downloads','queue');
    mkdirSync(queueFolder,{recursive:true});
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:queueFolder});
    try {
      await hit('download a compressed copy for each use',ctl('导出副本'));
      const name = join(queueFolder,'compressed-pictures.zip');
      const exported = unzipSync(await until(()=>downloadedZip(name),'compressed queue files'));
      assert.deepEqual(Object.keys(exported),['Sample.png','sample.jpg','sample-2.png']);
      assert.deepEqual(Object.values(exported).map(item=>item.length),estimates.map(pair=>pair[1]));
      for(const bytes of Object.values(exported)) await canvasFor(bytes);
      evidence.queue = { balanced,estimates,files:Object.keys(exported) };
    } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
    await hit('leave without replacement',ctl('取消'));
    await hit('discard queued adjustments',ctl('放弃并退出'));
    assert.equal(sha(readFileSync(copyPath)),sourceHash);
    assert.equal(await revision(),duplicateRevision);
    evidence.exports = { source: Object.keys(preserved), converted: convertedEvidence, revision: before, planned, qualities, flatten };
    passed('PPTX-U-S34 S42 S43 S49 S50 S51 S52');
    writeFileSync(join(output, 'raster-samples.json'), JSON.stringify(evidence, null, 2) + '\n');
    passed('PPTX-E252', 'PPTX-E253', 'PPTX-E254', 'PPTX-E255');
  }
}

export async function checkPptxPictureExportDesktop(ctx) {
  return checkPptxPictureBatchDesktop({ ...ctx, pictureExportOnly: true });
}

export async function checkPptxPictureLayoutDesktop(ctx) {
  const { tree, openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    project, savedChecklistSamples, passed, activeDocument, host } = ctx;
  const { pathToFileURL } = await import('node:url');
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path = join(project, fixture);
  const authored = createPptxDocumentSession(path, readFileSync(path));
  try {
    for (let i = 1; i <= 2; i++) {
      authored.apply({ kind:'presentation.duplicateShapes', slideId:'256', shapeIds:['4','5','6'], dx:0, dy:i*1250000 });
    }
    writeFileSync(path, authored.serialize());
  } finally { authored.close() }
  const initial = readFileSync(path);
  const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const button = '.document-ribbon button[aria-label="多图排版"]:not(:disabled)';
  const dialog = 'dialog[aria-label="多图排版"][open]';
  await resize(1640, 1020);
  await openOffice(fixture, paper);
  await hit('edit layout pictures', '.document-mode[aria-label="编辑"]');
  const pictures = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view:'workbench' })).content.presentation.slides[0].elements.filter(item => item.type === 'image');
  const revision = async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).revision;
  const before = await pictures(), base = await revision();
  const ids = before.map(item => item.id);
  assert.equal(ids.length, 9);
  const open = async (n, stitch=false) => {
    const target = id => paper + ' [data-slide-shape="' + id + '"]';
    await hit('pick the first picture', target(ids[0]));
    for (const id of ids.slice(1,n)) {
      await evaluate(ui(target(id)) + '.dispatchEvent(new MouseEvent("click", {bubbles:true, shiftKey:true}))');
    }
    await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(paper + ' [data-slide-shape].office-active-object')
      + ').length === ' + n), 'select ' + n + ' independent picture objects');
    await hit('show picture tools', '[role=tab][aria-label="图片工具"]');
    const active = stitch ? 'dialog[aria-label="拼接所选图片"][open]' : dialog;
    await hit('open the layout preview', stitch ? '.document-ribbon button[aria-label="拼接所选图片"]:not(:disabled)' : button);
    await until(() => evaluate('Boolean(' + ui(active) + ')'), 'show picture layout dialog');
    const count = await evaluate(ui(active + ' select') + '.value');
    assert.equal(Number(count), n);
  };
  const set = (label,value) => evaluate(`(() => {
    const item = ${ui(dialog + ' [aria-label="' + label + '"]')};
    if (item.type === 'checkbox') item.checked = ${JSON.stringify(value)};
    else item.value = ${JSON.stringify(String(value))};
    item.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  const preview = async () => sha(Buffer.from((await evaluate(ui(dialog + ' canvas') + '.toDataURL()')).split(',')[1], 'base64'));
  const evidence = [];
  for (let n = 2; n <= 9; n++) {
    await open(n);
    const sizes = await evaluate(ui(dialog + ' [aria-label="排列方式"]') + '.options.length');
    assert.equal(sizes, n);
    await set('排列方式', 1);
    const vertical = await preview();
    await set('排列方式', n);
    const horizontal = await preview();
    assert.notEqual(vertical, horizontal);
    if (n > 2) {
      await set('使用前几张图片', 2);
      assert.equal(await evaluate(ui(dialog + ' [aria-label="排列方式"]') + '.options.length'), 2);
      assert.equal(await preview(), evidence[0].horizontal);
    }
    evidence.push({ n, horizontal, vertical });
    await hit('cancel layout', dialog + ' button[aria-label="取消"]');
    await until(() => evaluate('!' + ui(dialog)), 'close the layout preview');
    assert.equal(await revision(), base);
    assert.deepEqual(await pictures(), before);
  }
  const history = async (label, expected) => {
    const selector = '.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)';
    await hit(label, selector);
    await until(async () => JSON.stringify(await pictures())===JSON.stringify(expected),label+' retains all native attributes');
  };
  const layoutCases=[];
  const { width:pageWidth,height:pageHeight }=(await host.runtime.dispatch('document.preview',
    {id:await activeDocument(),view:'workbench'})).content.presentation.slideSize;
  for(const n of [4,5,6,7,8]) {
    await open(n);
    await set('排列方式',2);
    await set('反转顺序',true);
    const expectedPreview=await preview();
    if (n===7) {
      await hit('leave the new seven-picture selection', dialog + ' button[aria-label="取消"]');
      await open(n);
      await set('排列方式',2);
      await set('反转顺序',true);
      assert.equal(await preview(),expectedPreview);
    }
    const rev=await revision();
    await hit('arrange '+n+' pictures',dialog+' button[aria-label="应用排版"]');
    await until(async () => await revision()===rev+1, 'apply layout once');
    const current=await pictures();
    assert.deepEqual(current.slice(n),before.slice(n));
    for(let i=0;i<n;i++) {
      const b=current[i].bounds;
      assert.ok(b.x>=0 && b.y>=0 && b.x+b.width<=pageWidth && b.y+b.height<=pageHeight);
      for(const key of ['id','rotation','flipHorizontal','flipVertical','resourceId']) assert.equal(current[i][key],before[i][key]);
      if(i>=2) assert.ok(b.y+b.height < current[i-2].bounds.y);
      if((n-i)%2===0) assert.ok(b.x > current[i+1].bounds.x + current[i+1].bounds.width);
    }
    await history('撤销',before);
    await history('重做',current);
    await history('撤销',before);
    layoutCases.push({n,expectedPreview,objects:current.map(o=>({id:o.id,resource:o.resourceId,bounds:o.bounds}))});
  }
  const eight='dialog[aria-label="拼接所选图片"][open]';
  await open(8,true);
  await hit('leave the eight-picture stitch dialog',eight+' button[aria-label="取消"]');
  assert.deepEqual(await pictures(),before);
  await open(8,true);
  await hit('stitch eight pictures',eight+' button[aria-label="插入拼接图片"]');
  const combined=await until(async () => { const list=await pictures();return list.length===10 && list },'eight inputs produce one additional image');
  assert.deepEqual(combined.slice(0,9),before);
  await history('撤销',before);
  await history('重做',combined);
  await history('撤销',before);
  const layoutRevision=await revision();
  await open(9);
  await set('使用前几张图片', 6);
  await set('排列方式', 3);
  await set('反转顺序', true);
  await set('间距（页面短边 %）', 3);
  await shot('pptx-layout-six-pictures');
  await hit('apply reversed layout', dialog + ' button[aria-label="应用排版"]');
  await until(async () => await revision() === layoutRevision + 1, 'one transaction for six transformed pictures');
  const arranged = await pictures();
  const rects = arranged.map(item => item.bounds);
  const bounds = list => list.map(item => item.bounds);
  assert.deepEqual(arranged.slice(6), before.slice(6));
  for (let i = 0; i < 6; i++) {
    const rect = rects[i], old = before[i].bounds;
    assert.equal(arranged[i].resourceId, before[i].resourceId);
    assert.ok(Math.abs(rect.width/rect.height - old.width/old.height) < 1e-5);
    if (i%3 !== 2) assert.ok(rect.x > rects[i+1].x + rects[i+1].width);
    if (i < 3) assert.ok(rect.y > rects[i+3].y + rects[i+3].height);
  }
  for (const [action, expected] of [['撤销', before], ['重做', arranged]]) {
    await hit(action, '.office-quick-actions button[aria-label="' + action + '"]:not(:disabled)');
    await until(async () => JSON.stringify(bounds(await pictures())) === JSON.stringify(bounds(expected)), action + ' picture positions');
  }
  await saveDocument();
  const saved = readFileSync(path);
  const original = unzipSync(initial), changed = unzipSync(saved);
  for (const part of Object.keys(original).filter(key => key.includes('/media/') || key.endsWith('.rels'))) {
    assert.deepEqual(changed[part], original[part]);
  }
  await reopenSavedOffice(fixture, paper);
  assert.deepEqual(bounds(await pictures()), rects);
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples, 'layout.json'), JSON.stringify({ initial:sha(initial), saved:sha(saved), evidence, layoutCases, stitchedEight:combined.at(-1).resourceId,
      ids, before:bounds(before), after:rects, resources:before.map(item => item.resourceId) }, null, 2) + '\n');
  }
  passed('PPTX-U-O23 layout preview 2–9 pictures, reversal, shared media, undo redo and cold reopen');
}
export async function checkPptxPictureOptionsDesktop(ctx) {
  return checkPptxPictureBatchDesktop({ ...ctx, pictureOptionsOnly: true });
}

async function pictureOptions(ctx) {
  const { openEdit, batchAction, slidePictures, revision, choose, output, painted, paper, passed, project,
    evaluate, hit, ui, until, call, saveDocument, reopenSavedOffice, shot } = ctx;
  await openEdit(duplicateName);
  const before = await revision();
  const start = await slidePictures();
  const panel = 'dialog.pptx-picture-adjustment[open]';
  const ctl = name => panel+' [aria-label='+JSON.stringify(name)+']';
  const apply = ctl('应用到所选图片')+':not(:disabled)';
  const value = label=>evaluate(ui(ctl(label))+'.value');
  const update = fields=>evaluate(`(() => {
    for (const [name,val] of Object.entries(${JSON.stringify(fields)})) {
      const input = ${ui(panel)}.querySelector('[aria-label='+JSON.stringify(name)+']');
      if(input.type==='checkbox')input.checked=val;
      else input.value=val;
      input.dispatchEvent(new Event('input',{bubbles:true}));
    }
  })()`);
  const close = async () => {
    await hit('close options',panel+' header button');
    await until(()=>evaluate('!'+ui(panel)),'options closed');
  };
  const preview = async fields => {
    await update(fields);
    await until(()=>evaluate('Boolean('+ui(apply)+')'),'preview '+JSON.stringify(fields));
    const bytes = Buffer.from((await evaluate(ui(panel+' img')+'.src')).split(',')[1],'base64');
    return { bytes, raster: await canvasFor(bytes) };
  };
  const attach = async () => {
    const { root } = await call('DOM.getDocument');
    const { nodeId } = await call('DOM.querySelector',{ nodeId: root.nodeId, selector:panel+' input[type=file]' });
    await call('DOM.setFileInputFiles', { nodeId, files:[join(project,'pptx-34-watermark.png')] });
  };
  const size = async fields => {
    const { raster } = await preview(fields);
    return [raster.canvas.width,raster.canvas.height];
  };
  const receipt = { dimensions:[], positions:[], output:[] };
  await batchAction('修改图片尺寸');
  assert.equal(await value('缩放比例 (%)'),'100');
  assert.deepEqual(await size({}),[360,220]);
  assert.deepEqual(await size({'缩放比例 (%)':50}),[180,110]);
  assert.deepEqual(await size({'预览图片':1}),[160,118]);
  const absolute = { '尺寸模式':1,'单位':3, '宽度':2,'高度':1,'等比适应指定范围':false };
  assert.deepEqual(await size(absolute),[192,96]);
  for(const [unit,w] of [[2,50.8],[1,5.08],[0,192]]) {
    const converted = await size({'单位':unit});
    assert.deepEqual(converted,[192,96]);
    assert.equal(Number(await value('宽度')),w);
    receipt.dimensions.push({unit,w,converted});
  }
  for(const width of [0,4097]) {
    await update({'宽度':width});
    await until(()=>evaluate(ui(panel+' [role=status]')+'.textContent.includes("1 至 4096")'),'reject size '+width);
    assert.equal(await evaluate('Boolean('+ui(apply)+')'),false);
  }
  assert.deepEqual(await size({'宽度':4096,'高度':1}),[4096,1]);
  await close();
  const bounds = (ctx,mask) => {
    const {width,height}=ctx.canvas;
    const {data}=ctx.getImageData(0,0,width,height);
    let l=width,t=height,r=0,b=0,count=0;
    for(let y=0;y<height;y++)for(let x=0;x<width;x++) {
      const i=(y*width+x)*4;
      if(!mask(data[i],data[i+1],data[i+2],data[i+3]))continue;
      l=Math.min(x,l);t=Math.min(y,t);r=Math.max(x,r);b=Math.max(y,b);count++;
    }
    assert.ok(count>0,'ink is visible');
    return {left:l,top:t,width:r-l+1,height:b-t+1,count};
  };
  const ink = result=>bounds(result.raster,(r,g,b,a)=>r>148 && g<90 && b>123 && a>90);
  await batchAction('文字和图片水印');
  await update({'水印类型':1,'角度 (°)':0,'不透明度 (%)':100,'字号或图高（短边 %）':10});
  await attach();
  for(let position=0;position<9;position++){
    const box = ink(await preview({'位置':position}));
    assert.ok(Math.abs(box.left-169*(position%3))<=1 && Math.abs(box.top-99*Math.floor(position/3))<=1,JSON.stringify(box));
    assert.equal(box.width,22);
    receipt.positions.push(box);
  }
  const custom = await preview({'位置':9,'水平位置 (%)':25,'垂直位置 (%)':75,'角度 (°)':45});
  receipt.custom=ink(custom);
  assert.ok(receipt.custom.width>=29 && Math.abs(receipt.custom.left-82)<=1 && Math.abs(receipt.custom.top-142)<=1);
  const partial = await preview({'位置':0,'角度 (°)':0,'不透明度 (%)':50});
  receipt.halfAlpha = rgba(partial.raster,11,11);
  assert.ok(Math.abs(receipt.halfAlpha[3]-128)<=1);
  const dense = ink(await preview({'平铺':true,'不透明度 (%)':100,'间距（短边 %）':5}));
  const sparse = ink(await preview({'间距（短边 %）':35}));
  assert.ok(dense.count > sparse.count*2);
  receipt.tiles = {dense,sparse};
  const second = ink(await preview({'预览图片':1,'平铺':false,'字号或图高（短边 %）':20}));
  assert.equal(second.width,47);
  receipt.second=second;
  await close();
  assert.equal(await revision(),before);
  assert.deepEqual(await slidePictures(),start);
await choose(['4']);
  const commit = async (name, expected) => {
    const old = await slidePictures();
    const previous = await revision();
    await hit('commit '+name,apply);
    const next = await until(async()=>{
      const items = await slidePictures();
      return items[0].resourceId!==old[0].resourceId && items;
    }, 'selected picture replacement '+name);
    assert.deepEqual(next.slice(1),start.slice(1));
    assert.equal(await revision(),previous+1);
    const history = async (label,id) => {
      await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
      await until(async()=>(await slidePictures())[0]?.resourceId===id,label+' '+name);
    };
    await history('撤销',old[0].resourceId);
    await history('重做',next[0].resourceId);
    await saveDocument();
    const source = readFileSync(join(project,duplicateName));
    const saved = unzipSync(source);
    const bytes = saved[next[0].resourceId];
    assert.deepEqual(asBuffer(bytes),expected.bytes);
    await reopenSavedOffice(duplicateName,paper);
    assert.deepEqual((await slidePictures()).slice(1),start.slice(1));
    await painted('4',bytes);
    receipt.output.push({name,hash:sha(bytes),length:bytes.length,revision:previous+1});
    writeFileSync(join(output,'pptx-34-options-'+name+'.pptx'),source);
    await hit('edit reopened file','.document-mode[aria-label="编辑"]');
    await choose(['4']);
  };
  const red = result=>bounds(result.raster,(r,g,b,a)=>r>225 && g<45 && b<55 && a>100);
  await batchAction('给图片加文字');
  const lettering = {'文字内容':'Wip 8','字体':'Arial','字色':'#fc0913','位置':8,'字号或图高（短边 %）':10};
  const small = await preview(lettering);
  const large = await preview({'字号或图高（短边 %）':20});
  const mono = await preview({'字体':'Courier New'});
  receipt.type = [small,large,mono].map(red);
  assert.ok(red(small).width*1.8<red(large).width && red(small).left>220 && red(small).top>190);
  assert.notEqual(sha(large.bytes),sha(mono.bytes));
  await shot('pptx-options-single-lettering');
  await commit('S58',mono);
  await batchAction('按尺寸裁剪图片');
  const square = await preview({'裁剪宽度':200,'裁剪高度':200,'圆角半径（px）':20});
  await commit('S44crop',square);
  await batchAction('按尺寸裁剪图片');
  const repeated = await preview({'裁剪宽度':140,'裁剪高度':100,'圆角半径（px）':12});
  assert.equal(rgba(repeated.raster,0,0)[3],0);
  assert.deepEqual([repeated.raster.canvas.width,repeated.raster.canvas.height],[140,100]);
  await commit('S44repeat',repeated);
  for (const angle of [4,-4]) {
    await batchAction('自动矫正');
    const rotated = await preview({'逐张自动判断':false,'手动角度 (°)':angle});
    for (const [x,y] of [[0,0],[139,0],[139,99],[0,99]]) assert.equal(rgba(rotated.raster,x,y)[3],0);
    await commit('S44turn'+angle,rotated);
  }
  await batchAction('移除或替换背景');
  const white = await preview({'背景填充':1,'背景颜色':'#ffffff'});
  assert.deepEqual(rgba(white.raster,0,0),[255,255,255,255]);
  await close();
  await batchAction('移除或替换背景');
  const whiteWrite = await preview({'背景填充':1,'背景颜色':'#ffffff'});
  assert.deepEqual(whiteWrite.bytes,white.bytes);
  await commit('S46white',whiteWrite);
  await batchAction('移除或替换背景');
  const clear = await preview({'背景填充':0});
  assert.equal(rgba(clear.raster,0,0)[3],0);
  await commit('S46clear',clear);
  await batchAction('移除或替换背景');
  const selectedColor = await preview({'背景填充':1,'背景颜色':'#d02a34'});
  assert.deepEqual(rgba(selectedColor.raster,0,0),[208,42,52,255]);
  await commit('S46color',selectedColor);
  await batchAction('移除或替换背景');
  await update({'背景填充':2});
  await attach();
  const replaced = await preview({});
  assert.deepEqual(rgba(replaced.raster,0,0),[193,37,169,255]);
  await commit('S46image',replaced);
  writeFileSync(join(output,'picture-options.json'),JSON.stringify(receipt,null,2)+'\n');
  passed('PPTX-U-S41 S44 S46 S47 S58 S59 picture options');
}

export async function checkPptxPictureDeckDesktop(ctx) {
  return checkPptxPictureBatchDesktop({ ...ctx,pictureDeckOnly:true });
}

async function pictureDeck(ctx) {
  const { openEdit, batchAction, revision, choose, output, paper, passed, project, host, activeDocument, valueOf,
    evaluate, hit, ui, until, call, saveDocument, reopenSavedOffice, shot } = ctx;
  const input = (panel,name) => panel+' [aria-label='+JSON.stringify(name)+']';
  const press = (panel,name) => hit(name,input(panel,name)+':not(:disabled)');
  const wait = (selector,msg) => until(()=>evaluate('Boolean('+ui(selector)+')'),msg);
  const gone = selector => until(()=>evaluate('!'+ui(selector)),'dismiss '+selector);
  const update = (panel,fields) => evaluate(`(() => {
    for (const [name,val] of Object.entries(${JSON.stringify(fields)})) {
      const item = ${ui(panel)}.querySelector('[aria-label='+JSON.stringify(name)+']');
      item.value = val;
      item.dispatchEvent(new Event('input',{bubbles:true}));
    }
  })()`);
  const path = join(project,duplicateName);
  const original = readFileSync(path);
  const entries = unzipSync(original);
  const deck = async () => (await host.runtime.dispatch('document.preview',{
    id:await activeDocument(),view:'workbench',
  })).content.presentation.slides.flatMap(slide=>slide.elements.filter(shape=>shape.type==='image')
    .map(shape=>({slideId:slide.id,id:shape.id,resourceId:shape.resourceId})));
  const evidence = { original:sha(original),adjustments:[],overwrites:[] };
  await openEdit(duplicateName);
  const before = await revision();
  const initial = await deck();
  evidence.initial=initial;
  assert.deepEqual(initial.map(p=>p.id),['4','5','6','4']);
  assert.equal(initial[3].resourceId,initial[0].resourceId);
  const form = '.pptx-picture-export';
  const picker = 'dialog.path-picker[open]';
  const replace = 'dialog.pptx-replace-target[open]';
  const nameInput = picker+' .path-picker-details input[type=text]';
  const save = async name => {
    await wait(nameInput,'choose target filename');
    await valueOf(nameInput,name);
    await hit('save local file',picker+' .path-picker-accept:not(:disabled)');
  };
  const planned = () => evaluate('Array.from(document.querySelectorAll(".pptx-export-names > div > span"),node=>node.textContent)');
  const exportMode = async () => {
    await batchAction('导出并转换格式');
    await wait(form,'export batch options');
    assert.equal(await evaluate(ui(input(form,'输出格式'))+'.value'),'image/png');
    const formats=await evaluate('Array.from('+ui(input(form,'输出格式'))+'.options,o=>o.value)');
    assert.deepEqual(formats,['source','image/png','image/jpeg','image/webp']);
    evidence.formats=formats;
    assert.equal(await evaluate(ui(input(form,'处理范围'))+'.value'),'selected');
  };
  const local = () => hit('save locally',form+' .actions button[type=submit].flat-button');
  await choose(['4']);await exportMode();
  assert.deepEqual(await planned(),['Sample.png']);
  await local();
  const single='Selected.png';
  await save(single);await gone(picker);
  assert.deepEqual(rgba(await canvasFor(readFileSync(join(project,single))),0,0),[0,0,0,0]);
  await choose();
  for(const format of ['source','png','jpeg']) {
    await exportMode();
    assert.equal((await planned()).length,2);
    await update(form,{'处理范围':'slide'});
    assert.equal((await planned()).length,3);
    await update(form,{'处理范围':'deck','输出格式':format==='source'?'source':'image/'+format});
    const preview=await planned();
    assert.equal(preview.length,4);
    assert.equal(new Set(preview.map(item=>item.toLowerCase())).size,4);
    await shot('pptx-pictureDeck-export-'+format);
    const name='Pictures-'+format+'.zip';
    const file=join(project,name);
    writeFileSync(file,zipSync({'existing.txt':Buffer.from('keep '+format)}));
    const existing=sha(readFileSync(file));
    await local();await save(name);
    await wait(replace,'existing picture archive confirmation');
    assert.equal(sha(readFileSync(file)),existing);
    await press(replace,'取消');await gone(replace);
    assert.equal(sha(readFileSync(file)),existing);
    await save(name);await wait(replace,'second confirmation');
    await shot('pptx-pictureDeck-confirm-'+format);
    await press(replace,'替换');await gone(picker);
    const bytes=readFileSync(file), outputs=unzipSync(bytes);
    assert.notEqual(sha(bytes),existing);
    assert.deepEqual(Object.keys(outputs),preview);
    const corners=[];
    for(const [i,image] of Object.values(outputs).entries()) {
      if(format==='source')assert.deepEqual(image,entries[initial[i].resourceId]);
      else {
        assert.equal(Buffer.from(image).toString('hex',0,2),format==='png'?'8950':'ffd8');
        const corner=rgba(await canvasFor(image),0,0);
        if(i!==1) assert.deepEqual(corner,format==='png'?[0,0,0,0]:[255,255,255,255]);
        corners.push(corner);
      }
    }
    assert.deepEqual(await deck(),initial);
    assert.equal(await revision(),before);
    copyFileSync(file,join(output,name));
    evidence.overwrites.push({format,existing,final:sha(bytes),preview,corners});
  }
  const compression='dialog.slide-compress[open]';
  await batchAction('压缩体积');
  await wait(compression,'compression queue');
  await press(compression,'全部');
  const ready=await until(()=>evaluate(`(() => {
    const rows=[...document.querySelectorAll('.slide-compress-row:has(input:checked)')];
    return rows.length===4 && rows.every(row=>row.dataset.outputBytes)
      && rows.map(row=>[row.dataset.picture,Number(row.dataset.outputBytes)]);
  })()`),'queue every page');
  evidence.queue=ready;
  assert.deepEqual(ready.map(i=>i[0]),initial.map(p=>p.slideId+':'+p.id));
  await shot('pptx-pictureDeck-compression');
  const download=async (panel,label,name)=>{
    const folder=join(output,'downloads',label);
    mkdirSync(folder,{recursive:true});
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
    try {
      await press(panel,'导出副本');
      const dest=join(folder,name);
      return unzipSync(await until(()=>{
        if(!existsSync(dest)) return;
        const bytes=readFileSync(dest);
        return bytes.length>22 && bytes.subarray(-22).includes(Buffer.from([80,75,5,6])) && bytes;
      },'export all four pictures '+label));
    } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  };
  const compressed=await download(compression,'compression','compressed-pictures.zip');
  assert.deepEqual(Object.values(compressed).map(bytes=>bytes.length),ready.map(pair=>pair[1]));
  await press(compression,'取消');
  await press(compression,'放弃并退出');
  await gone(compression);
  const panel='dialog.pptx-picture-adjustment[open]';
  const apply=input(panel,'应用到所选图片')+':not(:disabled)';
  let copies;
  for(const [label,options] of [
    ['按尺寸裁剪图片',{'裁剪宽度':'128','裁剪高度':'96'}],
    ['给图片加文字',{'文字内容':'Audit 21','字色':'#e30032'}],
    ['文字和图片水印',{'文字内容':'QA','字色':'#1166aa','不透明度 (%)':'100'}],
    ['修改图片尺寸',{'缩放比例 (%)':'50'}],
  ]) {
    await batchAction(label);await wait(panel,label);
    await update(panel,{'处理范围':'deck',...options});
    const preview=input(panel,'预览图片');
    assert.equal(await evaluate(ui(preview)+'.options.length'),4);
    await update(panel,{'预览图片':'3'});
    await wait(apply,'second page preview for '+label);
    assert.match(await evaluate(ui(preview)+'.selectedOptions[0].text'),/第 2 页/u);
    const last=await evaluate(ui(panel+' img')+'.src');
    await shot('pptx-pictureDeck-'+label);
    copies=Object.values(await download(panel,label,'slide-pictures.zip'));
    assert.equal(copies.length,4);
    assert.deepEqual(Buffer.from(copies[3]),Buffer.from(last.split(',')[1],'base64'));
    assert.deepEqual(copies[0],copies[3]);
    const raster=await canvasFor(copies[0]);
    const size=[raster.canvas.width,raster.canvas.height];
    if(label==='修改图片尺寸')assert.deepEqual(size,[180,110]);
    else if(label==='按尺寸裁剪图片')assert.deepEqual(size,[128,96]);
    else {
      const pixels=raster.getImageData(0,0,...size).data;
      const expected=label==='给图片加文字'?[227,0,50,255]:[17,102,170,255];
      assert(pixels.some((c,i)=>i%4===0 && expected.every((v,k)=>pixels[i+k]===v)));
    }
    evidence.adjustments.push({label,size,hashes:copies.map(sha)});
    assert.equal(await revision(),before);
    assert.equal(sha(readFileSync(path)),sha(original));
    if(label!=='修改图片尺寸') {
      await hit('cancel only '+label,panel+' header button');await gone(panel);
    }
  }
  await hit('apply to all slides',apply);await gone(panel);
  const changed=await until(async()=>{
    const current=await deck();
    return current.length===4&&current.every((shape,i)=>shape.resourceId!==initial[i].resourceId)&&current;
  },'all four positions updated');
  assert.equal(await revision(),before+1);
  for(const [label,expected] of [['撤销',initial],['重做',changed]]) {
    await press('.office-quick-actions',label);
    await until(async()=>JSON.stringify(await deck())===JSON.stringify(expected),'one action to '+label);
  }
  await saveDocument();
  const saved=unzipSync(readFileSync(path));
  for(const [i,item] of changed.entries())assert.deepEqual(saved[item.resourceId],copies[i]);
  await reopenSavedOffice(duplicateName,paper);
  assert.deepEqual(await deck(),changed);
  evidence.reopened=changed;
  evidence.saved=sha(readFileSync(path));
  if(output!==project)copyFileSync(path,join(output,duplicateName));
  writeFileSync(join(output,'picture-deck.json'),JSON.stringify(evidence,null,2)+'\n');
  passed('U-S06 U-S50 whole-presentation pictures, original and converted assets, overwrite, undo/redo and reopen');
}
