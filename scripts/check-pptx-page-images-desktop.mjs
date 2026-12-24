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
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const base = 'pptx-14-sections-outline-and-notes';
const file = base + '.pptx';
export const pageImageFixtures = [file];
const hash = data => createHash('sha256').update(data).digest('hex');
const pixels = async bytes => {
  const image = await loadImage(Buffer.from(bytes));
  const canvas = createCanvas(image.width, image.height).getContext('2d');
  canvas.drawImage(image,0,0);
  return canvas;
};

export async function checkPptxPageImageEdgesDesktop(ctx) {
  const { createPptxDocumentSession } = await import(pathToFileURL(join(ctx.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path = join(ctx.project,file);
  const doc = createPptxDocumentSession(file,readFileSync(path));
  const target = {slideId:'256',shapeId:'3'};
  try {
    doc.apply({kind:'document.batch',commands:[
      {kind:'presentation.setShapeTransform',...target,bounds:{x:1180*9525,y:150*9525,width:190*9525,height:45*9525}},
      {kind:'presentation.setShapeStyle',...target,fill:{color:'#0080FF',transparency:50}},
      {kind:'presentation.setShapeEffect',...target,effect:'outerShdw',
        settings:{radius:6,color:'#AE1212',opacity:90,direction:90,distance:22}},
    ]});
    writeFileSync(path,doc.serialize());
  } finally { doc.close() }
  await checkPptxPageImagesDesktop(ctx,true);
}

export async function checkPptxPageImagesDesktop(ctx, edges = false) {
  const { openOffice, activeDocument, ui, evaluate, call, resize, host, until, hit, project, passed, savedChecklistSamples, shot } = ctx;
  const source = readFileSync(join(project, file));
  const folder = savedChecklistSamples || project;
  await resize(1550, 1000);
  await openOffice(file, '.slide-surface[data-document-page="1"]');
  await hit('enter presentation editing', '.document-mode[aria-label="编辑"]');
  const revision = async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).revision;
  const before = await revision();
  const dialog = 'dialog[aria-label="导出幻灯片图片"][open]';
  const save = dialog + ' button[aria-label="导出图片"]:not(:disabled)';
  const set = async fields => {
    await evaluate(`(() => {
      const panel = ${ui(dialog)};
      for (const [label,value] of Object.entries(${JSON.stringify(fields)})) {
        const target = panel.querySelector('[aria-label=' + JSON.stringify(label) + ']');
        if (target.type === 'checkbox') target.checked = value;
        else target.value = value;
        target.dispatchEvent(new Event('input', { bubbles: true }));
      }
    })()`);
  };
  async function open() {
    await hit('open file menu', '.document-ribbon:not([hidden]) .office-file-menu');
    await hit('export slide images', '[role="menuitem"][aria-label="导出幻灯片图片"]');
    await until(() => evaluate('Boolean(' + ui(dialog) + ')'), 'show the preview dialog');
  }
  async function download(test, fields, suffix) {
    const directory = join(folder, test);
    mkdirSync(directory, { recursive: true });
    await open();
    await set(fields);
    await until(() => evaluate('Boolean(' + ui(save) + ')'), 'render page images for ' + test);
    const preview = await evaluate(`[...${ui(dialog)}.querySelectorAll('img')].map(img => img.alt)`);
    assert.ok(preview.length);
    if (test === 'strip') {
      assert.ok(await evaluate(`(() => {
        const node = ${ui(dialog + ' .pptx-page-image-preview')};
        node.scrollTop = node.scrollHeight;
        return node.scrollTop > 0;
      })()`));
      await shot('pptx-scrolled-strip');
    }
    await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: directory });
    try {
      const path = join(directory, base + suffix);
      await hit('write actual page images', save);
      const bytes = await until(() => existsSync(path) && readFileSync(path), 'download ' + suffix);
      await until(() => evaluate('!' + ui(dialog)), 'dismiss export');
      assert.equal(await revision(), before);
      assert.deepEqual(source, readFileSync(join(project, file)));
      return bytes;
    } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  }
  if (edges) {
    const pages = unzipSync(await download('edges',{'导出方式':'1','页码':'1,2','透明页底':true,'渲染倍率':'1'},'-pages.zip'));
    assert.deepEqual(Object.keys(pages), [base+'-001-p1.png',base+'-002-p2.png']);
    const pages2 = await Promise.all(Object.values(pages).map(pixels));
    const rgba=(image,x,y,scale=2)=>Array.from(image.getImageData(Math.floor(x*scale),Math.floor(y*scale),1,1).data);
    const [front,back] = pages2;
    const samples = { exported:[], blank:rgba(front,8,8), clipped:rgba(front,1279,157), far:rgba(back,1279,157),
      outside:rgba(front,1160,155), shadow:rgba(front,1240,211) };
    for (const image of pages2) assert.deepEqual([image.canvas.width,image.canvas.height],[2560,1440]);
    assert.equal(samples.blank[3],0,JSON.stringify(samples));
    assert.ok(Math.abs(samples.clipped[3]-128)<8 && samples.clipped[2]>240, JSON.stringify(samples));
    assert.equal(samples.far[3],0);
    assert.equal(samples.outside[3],0);
    assert.ok(samples.shadow[3]>50 && samples.shadow[0] > samples.shadow[1]*2,JSON.stringify(samples));
    const letters = (image,n) => {
      const data=image.getImageData(40*n,40*n,1000*n,100*n).data;
      let ink=0, partial=0;
      for(let i=3;i<data.length;i+=4) {
        if (data[i]>230) ink++;
        if (data[i]>0 && data[i]<255) partial++;
      }
      return {ink,partial};
    };
    for(const [i,n] of [1,2,3,6].entries()) {
      const picture = n===2 ? front : await pixels(await download('scale-'+n,{'透明页底':true,'渲染倍率':String(i)},'-001-p1.png'));
      const size = [picture.canvas.width,picture.canvas.height];
      assert.deepEqual(size,[1280*n,720*n]);
      const text=letters(picture,n);
      assert.ok(text.ink>50*n*n && text.partial>50*n,JSON.stringify({n,text}));
      if(i) {
        const first=samples.exported[0].text;
        assert.ok(text.partial<first.partial*n*n*.91,JSON.stringify({n,text,first}));
        assert.ok(Math.abs(text.ink/(first.ink*n*n)-1)<.28,JSON.stringify({n,text,first}));
      }
      samples.exported.push({scale:n,size,text});
    }
    const opaque=await pixels(await download('opaque',{},'-001-p1.png'));
    const jpeg=await pixels(await download('opaque-jpg',{'透明页底':true,'格式':'1'},'-001-p1.jpg'));
    for(const raster of [opaque,jpeg]) {
      assert.equal(rgba(raster,8,8,1)[3],255);
      assert.equal(rgba(raster,1279,157,1)[3],255);
    }
    writeFileSync(join(folder,'page-edges.json'),JSON.stringify({source:hash(source),revision:before,...samples},null,2)+'\n');
    passed('PPTX 1x/2x/3x/6x glyphs, two pages, clipped translucent fill, shadow and opaque JPEG');
    return;
  }
  await open();
  for (const range of ['', '0', '6', '1,', '-3']) {
    await set({ '导出方式': '1', '页码': range });
    await until(() => evaluate(ui(dialog + ' [role="status"]') + '.textContent.includes("请输入有效页码")'), 'reject ' + range);
    assert.equal(await evaluate('Boolean(' + ui(save) + ')'), false);
  }
  await hit('cancel pending previews', dialog + ' button[aria-label="取消"]');
  assert.equal(await revision(), before);
  const one = await download('single', {}, '-001-p1.png');
  const pages = unzipSync(await download('pages', { '导出方式': '1', '页码': '3, 1, 4-3, 2' }, '-pages.zip'));
  const order = [3,1,4,2];
  assert.deepEqual(Object.keys(pages), order.map((n,i) => base + '-00' + (i+1) + '-p' + n + '.png'));
  assert.equal(hash(one), hash(Object.values(pages)[1]));
  const images = await Promise.all(Object.values(pages).map(pixels));
  assert.equal(new Set(Object.values(pages).map(hash)).size, 4);
  const { width, height } = images[0].canvas;
  const strip = await pixels(await download('strip', {
    '导出方式': '2', '页码': '3,1,4,2', '边距 (px)': '18', '页间距 (px)': '23', '画布底色': '#37a0cb',
  }, '-strip.png'));
  assert.deepEqual([strip.canvas.width, strip.canvas.height], [width+36, height*4+36+69]);
  assert.deepEqual([...strip.getImageData(0,0,1,1).data], [55,160,203,255]);
  assert.deepEqual([...strip.getImageData(30,height+20,1,1).data], [55,160,203,255]);
  for (const [i,image] of images.entries()) {
    const cropped = strip.getImageData(18,18 + i*(height+23),width,height);
    assert.equal(hash(cropped.data), hash(image.getImageData(0,0,width,height).data));
  }
  const mark = await pixels(await download('mark', {
    '水印（可留空）': 'LOCAL DRAFT', '水印位置': '1', '水印颜色': '#e91313', '不透明度 (%)': '80',
  }, '-001-p1.png'));
  const sourcePixels = images[1].getImageData(0,0,width,height).data;
  const marked = mark.getImageData(0,0,width,height).data;
  let diff = 0;
  for (let i = 0; i < sourcePixels.length; i+=4) {
    if (sourcePixels[i] === marked[i] && sourcePixels[i+1] === marked[i+1] && sourcePixels[i+2] === marked[i+2]) continue;
    diff++;
    assert.ok(Math.abs(Math.floor(i/4/width) - height/2) < height*.06);
  }
  assert.ok(diff > 100);
  const marks = [];
  for(const [position,opacity] of [[0,100],[2,100],[2,25]]) {
    const layer=await pixels(await download('mark-'+position+'-'+opacity, {
      '水印（可留空）':'LOCAL DRAFT', '水印位置':String(position), '水印颜色':'#e91313','不透明度 (%)':String(opacity),
    },'-001-p1.png'));
    const after=layer.getImageData(0,0,width,height).data;
    let minX=width,minY=height,maxX=0,maxY=0,delta=0,count=0,red=0;
    for(let i=0;i<after.length;i+=4) {
      const distance=Math.abs(after[i]-sourcePixels[i])+Math.abs(after[i+1]-sourcePixels[i+1])+Math.abs(after[i+2]-sourcePixels[i+2]);
      if (!distance) continue;
      const x=i/4%width,y=Math.floor(i/4/width);
      minX=Math.min(minX,x);maxX=Math.max(maxX,x);minY=Math.min(minY,y);maxY=Math.max(maxY,y);
      count++;delta+=distance;
      if(after[i]===233 && after[i+1]===19 && after[i+2]===19)red++;
    }
    assert.ok(count>100);
    assert.ok(position===2 ? maxX<width*.33 && maxY<height*.16 : minX>width*.66 && minY>height*.84);
    if(opacity===100)assert.ok(red>100);
    else assert.ok(Math.abs(delta/marks[1].delta-.25)<.02);
    marks.push({position,opacity,minX,maxX,minY,maxY,count,delta,red});
  }
  const jpg = await download('jpeg', { '格式':'1', '渲染倍率':'1' }, '-001-p1.jpg');
  assert.equal(jpg.readUInt16BE(0), 0xffd8);
  const double = await pixels(jpg);
  assert.deepEqual([double.canvas.width,double.canvas.height], [width*2,height*2]);
  writeFileSync(join(folder, 'page-images.json'), JSON.stringify({
    source: hash(source), revision: before, order, width, height, strip: [strip.canvas.width, strip.canvas.height],
    watermarkPixels: diff, marks, double: [double.canvas.width,double.canvas.height], hashes: Object.values(pages).map(hash),
  }, null, 2) + '\n');
  passed('PPTX page range, ordered strip, PNG/JPEG, watermark and 2x output');
}
