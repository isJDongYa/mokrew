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
// DOCX-K-262. Compare logical content before layout, hit targets and pixels.
// Run with node scripts/run-docx-core.mjs desktop coreVisualDiff.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';

export const visualDiffFixtures = ['docx-03-repeated-table-headers.docx'];

// Chromium measures CSS positions in 1/64 pixels. Keep DOM coordinates in
// CSS pixels and compare raster data at the original scale, without resizing.
const tolerance = 1 / 64;
const channelThreshold = 12;

export function compare(expected, actual) {
  const a = expected.nodes, b = actual.nodes;
  const differs = (x, y) => Math.abs(x - y) > tolerance;
  const shifted = (x, y) => x.some((v,i) => differs(v, y[i]));
  const result = (reason, i, line, e=a[i], v=b[i]) => ({
    reason, index:i, line, id:e?.id ?? v.id, expected:e ?? null, actual:v ?? null,
    expectedRect:e?.lines?.[line]?.rect ?? e?.rect ?? null,
    actualRect:v?.lines?.[line]?.rect ?? v?.rect ?? null,
  });
  // An earlier line wrapping differently must not mask a deletion later on.
  for (let i=0; i<Math.max(a.length, b.length); i++) {
    if (a[i]?.id !== b[i]?.id || a[i]?.cell !== b[i]?.cell) return result('structure', i);
    if (a[i].text !== b[i].text) return result('text', i);
  }
  for (let i=0; i<a.length; i++) {
    if (a[i].page !== b[i].page) return result('page', i);
  }
  for (let i=0; i<a.length; i++) {
    const x=a[i].lines, y=b[i].lines;
    for (let n=0; n<Math.max(x.length,y.length); n++) {
      if (x[n]?.end !== y[n]?.end) return result('line-end', i, n);
      if (differs(x[n].baseline,y[n].baseline)) return result('baseline', i, n);
      if (shifted(x[n].rect,y[n].rect)) return result('line-bounds', i, n);
    }
    if (shifted(a[i].rect,b[i].rect)) return result('bounds', i);
  }
  for (let i=0; i<a.length; i++) {
    if (a[i].hit?.cell !== b[i].hit?.cell || a[i].hit?.id !== b[i].hit?.id)
      return result('hit', i, undefined, a[i].hit ?? a[i], b[i].hit ?? b[i]);
  }
  return null;
}

// Evaluated by CDP, without adding probes to the editable content.
export async function measure() {
  await document.fonts.ready;
  const pages=[...document.querySelectorAll('.document-body .office-page[data-document-page]')];
  const viewport=document.querySelector('.document-body').getBoundingClientRect();
  const first=pages[0].getBoundingClientRect();
  const x=Math.ceil(Math.max(first.left,viewport.left)), y=Math.ceil(Math.max(first.top,viewport.top));
  const clip={x,y,width:Math.floor(Math.min(first.right,viewport.right))-x,
    height:Math.floor(Math.min(first.bottom,viewport.bottom))-y,scale:1};
  const nodes=[];
  const mirror=document.createElement('div');
  mirror.style.cssText='position:fixed;visibility:hidden;left:0;top:0;white-space:pre;pointer-events:none';
  const marker=document.createElement('span'), glyph=document.createTextNode('x');
  marker.style.cssText='display:inline-block;width:0;height:0;vertical-align:baseline';
  mirror.append(glyph,marker);
  document.body.append(mirror);
  const metrics=new Map();
  function ascent(node) {
    const s=getComputedStyle(node.parentElement);
    const font=[s.fontStyle,s.fontWeight,s.fontSize,s.fontFamily].join(' ');
    if(!metrics.has(font)) {
      mirror.style.font=font;
      const span=new Range();
      span.selectNodeContents(glyph);
      metrics.set(font,marker.getBoundingClientRect().top-span.getBoundingClientRect().top);
    }
    return metrics.get(font);
  }
  try {
    for(const page of pages) {
      const paper=page.getBoundingClientRect();
      const rect=r=>[r.x-paper.x,r.y-paper.y,r.width,r.height];
      const paragraphs=page.querySelectorAll('p[data-paragraph]');
      for(const p of paragraphs) {
        const id=p.dataset.paragraph, cell=p.closest('td,th')?.dataset.wordCell;
        const node={id,cell,page:Number(page.dataset.documentPage),rect:rect(p.getBoundingClientRect()),text:'',lines:[]};
        const walk=document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        const range=new Range();
        for(let t=walk.nextNode();t;t=walk.nextNode()) {
          const delta=ascent(t);
          for(let i=0;i<t.length;) {
            const char=String.fromCodePoint(t.data.codePointAt(i));
            range.setStart(t,i);
            i+=char.length;
            range.setEnd(t,i);
            node.text+=char;
            const r=range.getBoundingClientRect();
            if(!r.width || !r.height)continue;
            const baseline=r.y-paper.top+delta;
            let line=node.lines.at(-1);
            if(!line || Math.abs(baseline-line.baseline)>1) {
              line={baseline,rect:rect(r)};
              node.lines.push(line);
            } else {
              const [left,top,width,height]=line.rect;
              const nx=Math.min(left,r.left-paper.left), ny=Math.min(top,r.top-paper.top);
              line.rect=[nx,ny,Math.max(left+width,r.right-paper.left)-nx,Math.max(top+height,r.bottom-paper.top)-ny];
            }
            line.end=node.text.length;
            if(cell && !node.hit && r.left>x && r.right<x+clip.width && r.top>y && r.bottom<y+clip.height) {
              const px=r.x+r.width/2,py=r.y+r.height/2;
              const hit=document.caretRangeFromPoint(px,py)?.startContainer;
              const target=(hit?.nodeType===1?hit:hit?.parentElement)?.closest('p[data-paragraph]');
              if(target)node.hit={id:target.dataset.paragraph,cell:target.closest('td,th')?.dataset.wordCell,
                rect:rect(target.getBoundingClientRect()),point:[px,py]};
            }
          }
        }
        nodes.push(node);
      }
    }
  } finally {
    mirror.remove();
  }
  return {clip,nodes,dpr:devicePixelRatio};
}

// Compare composited sRGB samples, including partially transparent edge pixels.
// No resampling or alignment search: a one-pixel shift should remain visible.
async function pixels(before,after,threshold) {
  const load=async data=>{
    const image=new Image();
    image.src='data:image/png;base64,'+data;
    await image.decode();
    return image;
  };
  const [a,b]=await Promise.all([load(before),load(after)]);
  if(a.width!==b.width || a.height!==b.height)throw Error('Different screenshot sizes');
  const ctx=new OffscreenCanvas(a.width,a.height).getContext('2d',{willReadFrequently:true,colorSpace:'srgb'});
  const raster=image=>{
    ctx.fillStyle='white';
    ctx.fillRect(0,0,a.width,a.height);
    ctx.drawImage(image,0,0);
    return ctx.getImageData(0,0,a.width,a.height);
  };
  const left=raster(a),right=raster(b),mask=ctx.createImageData(a.width,a.height);
  let count=0, first;
  for(let i=0;i<left.data.length;i+=4) {
    if(Math.max(...[0,1,2].map(k=>Math.abs(left.data[i+k]-right.data[i+k])))<=threshold)continue;
    first??=[i/4%a.width,Math.floor(i/4/a.width)];
    count++;
    mask.data[i]=255;
    mask.data[i+3]=255;
  }
  ctx.putImageData(mask,0,0);
  const blob=await ctx.canvas.convertToBlob();
  const reader=new FileReader();
  const url=await new Promise((resolve,reject)=>{
    reader.onload=()=>resolve(reader.result);
    reader.onerror=()=>reject(reader.error);
    reader.readAsDataURL(blob);
  });
  return {width:a.width,height:a.height,count,first,mask:url.split(',')[1]};
}

export async function checkDocxVisualDiff(context) {
  const {openOffice,reopenSavedOffice,resize,evaluate,call,until,shot,passed,savedChecklistSamples:out}=context;
  const [file]=visualDiffFixtures;
  const write=(name,data)=>{if(out)writeFileSync(join(out,name),data)};
  const json=(name,data)=>write(name+'.json',JSON.stringify(data,null,2)+'\n');
  const capture=async (name,clip)=>{
    const {data}=await call('Page.captureScreenshot',{format:'png',clip});
    write(name+'.png',Buffer.from(data,'base64'));
    return data;
  };
  const read=async name=>{
    await until(()=>evaluate("document.querySelectorAll('.document-body .office-page[data-document-page]').length>1"),'table spanning two physical pages');
    await evaluate('document.fonts.ready.then(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true)))))');
    const packet=await evaluate('('+measure.toString()+')()');
    json(name,packet);
    return {packet,image:await capture(name,packet.clip)};
  };
  await resize(1530,955);
  await openOffice(file,'.office-page');
  const expected=await read('expected');
  await shot('docx-k262-expected');
  await reopenSavedOffice(file,'.office-page');
  const actual=await read('actual');
  await shot('docx-k262-actual');
  const first=compare(expected.packet,actual.packet);
  const report={file,tolerance,channelThreshold,first};
  json('comparison',report);
  assert.equal(first,null,JSON.stringify(first));
  assert.deepEqual(expected.packet.clip,actual.packet.clip);
  assert.equal(expected.packet.dpr,actual.packet.dpr);
  async function rasterCheck(name,image) {
    const {mask,...result}=await evaluate('('+pixels.toString()+')(...'+JSON.stringify([expected.image,image,channelThreshold])+')');
    write(name+'.png',Buffer.from(mask,'base64'));
    return result;
  }
  report.raster=await rasterCheck('diff',actual.image);
  json('comparison',report);
  assert.equal(report.raster.count,0);
  // Negative controls operate only on copies of the measured layout.
  const {nodes}=actual.packet;
  const ix=nodes.findIndex(n=>n.hit && n.text && n.lines.length);
  assert.ok(ix>=0,'visible cell with measured glyphs');
  const sample=nodes[ix];
  const neighbor=nodes.find(n=>n.hit && n.cell!==sample.cell && n.page===sample.page &&
    Math.abs(n.hit.point[1]-sample.hit.point[1])<1);
  assert.ok(neighbor,'an adjacent column on the same row');
  for(const n of nodes.filter(n=>n.hit)) {
    assert.equal(n.hit.cell,n.cell);
    assert.equal(n.hit.id,n.id);
  }
  report.controls={};
  for(const [reason,change] of Object.entries({
    text:n=>{n.text=n.text.slice(1)},
    structure:n=>{n.cell=neighbor.cell},
    page:n=>{n.page++},
    'line-end':n=>{n.lines[0].end--},
    baseline:n=>{n.lines[0].baseline++},
    bounds:n=>{n.rect[2]++},
    hit:n=>{n.hit=neighbor.hit},
  })) {
    const copy=structuredClone(actual.packet);
    change(copy.nodes[ix]);
    const error=compare(expected.packet,copy);
    assert.equal(error?.reason,reason);
    assert.equal(error.id,sample.id);
    assert.ok(error.expectedRect && error.actualRect);
    report.controls[reason]=error;
  }
  // A paint-only change should light up the mask even with equal metrics.
  const marked=await evaluate(`(()=>{
    const p=document.querySelectorAll('.document-body .office-page[data-document-page] p[data-paragraph]')[${ix}];
    window.docxDiffProbe={p,previous:p.getAttribute('style')};
    p.style.setProperty('background','#f000de','important');
    return p.dataset.paragraph;
  })()`);
  try {
    assert.equal(marked,sample.id);
    const modified=await capture('paint-control',actual.packet.clip);
    report.paintControl=await rasterCheck('paint-control-diff',modified);
    assert.ok(report.paintControl.count>0);
  } finally {
    await evaluate(`(()=>{const {p,previous}=window.docxDiffProbe;delete window.docxDiffProbe;
      if(previous===null)p.removeAttribute('style');else p.setAttribute('style',previous);return true})()`);
  }
  report.nodes=nodes.length;
  report.hits=nodes.filter(n=>n.hit).length;
  json('comparison',report);
  passed('DOCX-K-262');
}
