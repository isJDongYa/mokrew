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
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const text = 'Editable station table';
const textChange = (expected, text) => [{ paragraphIndex:0, runIndex:0, expected, text }];
const image = color => {
  const g = createCanvas(12,9).getContext('2d');
  g.fillStyle = color;
  g.fillRect(0,0,12,9);
  return g.canvas.encodeSync('png');
};
const cases = [
  { name:'heading', fixture:'07', page:1, id:'2', field:'text', parts:['ppt/slides/slide1.xml'],
    command: next => ({kind:'presentation.setShapeTextCharacters', replacements:textChange(next ? 'Station report' : text,
      next ? 'Verified report' : 'Station report')}) },
  { name:'ordinary-cell', fixture:'07', page:1, id:'5', cellId:'5:cell:1:0', field:'text', parts:['ppt/slides/slide1.xml'],
    command: next => ({kind:'presentation.setTableCellCharacters',cellId:'5:cell:1:0',
      replacements:textChange(next ? 'New pier' : 'North Pier', next ? 'West pier' : 'New pier')}) },
  { name:'point', fixture:'07', page:2, id:'5', field:'chart-series',
    parts:['ppt/embeddings/fixture-chart-1.xlsx','ppt/slides/charts/chart1.xml'],
    command: next => ({kind:'presentation.setChartData',series:[{index:0,values:[42,next?31:45,50]},{index:1,values:[40,35,46]}]}) },
  { name:'shared-picture', fixture:'35', page:1, id:'4', field:'resource-content',
    parts:['ppt/media/image2.png','ppt/slides/_rels/slide1.xml.rels','ppt/slides/slide1.xml'],
    command: next => ({kind:'presentation.replaceImage',name:'poster.png',mimeType:'image/png',
      dataBase64:image(next?'#3263a7':'#d94f57').toString('base64')}) },
];

const inspect = (d, selector) => d.preview({view:'pptx-agent-ast',selector}).pptx;
const raster = (d, page) => d.preview({view:'pptx-agent-page',selector:{width:960,page}});
const target = item => ({slideId:item.page === 2?'257':'256',shapeId:item.id});
function capture(d,item) {
  const page = item.page;
  const deck = d.ast().presentation;
  const node = deck.slides[page-1].elements.find(e => e.id === item.id);
  const {bounds} = node;
  const box = item.cellId ? {...bounds,y:bounds.y+node.rows[0].height,width:node.columns[0].width,height:node.rows[1].height} : bounds;
  const images = deck.slides.map((_,i)=>raster(d,i+1));
  const frames = images.map(({metadata:m})=>({page:m.page,layout:m.layoutHash,pixels:m.sha256,drawings:m.drawingCount}));
  const address = target(item);
  const value = item.cellId ? inspect(d,{scope:'table',...address,cellId:item.cellId}).cell.text
    : item.field==='chart-series' ? inspect(d,{scope:'chart',...address,pointIndex:1}).chart.series.selectedPoint.value
    : item.field==='resource-content' ? hash(d.readPreviewResource(node.resourceId).bytes)
    : inspect(d,{scope:'text',...address}).paragraphs.items[0].text;
  const {width,height} = deck.slideSize;
  const image = images[page-1];
  const sx = image.metadata.width/width, sy = image.metadata.height/height;
  return { image, state:{ box, frames, value }, area:[box.x*sx,box.y*sy,(box.x+box.width)*sx,(box.y+box.height)*sy] };
}

async function delta(before,after) {
  const {width,height} = before.image.metadata;
  const getPixels = async bytes => {
    const ctx = createCanvas(width,height).getContext('2d');
    ctx.drawImage(await loadImage(bytes),0,0);
    return ctx.getImageData(0,0,width,height).data;
  };
  const a = await getPixels(before.image.bytes), b = await getPixels(after.image.bytes);
  let n=0, outside=0, x1=width, y1=height, x2=-1, y2=-1;
  const [l,t,r,bt] = before.area;
  for (let i=0; i<a.length; i+=4) {
    if (a[i]===b[i] && a[i+1]===b[i+1] && a[i+2]===b[i+2] && a[i+3]===b[i+3]) continue;
    const x=(i/4)%width, y=Math.floor(i/4/width);
    x1=Math.min(x1,x); y1=Math.min(y1,y); x2=Math.max(x2,x); y2=Math.max(y2,y);
    if (x < Math.floor(l)-1 || x>Math.ceil(r)+1 || y<Math.floor(t)-1 || y>Math.ceil(bt)+1) outside++;
    n++;
  }
  assert.ok(n>0,'expected a visible edit');
  assert.equal(outside,0, 'changed pixels outside the selected frame');
  return {changed:n,outside,bounds:[x1,y1,x2,y2], allowed:before.area};
}

export async function verifyEdits(openCopy, output) {
  const rows = [];
  for (const item of cases) {
    let expected;
    for (const entry of ['document.command','document_edit']) {
      const {d,path,edit,status,tool} = await openCopy(item.name + '-' + entry,item.fixture);
      const input = readFileSync(path);
      const before = capture(d,item), address = target(item);
      const command = {...item.command(false), ...address};
      const plan = d.preflight(command);
      assert.deepEqual(plan.changedParts,item.parts);
      if (entry==='document.command') await edit(command);
      else await tool('document_edit',{command, revision:(await status()).revision});
      const result = inspect(d,{scope:'comparison',limit:100});
      const changes = result.differences.items;
      assert.equal(result.differences.total,1);
      assert.equal(changes[0].kind,item.field);
      for (const [key,value] of Object.entries(address)) assert.equal(changes[0][key],value);
      if (item.cellId) assert.equal(changes[0].cellId,item.cellId);
      const after = capture(d,item);
      assert.notEqual(after.state.value,before.state.value);
      assert.deepEqual(before.state.box,after.state.box);
      for (const frame of before.state.frames) if (frame.page!==item.page)
        assert.deepEqual(frame,after.state.frames[frame.page-1]);
      const pixels = await delta(before,after);
      const bytes = d.serialize({archiveMode:'full'});
      const a=unzipSync(input), b=unzipSync(bytes);
      const affected = [...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||hash(a[k])!==hash(b[k])).sort();
      assert.deepEqual(affected,item.parts);
      assert.deepEqual(readFileSync(path),input);
      const summary={before:before.state,after:after.state,pixels,changes:changes.map(({restore,...change})=>change),affected};
      if (expected) assert.deepEqual(summary,expected);
      expected=summary;
      const name = item.name+'-'+entry;
      rows.push({name,entry,intent:item.name,address,input:hash(input),output:hash(bytes),...summary});
      if (output) {
        writeFileSync(join(output,name+'.pptx'), bytes);
        writeFileSync(join(output,name+'-before.png'),before.image.bytes);
        writeFileSync(join(output,name+'-after.png'),after.image.bytes);
      }
    }
  }
  if (output) writeFileSync(join(output,'edits.json'),JSON.stringify({writer:process.pid,rows},null,2)+'\n');
}

async function verifyCold(output) {
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const {writer,rows}=JSON.parse(readFileSync(join(output,'edits.json'),'utf8'));
  assert.notEqual(writer,process.pid);
  assert.equal(rows.length,cases.length*2);
  const results=[];
  for (const row of rows) {
    const item=cases.find(c=>c.name===row.intent);
    const file=join(output,row.name+'.pptx');
    const bytes=readFileSync(file);
    assert.equal(hash(bytes),row.output);
    const d=open(file,bytes);
    assert.deepEqual(capture(d,item).state,row.after);
    d.apply({...item.command(true), ...target(item)});
    const next=capture(d,item).state;
    assert.notEqual(next.value,row.after.value);
    const saved=d.serialize({archiveMode:'full'});
    d.close();
    const again=open(file,saved);
    assert.deepEqual(capture(again,item).state,next);
    again.close();
    results.push({name:row.name,source:row.output,value:row.after.value,continued:next.value,output:hash(saved)});
  }
  const chartBytes=readFileSync(join(output,'V13-retry.pptx'));
  const chartDoc=open('recovered.pptx',chartBytes);
  const address={slideId:'257',shapeId:'5'};
  const sourceCell=(doc,cell)=>inspect(doc,{...address,scope:'chart',address:'Chart Data!'+cell}).chart.sourceCell.value;
  assert.equal(sourceCell(chartDoc,'B3'),83);
  chartDoc.apply({kind:'presentation.setChartData',...address,series:[{index:0,values:[137,83,65]},{index:1,values:[40,35,46]}]});
  const saved=chartDoc.serialize({archiveMode:'full'});
  chartDoc.close();
  const changed=open('continued.pptx',saved);
  assert.equal(sourceCell(changed,'B3'),83);
  assert.equal(sourceCell(changed,'B4'),65);
  changed.close();
  const chart={name:'V13-retry',source:hash(chartBytes),continued:65,output:hash(saved)};
  writeFileSync(join(output,'cold.json'),JSON.stringify({writer,reader:process.pid,results,chart},null,2)+'\n');
  console.log('✔ K230 reopened eight full outputs after writer exit, compared every page and edited again');
}

if (process.argv[1] && import.meta.url===pathToFileURL(process.argv[1]).href) await verifyCold(resolve(process.argv[2]));
