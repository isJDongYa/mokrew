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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8,unzipSync } from 'fflate';
import { drawingSourceRows, drawingSourcesFixture, updatedChartTitle, verifyDrawingSourceArchive } from './check-xlsx-drawing-sources.mjs';

export const drawingSourceFixtures = [drawingSourcesFixture];

export async function checkXlsxDrawingSources({ host, activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit,
  resize, toggleMax, gridValue, pressEnter, project, savedChecklistSamples, passed }) {
  const native = join(project, drawingSourcesFixture);
  const grid = '.worksheet-grid';
  const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
  const drawing = name => '.worksheet-drawing[data-drawing-name=' + JSON.stringify(name) + ']';
  const shape = name => '[data-native-shape=' + JSON.stringify(name) + ']';
  const chart = title => '.worksheet-drawing canvas[aria-label=' + JSON.stringify(title) + ']';

  async function drawnObjects(suffix) {
    await gridValue('Drawings','A1');
    const image = drawing('Four-band tile') + ' img';
    await until(() => evaluate(ui(image) + '?.naturalWidth === 80'), 'load the true local native picture resource');
    await until(()=>evaluate('Boolean('+ui(cell('J11'))+' && '+ui(shape('Inspection patch'))+')'),'mount the two-cell endpoint and nested shape');
    const shapes = await evaluate(`(() => {
      // Measure screen coordinates in the file's unzoomed drawing units.
      // Check the platform ruler independently of the anchor coordinates.
      const zoom = Number(getComputedStyle(${ui(drawing('Four-band tile'))}).getPropertyValue('--worksheet-grid-density'));
      const rect = item => {
        const box = item.getBoundingClientRect();
        return Object.fromEntries(['left','right','top','bottom','width','height'].map(key => [key,box[key]/zoom]));
      };
      const picture=${ui(drawing('Four-band tile'))}, key=${ui(drawing('Calibration key'))}, group=${ui(drawing('Assembly group'))};
      const sizes=[rect(picture),rect(key),rect(group)], anchors=[rect(${ui(cell('B4'))}),rect(${ui(cell('A1'))}),rect(${ui(cell('F4'))})];
      // The rotation handle transforms the outer drawing. The OOXML anchors
      // describe the box before rotation, around that same center.
      const g=sizes[2],w=parseFloat(group.style.width),h=parseFloat(group.style.height);
      const cx=(g.left+g.right)/2,cy=(g.top+g.bottom)/2;
      sizes[2]={left:cx-w/2,right:cx+w/2,top:cy-h/2,bottom:cy+h/2,width:w,height:h};
      const end=rect(${ui(cell('J11'))});
      const img=${ui(image)}, pictureRect=rect(img);
      const root=${ui(shape('Assembly group'))}, nested=${ui(shape('Offset subgroup'))}, patch=${ui(shape('Inspection patch'))};
      const patchRect=rect(patch), top=document.elementFromPoint((patchRect.left+patchRect.width/2)*zoom,(patchRect.top+patchRect.height/2)*zoom);
      return { zoom, boxes:sizes.map((r,i)=>[r.left-anchors[i].left,r.top-anchors[i].top,r.width,r.height].map(Math.round)),
        to:[Math.round(sizes[2].right-end.left),Math.round(sizes[2].bottom-end.top)],
        modes:[picture,key,group].map(node=>node.dataset.anchorMode), names:[...root.children].map(node=>node.dataset.nativeShape),
        descendants:[...nested.children].map(node=>node.dataset.nativeShape), top:top?.closest('[data-native-shape]')?.dataset.nativeShape,
        groupTransform:group.style.transform,nestedTransform:nested.style.transform,
        image:[img.alt,img.title,Math.round(pictureRect.left-sizes[0].left),Math.round(pictureRect.width),img.parentElement.className],
        text:key.textContent, alt:key.querySelector('[role=img]')?.getAttribute('aria-label') };
    })()`);
    console.log('Drawing ruler',suffix,JSON.stringify(shapes));
    assert.ok(Math.abs(shapes.zoom-(process.platform==='darwin' ? 0.9 : 1))<=Number.EPSILON);
    assert.deepEqual(shapes.boxes.slice(0,2),[[7,5,158,68],[285,70,174,68]]);
    assert.deepEqual(shapes.boxes[2].slice(0,2),[9,13]);
    assert.deepEqual(shapes.to,[18,4]);
    assert.deepEqual(shapes.modes,['oneCell','absolute','oneCell']);
    assert.deepEqual(shapes.names,['Foundation panel','Offset subgroup']);
    assert.deepEqual(shapes.descendants,['Overlay panel','Inspection patch']);
    assert.equal(shapes.top,'Inspection patch');
    assert.match(shapes.groupTransform,/rotate\(15deg\)/u);
    assert.match(shapes.nestedTransform,/scale\(-1, 1\)/u);
    assert.deepEqual(shapes.image,['Green and blue bands in the image crop','Calibrated strip',-79,316,'sheet-drawing-crop']);
    assert.equal(shapes.text,'Baseline');
    assert.equal(shapes.alt,'Calibration baseline key');
    await shot('xlsx-91-drawing-geometry-and-crop-' + suffix);

    for (const [i,ref] of ['H15','H16'].entries()) {
      const scope = ui(cell(ref) + ' canvas.worksheet-sparkline');
      await until(() => evaluate('Boolean(' + scope + ')'), 'paint sparkline in ' + ref);
      const data = await evaluate(`(() => {
        const plot=${scope}, r=plot.getBoundingClientRect(), host=plot.parentElement.getBoundingClientRect();
        const bytes=plot.getContext('2d').getImageData(0,0,plot.width,plot.height).data;
        let filled=0,marks=0;
        for(let i=0;i<bytes.length;i+=4) {
          if(bytes[i+3]>15) filled++;
          if(bytes[i]===194&&bytes[i+1]===69&&bytes[i+2]===98&&bytes[i+3]>110) marks++;
        }
        return {formula:plot.getAttribute('aria-label'), occupied:filled,marks,correct:r.left>host.left&&r.right<host.right&&r.top>host.top&&r.bottom<host.bottom};
      })()`);
      assert.equal(data.formula,"'Chart records'!B"+(12+i)+':E'+(12+i));
      assert.ok(data.correct&&data.occupied>70&&data.marks>=3,JSON.stringify(data));
    }
    await shot('xlsx-91-native-sparklines-' + suffix);
  }
  async function paintedCharts(title,suffix) {
    await gridValue('Chart records','A1');
    const combo = ui(chart(title));
    await until(() => evaluate(combo + '?.getBoundingClientRect().width > 0'),'paint the chart and current title reference');
    const box=await evaluate(`(() => {
      const chart=${combo};
      return {width:chart.getBoundingClientRect().width,
        zoom:Number(getComputedStyle(chart).getPropertyValue('--worksheet-grid-density'))};
    })()`);
    assert.ok(Math.abs(box.zoom-(process.platform==='darwin' ? 0.9 : 1))<=Number.EPSILON);
    assert.ok(box.width/box.zoom>=455,JSON.stringify(box));
    console.log('Chart ruler',suffix,JSON.stringify(box));
    const colors = await evaluate(`(() => {
      const plot=${combo}, context=plot.getContext('2d');
      const bytes=context.getImageData(0,0,plot.width,plot.height).data;
      let columns=0,line=0;
      for(let i=0;i<bytes.length;i+=4) {
        if(bytes[i]===138&&bytes[i+1]===97&&bytes[i+2]===173) columns++;
        if(bytes[i]===63&&bytes[i+1]===149&&bytes[i+2]===119) line++;
      }
      return {columns,line,legend:[...context.getImageData(541,55,1,1).data].slice(0,3).join(','),
        scales:[plot.dataset.valueAxisBounds,plot.dataset.secondaryAxisBounds],label:plot.getAttribute('aria-description')};
    })()`);
    assert.ok(colors.columns>9000&&colors.line>190,JSON.stringify(colors));
    assert.equal(colors.legend,'138,97,173');
    // The secondary series peaks at 16. Its fitted line with a fixed
    // zero intercept and a two-period forecast extends the scale to 24.
    const view=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    const plots=view.content.workbook.sheets.find(s=>s.name==='Chart records').drawings[0].chart.plots;
    const {values,trendlines:[trend]}=plots[1].series[0];
    assert.deepEqual(values,[7,11,9,16]);
    assert.deepEqual([trend.type,trend.intercept,trend.forward,trend.backward],['linear',0,2,1]);
    const slope=values.reduce((sum,y,i)=>sum+(i+1)*y,0) / values.reduce((sum,_,i)=>sum+(i+1)**2,0);
    const upper=slope*(values.length+trend.forward);
    assert.equal(upper,24);
    assert.deepEqual(colors.scales,['0:12','0:'+upper]);
    console.log('Chart bounds',suffix,JSON.stringify({values,slope,upper,colors}));
    assert.ok(colors.label.includes('Verified sample')&&colors.label.includes('y = 4x + 0'),colors.label);
    await shot('xlsx-91-linked-chart-style-and-native-text-' + suffix);
    await gridValue('Calendar source','A1');
    const date = ui(chart('Native time axis chart'));
    await until(() => evaluate(date + '?.dataset.categoryAxis === "date"'),'paint native calendar axis');
    const color = await evaluate('[...' + date + '.getContext("2d").getImageData(193,91,1,1).data].slice(0,3).join(",")');
    // This chart has no color style of its own. It inherits accent1 from the workbook.
    const theme=strFromU8(unzipSync(original)['xl/theme/theme1.xml']);
    assert.match(theme,/<a:accent1>\s*<a:srgbClr val="156082"/u);
    assert.equal(color,'21,96,130');
    await shot('xlsx-91-native-calendar-axis-' + suffix);
  }

  await resize(1700,1050);
  await openOffice(drawingSourcesFixture,grid);
  const original = readFileSync(native);
  await drawnObjects('original');
  await paintedCharts('Regional release figures','original');
  await gridValue('Chart records','A2','Regional release figures');
  await hit('switch to native workbook editing','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'),'mount the editable worksheet input');
  await pressEnter('.worksheet-formula > input:first-child','A2');
  await until(() => evaluate('Boolean(' + ui(cell('A2')+'.worksheet-active-cell') + ')'),'select the actual title source cell');
  await pressEnter('.worksheet-formula-input',updatedChartTitle);
  await gridValue('Chart records','A2',updatedChartTitle);
  await paintedCharts(updatedChartTitle,'edited');
  for(const [action,title,step] of [['撤销','Regional release figures','undo'],['重做',updatedChartTitle,'redo']]){
    await hit(action,'.office-quick-actions button[aria-label="'+action+'"]:not(:disabled)');
    await gridValue('Chart records','A2',title);
    await paintedCharts(title,step);
  }
  await saveDocument();
  verifyDrawingSourceArchive(original,readFileSync(native));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(native,join(savedChecklistSamples,drawingSourcesFixture));
  }
  await reopenSavedOffice(drawingSourcesFixture,grid);
  await drawnObjects('reopened');
  await paintedCharts(updatedChartTitle,'reopened');
  await toggleMax(false);
  await resize(1280,900);
  passed(...drawingSourceRows,'XLSX-R061');
}
