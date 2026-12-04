import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { assertShapeNativePackage,nativeShapeFixture,nativeShapeSamples } from './check-xlsx-native-shapes.mjs';

export const nativeShapeFixtures = [nativeShapeFixture];

export async function checkXlsxNativeShapes({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,evaluate,until,shot,passed,
  hit,pressEnter,toggleMax,resize,project,savedChecklistSamples,ui,valueOf,waitForForm}) {
  const grid='.worksheet-grid:not([hidden])';
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const selected=sample=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(sample.name)+']';
  const button=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const tab=label=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(label)+']';
  const submit='.form-popover button[type=submit]';
  const form=label=>'.form-popover [aria-label='+JSON.stringify(label)+']';
  const path=join(project,nativeShapeFixture);
  const {shape,box,art}=nativeShapeSamples;
  const original=readFileSync(path);
  const ready=(selector,detail)=>until(()=>evaluate('Boolean('+ui(selector)+')'),detail);
  async function positioned(sample,ref) {
    await until(()=>evaluate(`(() => {
      const art=${ui(selected(sample))}?.getBoundingClientRect(), cell=${ui(cell(ref))}?.getBoundingClientRect();
      return art && cell && Math.abs(art.left-cell.left)<2 && Math.abs(art.top-cell.top)<2
        && Math.abs(art.width-${sample.width})<2 && Math.abs(art.height-${sample.height})<2;
    })()`),'the native drawing position and extent match '+ref);
  }
  async function insert(action, ref, fields) {
    await pressEnter('.worksheet-formula-editing input:first-child',ref);
    await ready(cell(ref)+'.worksheet-active-cell','select '+ref+' as the drawing placement');
    await hit('open Insert tools',tab('插入'));
    await hit('start '+action,button(action));
    await ready(submit,'show the drawing creation controls');
    for (const [label,value] of Object.entries(fields)) await valueOf(form(label),value);
    await hit('commit '+action,submit);
    await waitForForm();
  }
  async function paint() {
    await positioned(shape,'B4');
    await positioned(box,'E4');
    await positioned(art,'C10');
    const shapePanel = ui(selected(shape)+' .sheet-drawing-shape[data-preset="ellipse"]');
    await until(()=>evaluate(shapePanel+' && getComputedStyle('+shapePanel+').backgroundColor === "rgb(199, 68, 96)"'),
      'paint the new filled worksheet ellipse');
    assert.equal(await evaluate('getComputedStyle('+shapePanel+').borderTopLeftRadius'),'50%');
    const html = await evaluate(`Array.from(${ui(selected(box))}.querySelectorAll('.sheet-drawing-text-box .sheet-drawing-paragraph'),row=>{
      const box=row.getBoundingClientRect(), run=row.querySelector('span');
      return {text:row.textContent,top:box.top,height:box.height,font:run&&getComputedStyle(run).fontSize};
    })`);
    assert.deepEqual(html.map(item=>item.text),box.text.split('\n'));
    assert.ok(html[1].top >= html[0].top+html[0].height-1 && html[0].font==='18px',JSON.stringify(html));
    const warped=selected(art)+' [data-word-art="textWave1"] svg';
    await ready(warped,'paint a native WordArt run on its DrawingML wave');
    const visible=await evaluate(`(() => {
      const art=${ui(warped)}, path=art.querySelector('path'), text=art.querySelector('textPath');
      const glyphs=text.getBBox(), length=path.getTotalLength();
      return {text:text.textContent,fill:text.parentNode.getAttribute('fill'),drawing:path.getAttribute('d'),
        below:path.getPointAtLength(length*.76).y,above:path.getPointAtLength(length*.23).y,width:glyphs.width,height:glyphs.height};
    })()`);
    assert.equal(visible.text,art.text);
    assert.equal(visible.fill,'#7B248A');
    assert.match(visible.drawing,/\bC\b/u);
    assert.ok(visible.width>120 && visible.height>23 && Math.abs(visible.below-visible.above)>15,JSON.stringify(visible));
  }
  const projection=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets;
  await resize(1710,1050);
  await openOffice(nativeShapeFixture,grid);
  const [before,existing]=await projection();
  assert.equal(before.drawings.length,0);
  assert.equal(existing.drawings[0].tree.paragraphs[0].text,'Original archived station');
  await hit('open the native workbook editor','button.document-mode[aria-label="编辑"]');
  await ready('.worksheet-formula-editing','mount edit mode');
  await insert('插入形状','B4',{'名称':shape.name,'形状':shape.geometry,'填充颜色':shape.fill});
  await positioned(shape,'B4');
  await insert('插入文本框','E4',{'名称':box.name,'文本框内容':box.text});
  await positioned(box,'E4');
  await insert('插入艺术字','C10',{'名称':art.name,'艺术字正文':art.text,'变形':art.preset,'文字颜色':art.color});
  await paint();
  await shot('xlsx-106-native-shapes-editing');
  await saveDocument();
  assertShapeNativePackage(original,readFileSync(path));
  await reopenSavedOffice(nativeShapeFixture,grid);
  await paint();
  const [after,preserved]=await projection();
  assert.deepEqual(after.drawings.map(item=>item.name),[shape.name,box.name,art.name]);
  assert.deepEqual(preserved.drawings,existing.drawings);
  await shot('xlsx-106-native-shapes-reopened');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,nativeShapeFixture));
  }
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E242','XLSX-E243','XLSX-E244');
}
