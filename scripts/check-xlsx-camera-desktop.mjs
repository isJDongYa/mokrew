import assert from 'node:assert/strict';
import {copyFileSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {assertCameraPackage,cameraFixture,cameraLabel,cameraReference,cameraRequest} from './check-xlsx-camera.mjs';

export const cameraFixtures=[cameraFixture];

export async function checkXlsxCamera({openOffice,reopenSavedOffice,saveDocument,evaluate,ui,until,shot,hit,
  resize,toggleMax,valueOf,pressEnter,project,savedChecklistSamples,gridValue,passed}) {
  const path=join(project,cameraFixture);
  const original=readFileSync(path);
  const grid='.worksheet-grid:not([hidden])';
  const drawing='.worksheet-drawing[data-drawing-kind="camera"][data-drawing-name='+JSON.stringify(cameraLabel)+']';
  const surface=drawing+' .worksheet-camera-surface[data-camera-source='+JSON.stringify(cameraReference)+']';
  const button=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const tab=label=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(label)+']';
  const form=label=>'.form-popover [aria-label='+JSON.stringify(label)+']';
  const submit='.form-popover button[type=submit]';
  const nameBox='.worksheet-formula-editing input:first-child', formula='.worksheet-formula-editing .worksheet-formula-input';
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const ref=address=>surface+' td[title='+JSON.stringify(address)+']';
  const ready=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  async function captured(first,second) {
    for (const [address,value] of [['C3',first],['C4',second]]) {
      await until(()=>evaluate(ui(ref(address))+'?.textContent.trim() === '+JSON.stringify(value)),'paint live camera value '+address+' '+value);
    }
    const observed=await evaluate(`(() => {
      const live=${ui(surface)}, anchor=${ui(cell('B3'))};
      const box=live.getBoundingClientRect(), cell=anchor.getBoundingClientRect();
      const graphic=live.querySelector('[data-drawing-name="Inspection seal"] [data-preset="ellipse"]');
      const holder=live.parentElement.getBoundingClientRect();
      return {width:box.width,height:box.height,holderWidth:holder.width,holderHeight:holder.height,x:box.left-cell.left,y:box.top-cell.top,
        projected:getComputedStyle(${ui(ref('C4'))}).backgroundColor,
        header:getComputedStyle(${ui(ref('B2'))}).backgroundColor,
        seal:graphic&&getComputedStyle(graphic).backgroundColor,checked:graphic?.textContent};
    })()`);
    assert.ok(observed.width>300 && observed.height>=120 && Math.abs(observed.width-observed.holderWidth)<2 && Math.abs(observed.height-observed.holderHeight)<2 && Math.abs(observed.x)<2 && Math.abs(observed.y)<2,JSON.stringify(observed));
    assert.deepEqual([observed.header,observed.projected,observed.seal,observed.checked],['rgb(190, 217, 230)','rgb(242, 207, 127)','rgb(100, 164, 150)','QA']);
  }
  await resize(1700,1020);
  await openOffice(cameraFixture,grid);
  await hit('open edit mode','button.document-mode[aria-label="编辑"]');
  await ready(nameBox,'show the editable grid');
  await pressEnter(nameBox,'B3');
  await ready(cell('B3')+'.worksheet-active-cell','select B3 as the camera destination');
  await hit('switch to Insert tools',tab('插入'));
  await hit('open the native Excel camera tool',button('相机'));
  await ready(submit,'open the direct cell-reference form');
  await valueOf(form('引用范围'),cameraRequest);
  await valueOf(form('名称'),cameraLabel);
  await hit('insert linked camera and capture its PNG fallback',submit);
  await until(async()=>{
    const notice = await evaluate('document.querySelector("#notice")?.textContent');
    if (notice) throw new Error('Camera insertion failed: '+notice);
    return evaluate('!'+ui('.form-popover'));
  },'the camera insertion form closes');
  await captured('7.0','14.0');
  await shot('xlsx-116-camera-original-paint');

  await gridValue('Intake readings','C3','7.0');
  await pressEnter(nameBox,'C3');
  await ready(cell('C3')+'.worksheet-active-cell','select the live camera source');
  await pressEnter(formula,'11');
  await gridValue('Intake readings','C3','11.0');
  await gridValue('Intake readings','C4','22.0');
  await gridValue('Intake board','A2','Linked snapshot area');
  await captured('11.0','22.0');
  await shot('xlsx-116-camera-reflects-source-edits');
  await saveDocument();
  const asset=assertCameraPackage(original,readFileSync(path));
  assert.equal(asset.readUInt32BE(16)>=336,true);
  assert.equal(asset.readUInt32BE(20)>=128,true);
  await reopenSavedOffice(cameraFixture,grid);
  await gridValue('Intake board','A2','Linked snapshot area');
  await captured('11.0','22.0');
  await shot('xlsx-116-camera-native-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,cameraFixture));
    writeFileSync(join(savedChecklistSamples,'xlsx-116-native-camera-fallback.png'),asset);
  }
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E231','XLSX-E232');
}
