import assert from 'node:assert/strict';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { transparencyFixture,transparencyProbes,assertTransparencyPixels,width,height } from './pdf-transparency-fixture.mjs';

export const pdfTransparencyFixtures = [transparencyFixture];
export const pdfTransparencyIds = [...Array.from({length:5},(_,i)=>'PDF-P'+(194+i)), 'PDF-R049','PDF-R050','PDF-R051','PDF-V132'];

export async function checkPdfTransparencyDesktop(context) {
  const { openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,shot,passed,
    hit,valueOf,resize,project,savedChecklistSamples,host,ui,waitForForm } = context;
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const visibleText='.pdf-stage[data-page="1"] .pdf-text';
  const coordinates=transparencyProbes.map(({x,y})=>[x,y]);
  const sourcePath=join(project,transparencyFixture);
  const original=readFileSync(sourcePath);
  async function verifyTransparencyRaster(label) {
    let lastMismatch;
    try {
      await until(async()=> {
        const sample=await evaluate(`(() => {
          const canvas=${ui(paper)};
          if(!canvas?.width || !canvas.height) return;
          const context=canvas.getContext('2d');
          return ${JSON.stringify(coordinates)}.map(([x,y])=>
            Array.from(context.getImageData(Math.floor((x+.5)*canvas.width/${width}),Math.floor((y+.5)*canvas.height/${height}),1,1).data));
        })()`);
        if (!sample) return false;
        let pixel=0;
        try { assertTransparencyPixels(()=>sample[pixel++],label); return true; }
        catch (error) { lastMismatch=error; return false; }
      },label);
    }
    catch (error) {
      throw lastMismatch??error;
    }
  }
  async function inspectProjection() {
    const snapshot=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
    const groups=snapshot.renderOps.filter(command=>command.type==='beginTransparencyGroup');
    assert.deepEqual(groups.map(command=>[command.group.isolated,command.group.knockout]),
      [[true,false],[false,false],[true,true],[true,true],[false,true],[true,false]]);
    const masks=snapshot.renderOps.filter(command=>command.type==='setSoftMask' && command.softMask);
    assert.ok(masks.some(command=>command.softMask.subtype==='Luminosity' && command.softMask.group.ref==='21:0'));
    assert.ok(snapshot.renderOps.some(command=>command.type==='setAlphaSource' && command.enabled));
  }
  await resize(1440,1000);
  await openOffice(transparencyFixture,paper);
  await verifyTransparencyRaster('chromium paints blend, opacity, knockout, and soft-mask witnesses');
  await inspectProjection();
  await shot('checklist-pdf-56-native-transparency');
  await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF editing tools','[role=tab][aria-label="编辑"]');
  await hit('open native PDF text insertion','.document-ribbon button[aria-label="添加文字"]');
  const field=label=>'.form-popover input[aria-label='+JSON.stringify(label)+']';
  await until(()=>evaluate('Boolean('+ui(field('文字'))+')'),'native transparency atlas edit form');
  const stamp='Transparency atlas saved';
  await valueOf(field('文字'),stamp);
  await valueOf(field('字号'),'4');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved=readFileSync(sourcePath);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-56-transparency-desktop-reopened.pdf'),saved);
  }
  await reopenSavedOffice(transparencyFixture,paper);
  await until(()=>evaluate(ui(visibleText)+'?.textContent.includes('+JSON.stringify(stamp)+')'),'saved native edit reopens');
  await verifyTransparencyRaster('chromium retains transparent compositing after reopening');
  await inspectProjection();
  await shot('checklist-pdf-56-native-transparency-reopened');
  passed(...pdfTransparencyIds);
}
