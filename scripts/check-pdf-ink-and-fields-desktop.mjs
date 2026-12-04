import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';

const review = 'pdf-18-annotation-review-and-measurement.pdf';
const fields = 'pdf-03-multipage-acroform.pdf';
export const pdfInkAndFieldFixtures = [review];
const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
const toolbar = '.document-ribbon:not([hidden])';
const control = label=>`button[aria-label=${JSON.stringify(label)}]`;
const tab = label=>`${toolbar} [role=tab][aria-label=${JSON.stringify(label)}]`;
const firstInk = [[118,481],[131,500],[142,485],[157,503]];
const secondInk = [[218,477],[231,497],[247,482],[263,500]];

export async function checkPdfInkAndFieldsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const projectPath=filename=>join(project,filename);
  const edit=()=>hit('enter the native editor',control('编辑')+'.document-mode');
  const command=title=>hit(title,toolbar+' '+control(title)+':not(:disabled)');
  const paperPlan=()=>until(()=>evaluate(`(() => {
    const rect=${ui(canvas)}?.getBoundingClientRect();
    return rect?.width && {x:rect.left,y:rect.top,width:rect.width,height:rect.height};
  })()`),'paint the current physical page for the gesture');
  const points = async coords=>{
    const r=await paperPlan();
    return coords.map(([x,y])=>({x:r.x+x/612*r.width,y:r.y+(792-y)/792*r.height}));
  };
  const drag = async locations=>{
    const positions=await points(locations);
    await evaluate(`(() => {
      const target=${ui(canvas)};
      const positions=${JSON.stringify(positions)};
      for (const [index,point] of positions.entries()) {
        const type=index===0?'pointerdown':index===positions.length-1?'pointerup':'pointermove';
        target.dispatchEvent(new PointerEvent(type,{bubbles:true,pointerId:81,button:0,clientX:point.x,clientY:point.y}));
      }
    })()`);
  };
  const press = async (x,y)=>{
    const [point]=await points([[x,y]]);
    assert.ok(await evaluate(`document.elementFromPoint(${point.x},${point.y})?.closest('.pdf-stage[data-page="1"]')!=null`),'actual-size paper can receive the pointer');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',buttons:0,clickCount:1});
  };
  const annotations=async()=> (await read()).annotationIndex;
  const expectNew = async (type,count)=> until(async()=>{
    const latest=(await annotations()).filter(item=>item.subtype===type);
    return latest.length===count && latest.at(-1);
  },`keep ${count} ${type} items in the native annotation list`);
  const drawInk=async coords=>{
    const mode='[data-pdf-drawing="ink"]';
    await until(()=>evaluate(`(() => {
      if (${ui(mode)}) return true;
      if (${ui(canvas)}?.width) ${ui(toolbar+' '+control('墨迹批注')+':not(:disabled)')}?.click();
      return false;
    })()`),'switch to physical pen input after a fresh page paint');
    await drag(coords);
  };
  const selectAnno=async (id,x,y)=>{
    await until(async()=>{
      const [point]=await points([[x,y]]);
      return evaluate(`(() => {
        const target=${ui(canvas)};
        target?.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:${point.x},clientY:${point.y}}));
        return ${ui('.pdf-selected-annotation')}?.dataset.annotationId===${JSON.stringify(id)};
      })()`);
    },'hit the expected item on the actual-size page');
  };
  const widgetPixels = rect=>evaluate(`(() => {
    const paper=${ui(canvas)};
    const [a,b,c,d]=${JSON.stringify(rect)};
    const width=paper.width/612,height=paper.height/792;
    const pixels=paper.getContext('2d').getImageData(Math.round((a+4)*width),Math.round((792-d+4)*height),
      Math.max(1,Math.round((c-a-8)*width)),Math.max(1,Math.round((d-b-8)*height))).data;
    let count=0;
    for (let index=0;index<pixels.length;index+=4) if (pixels[index]<100 && pixels[index+3]>100) count++;
    return count;
  })()`);

  await resize(1570,1010);
  await openOffice(review,canvas);
  await hit('show the actual page size',control('原始大小'));
  await edit();
  await hit('open the comments ribbon',tab('批注'));
  const base=(await annotations()).filter(item=>item.subtype==='Ink').length;
  await drawInk(firstInk);
  const retained=await expectNew('Ink',base+1);
  assert.ok(retained.inkList[0].length>=8);
  await drawInk(secondInk);
  const removed=await expectNew('Ink',base+2);
  assert.ok(removed.inkList[0].length>=8 && retained.id!==removed.id);
  const priorShapes=new Set((await annotations()).map(item=>item.id));
  await press(310,425);
  await command('矩形标注');
  const square=await until(async()=>(await annotations()).find(item=>item.pageNumber===1 && item.subtype==='Square' && !priorShapes.has(item.id)),
    'add a native drawing shape on the first page');
  const [x0,y0,x1,y1]=square.rect;
  await selectAnno(square.id,(x0+x1)/2,(y0+y1)/2);
  await until(()=>evaluate(`${ui('.pdf-selection-status')}?.textContent==='批注'`),'the native editor reports the selected annotation');
  await shot('checklist-pdf-actual-size-selected-shape');
  await saveDocument();
  await reopenSavedOffice(review,canvas);
  assert.ok((await annotations()).some(item=>item.id===removed.id));
  await hit('activate native actual-size coordinates again',control('原始大小'));
  await edit();
  await hit('return to the drawing group',tab('批注'));
  const [a,b,c,d]=removed.rect;
  await selectAnno(removed.id,(a+c)/2,(b+d)/2);
  await shot('checklist-pdf-selected-ink-before-erase');
  await command('擦除所选墨迹');
  await until(async()=>!(await annotations()).some(item=>item.id===removed.id),'remove only the selected stroke from the PDF');
  await saveDocument();
  await reopenSavedOffice(review,canvas);
  const reopened=await annotations();
  assert.ok(reopened.some(item=>item.id===retained.id && item.inkList[0].length>=8));
  assert.ok(!reopened.some(item=>item.id===removed.id));
  assert.ok(reopened.some(item=>item.id===square.id));

  await toggleMax(false);
  await openOffice(fields,canvas);
  const shift = async()=>(await read()).formFields.find(item=>item.name==='shift');
  const source=await shift();
  assert.equal(source.value,'AM');
  const [am,pm]=source.widgets;
  const paint=()=>Promise.all([widgetPixels(am.rect),widgetPixels(pm.rect)]);
  const before=await until(async()=>{
    const color=await paint();
    return color[0]>color[1] && color;
  },'AM selection is painted in its native AcroForm widget');
  await edit();
  await hit('open the native form controls',tab('填写并签名'));
  await command('填写字段');
  await until(()=>evaluate(`${ui('.office-properties select[aria-label="shift"]')}?.value==='AM'`),'show the current AcroForm value in the inspector');
  await valueOf('.office-properties select[aria-label="shift"]','PM');
  await until(async()=>(await shift()).value==='PM','the user control writes the native field value');
  await saveDocument();
  await reopenSavedOffice(fields,canvas);
  assert.equal((await shift()).value,'PM');
  await until(async()=>{
    const [left,right]=await paint();
    return left<before[0] && right>before[1];
  },'the changed field value paints the alternate native widget after reopening');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    for (const filename of [review,fields]) copyFileSync(projectPath(filename),join(savedChecklistSamples,filename));
  }
  await shot('checklist-pdf-acroform-current-value-reopened');
  passed('PDF-R057','PDF-R073','PDF-E041','PDF-E097','PDF-E098');
}
