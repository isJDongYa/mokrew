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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { height, originalProbes, vectorAppearanceFixture, vectorAppearanceProbes, vectorAppearanceSpecs,
  vectorFixture, width } from './pdf-vector-objects-fixture.mjs';
import { formFixture, formProbes, repeated, reusable } from './pdf-form-objects-fixture.mjs';

export const pdfVectorFixtures = [vectorFixture];
export const pdfVectorAppearanceFixtures = [vectorAppearanceFixture];
export const pdfFormObjectFixtures = [formFixture];

const stage = '.pdf-stage[data-page="1"]:not([hidden])';
const canvas = stage + ' canvas.pdf-page';
const field = (label, type = 'input') => '.form-popover ' + type + '[aria-label="' + label + '"]';
function vectorTools({ call, evaluate, hit, ui, until, waitForForm }) {
  async function checkPixels(probes) {
    const pixel = ([x, y]) => `[...context.getImageData(Math.floor(paper.width*${x/width}),Math.floor(paper.height*${1-y/height}),1,1).data]`;
    let actual;
    try {
      await until(async () => {
        actual = await evaluate(`(() => {
          const paper=${ui(canvas)};
          if(!paper?.width || !paper.height) return;
          const context=paper.getContext('2d');
          return [${probes.map(pixel)}];
        })()`);
        return actual && probes.every(([, , color], index) => {
          const sample = actual[index];
          const alpha = sample[3] / 255;
          return color.every((component, channel) => Math.abs(sample[channel] * alpha + 255 * (1 - alpha) - component) < 9);
        });
      }, 'paint correct colors in the visible PDF');
    } catch (error) { throw new Error(`${error.message}: ${JSON.stringify({ probes, actual })}`, { cause:error }); }
  }

  async function point(x, y) {
    return until(() => evaluate(`(() => {
      const paper=${ui(canvas)};
      if(!paper) return;
      const rect=paper.getBoundingClientRect();
      const x=rect.left+rect.width*${x/width},y=rect.top+rect.height*${1-y/height};
      return document.elementFromPoint(x,y)?.closest(${JSON.stringify(stage)}) ? {x,y} : undefined;
    })()`), 'expose a point in the visible page');
  }

  async function enterEditor() {
    await hit('fit the page for shape editing', 'button[aria-label="适应整页"]');
    await hit('enter the PDF editor', 'button.document-mode[aria-label="编辑"]');
    await hit('open the native edit ribbon', '[role=tab][aria-label="编辑"]');
    await until(()=>evaluate(`Boolean(${ui('.pdf-document[data-pdf-tool="content"] '+canvas)}) &&
      Boolean(${ui(stage+' .pdf-surface')}?.dataset.pdfRevision)`),'mount the actual editable native paint scene');
  }

  async function choose(x, y, selector, caption = '自由路径') {
    const target = await point(x, y);
    await call('Input.dispatchMouseEvent', { type:'mousePressed', button:'left', buttons:1, clickCount:1, ...target });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', button:'left', clickCount:1, ...target });
    await until(() => evaluate(`${ui('.pdf-selection-status')}?.textContent === ${JSON.stringify(caption)} && Boolean(${ui(selector)})`),
      'select the object and await its editing ribbon').catch(async error=>{
        throw new Error(error.message+' '+JSON.stringify(await evaluate(`({label:${ui('.pdf-selection-status')}?.textContent,
          source:${ui('.pdf-selection-status')}?.dataset.pathSource,tool:${ui('.pdf-document')}?.dataset.pdfTool,
          disabled:${ui(selector.split(':not')[0])}?.disabled,point:document.elementFromPoint(${target.x},${target.y})?.outerHTML.slice(0,130)})`)),{cause:error});
      });
  }

  async function submit() {
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  }
  return { checkPixels, choose, enterEditor, point, submit };
}

export async function checkPdfArrangeDesktop(context) {
  const {activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,resize,
    saveDocument,savedChecklistSamples,shot,ui,until,valueOf}=context;
  const {enterEditor,point,submit}=vectorTools(context);
  const shapes=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true}))
    .content.pages[0].pathHits.filter(path=>path.source.vectorLayer);
  const state=async()=>(await shapes()).map(p=>[p.points[1],p.points[2],p.source.groupId ?? 0]);
  const click=async (x,y,toggle=false)=>{
    const {astRevision}= (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
    await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==="'+astRevision.revision+'"'),'wait for the saved shape revision to reach the canvas');
    const target=await point(x,y);
    for(const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{type,...target,
      button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,modifiers:toggle?4:0});
  };
  const all=async()=>{
    const positions=await state();
    for(const [i,[x,y]] of positions.entries()) await click(x+12,y+10,i>0);
    await selected();
  };
  const selected=()=>until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent==="已选 3 个对象"'),'select the three independent shapes',3500).catch(async error=>{
    await shot('pdf-arrange-selection-debug');
    throw new Error(error.message+' '+JSON.stringify(await evaluate('({selection:'+ui('.pdf-selection-status')+'?.textContent,tool:'+ui('.pdf-document')+'?.dataset.pdfTool})')));
  });
  const arrange=async name=>{
    await hit('inspect allowed arrangement actions','button[aria-label="排列对象"]:enabled');
    await hit(name,'[role=menuitem][aria-label="'+name+'"]:enabled');
  };
  const history=async(label,expected)=>{
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(async()=> JSON.stringify(await state())===JSON.stringify(expected),'confirm '+label+' for graphic objects');
  };
  await resize(1620,1000);
  await openOffice(vectorFixture,canvas);
  await enterEditor();
  for (const [index,x,y] of [[1,100,80],[2,162,136],[3,310,190]]) {
    await hit('insert isolated native rectangle','button[aria-label="插入矢量形状"]:enabled');
    await valueOf(field('形状','select'),'rectangle');
    await valueOf(field('绘制方式','select'),'fill');
    for (const [label,v] of [['左侧 X（pt）',x],['底部 Y（pt）',y],['宽度（pt）',40],['高度（pt）',30]]) await valueOf(field(label),String(v));
    await submit();
    await until(async()=> (await shapes()).length===index,'write graphic '+index);
  }
  const initial=await state();
  assert.deepEqual(initial,[[100,80,0],[162,136,0],[310,190,0]]);
  await all();
  await arrange('底端对齐');
  await until(async()=> (await state()).every(item=>item[1]===80),'align the bottom edges');
  const aligned=await state();
  await history('撤销',initial);await history('重做',aligned);
  await all();await arrange('水平等间距');
  await until(async()=> (await state())[1][0]===205,'distribute the horizontal gaps equally');
  const spaced=await state();
  await history('撤销',aligned);await history('重做',spaced);
  await all();await arrange('组合图形');
  await until(async()=> (await state()).every(item=>item[2]===1),'write native shape group');
  const grouped=await state();
  await click(112,90);await selected();
  await shot('pdf-objects-aligned-and-grouped');
  await arrange('取消组合');
  await until(async()=> (await state()).every(item=>item[2]===0),'ungroup without moving the shapes');
  await history('撤销',grouped);await history('重做',spaced);await history('撤销',grouped);
  await saveDocument();
  if(savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pdf-053-grouped.pdf'),readFileSync(join(project,vectorFixture)));
  await reopenSavedOffice(vectorFixture,canvas);
  await enterEditor();
  assert.deepEqual(await state(),grouped);
  await click(220,90);await selected();
  await shot('pdf-objects-reopened-single-click-group');
  const members=async()=>(await shapes()).map(p=>p.source.streamObjectNumber);
  const identity=await members();
  await hit('移动所有成员','button[aria-label="移动组合"]:enabled');
  await valueOf(field('水平位移（pt）'),'12');
  await valueOf(field('垂直位移（pt）'),'18');
  await submit();
  const moved=grouped.map(([x,y,id])=>[x+12,y+18,id]);
  const matches=async expected=>JSON.stringify(await state())===JSON.stringify(expected);
  await until(()=>matches(moved),'每个子对象平移相同距离');
  await history('撤销',grouped);await history('重做',moved);
  assert.deepEqual(await members(),identity);
  await click(230,111);await selected();
  await arrange('取消组合');
  const loose=moved.map(([x,y])=>[x,y,0]);
  await until(()=>matches(loose),'解除组合不移动成员');
  await history('撤销',moved);await history('重做',loose);
  await saveDocument();
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'moved-ungrouped.pdf'),readFileSync(join(project,vectorFixture)));
  await reopenSavedOffice(vectorFixture,canvas);
  await enterEditor();
  assert.deepEqual(await state(),loose);
  assert.deepEqual(await members(),identity);
  await click(230,111);
  await until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent!=="已选 3 个对象"'),'解组后独立选择成员');
  await shot('pdf-objects-reopened-ungrouped');
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'group-motion.json'),JSON.stringify({identity,initial,aligned,spaced,grouped,moved,loose}));
}

export async function checkPdfVectorDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { checkPixels, choose, enterEditor, point, submit } = vectorTools(context);
  const source = join(project, vectorFixture);
  const original = readFileSync(source);
  const added = [[157, 199, [255, 0, 0]], [112, 199, [0, 0, 255]], [104, 199, [255, 255, 255]]];
  await resize(1440, 1000);
  await openOffice(vectorFixture, canvas);
  await checkPixels(originalProbes);
  await enterEditor();
  const bottomLeft = await point(112, 163);
  const topRight = await point(213, 235);
  await call('Input.dispatchMouseEvent', { type:'mousePressed', button:'left', buttons:1, clickCount:1, ...bottomLeft });
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', buttons:1, ...topRight });
  await call('Input.dispatchMouseEvent', { type:'mouseReleased', button:'left', clickCount:1, ...topRight });
  await until(() => evaluate(`Boolean(${ui(stage+' .pdf-area-selection')})`), 'drag the target region');
  await until(() => evaluate(`${ui('.pdf-selection-status')}?.textContent === '区域'`), 'load selection-specific ribbon controls');
  await hit('insert native vector shape', 'button[aria-label="插入矢量形状"]:not(:disabled)');
  const region = await evaluate(`[${['左侧 X（pt）','底部 Y（pt）','宽度（pt）','高度（pt）'].map(label => `Number(${ui(field(label))}?.value)`)}]`);
  assert.ok([112, 163, 101, 72].every((value, index) => Math.abs(region[index] - value) < 1), JSON.stringify(region));
  await valueOf(field('填充色'), '#ff0000');
  await valueOf(field('边框色'), '#0000ff');
  await valueOf(field('边框宽度（pt）'), '6');
  await submit();
  await checkPixels(added);
  await shot('checklist-pdf-80-native-vector-insert');
  await saveDocument();
  const saved = readFileSync(source);
  assert.ok(saved.length > original.length);
  assert.deepEqual(saved.subarray(0, original.length), original);
  assert.match(saved.subarray(original.length).toString('latin1'), /\/MokrewVectorShape \/rectangle/);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    writeFileSync(join(savedChecklistSamples, 'pdf-80-native-vector-desktop-saved-reopened.pdf'), saved);
  }
  await reopenSavedOffice(vectorFixture, canvas);
  await checkPixels([...originalProbes.slice(0, 2), ...added]);
  await enterEditor();
  await choose(157, 199, '.pdf-selection-status');
  const snap = (await host.runtime.dispatch('document.preview', { id:await activeDocument(), page:1, textHitGeometry:true })).content;
  assert.equal(snap.pages[0].pathHits.length, 1);
  await shot('checklist-pdf-80-native-vector-reopened');
  passed('PDF-E092');
}

export async function checkPdfVectorAppearanceDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { checkPixels, choose, enterEditor, submit } = vectorTools(context);
  const source = join(project, vectorAppearanceFixture);
  const original = readFileSync(source);
  const probes = vectorAppearanceProbes;
  const outline = '.document-ribbon button[aria-label="设置对象边框"]:not(:disabled)';
  const stacking = '.document-ribbon button[aria-label="对象层次"]:not(:disabled)';
  const vertices = '.document-ribbon button[aria-label="编辑路径节点"]';
  const selectedSource=()=>evaluate(ui('.pdf-selection-status')+'?.dataset.pathSource');
  const persist = async phase => {
    await saveDocument();
    const bytes = readFileSync(source);
    assert.ok(bytes.length > original.length);
    assert.deepEqual(bytes.subarray(0, original.length), original);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive:true });
      writeFileSync(join(savedChecklistSamples, `pdf-83-native-vector-${phase}.pdf`), bytes);
    }
    return bytes;
  };
  const place = async (spec, color) => {
    await hit('show vector placement form', '.document-ribbon button[aria-label="插入矢量形状"]:not(:disabled)');
    await valueOf(field('形状', 'select'), spec.shape);
    await valueOf(field('绘制方式', 'select'), 'fill');
    await valueOf(field('填充色'), color);
    for (const [key, label] of [['x','左侧 X（pt）'],['y','底部 Y（pt）'],['width','宽度（pt）'],['height','高度（pt）']]) {
      await valueOf(field(label), String(spec[key]));
    }
    await submit();
  };
  const order = async label => {
    await choose(148, 123, stacking);
    await hit('open selected object stacking', stacking);
    await hit('choose object stacking action', '[role=menuitem][aria-label="' + label + '"]');
  };
  await resize(1440, 1000);
  await openOffice(vectorAppearanceFixture, canvas);
  await checkPixels(probes.original);
  await enterEditor();
  await choose(40, 89, outline);
  assert.equal(await evaluate(ui(vertices)+'?.disabled'),false);
  const beforeNodes=await host.runtime.dispatch('document.status',{id:await activeDocument()});
  await hit('edit the two contours of the original even-odd path',vertices+':enabled');
  await until(()=>evaluate('document.querySelectorAll(".pdf-vector-point").length===8'),'four points per contour');
  await shot('pdf-native-evenodd-contours');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!document.querySelector(".pdf-vector-point")'),'close point editing without a mutation');
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision,beforeNodes.revision);
  await checkPixels(probes.original);
  await choose(40,89,outline);
  await shot('pdf-outline-command');
  await hit('apply outline to the selected original path', outline);
  await until(()=>evaluate('!!'+ui(field('边框色'))),'open the selected path outline dialog');
  await valueOf(field('边框色'), '#ff00ff');
  await valueOf(field('边框宽度（pt）'), '6');
  await submit();
  await checkPixels(probes.outline);
  await shot('checklist-pdf-83-outline-preserves-hole');
  await place(vectorAppearanceSpecs[0], '#ff0000');
  await place(vectorAppearanceSpecs[1], '#0000ff');
  await checkPixels(probes.inserted);
  await choose(204,138,stacking);
  const frontEllipse=await selectedSource();
  await hit('open the stacking options on the front ellipse',stacking);
  await hit('send the selected ellipse underneath the overlapping rectangle','[role=menuitem][aria-label="置于底层"]');
  await checkPixels([[204,138,[255,0,0]]]);
  await choose(204,138,stacking);
  assert.notEqual(await selectedSource(),frontEllipse);
  await hit('restore the authored ellipse order','.office-quick-actions button[aria-label="撤销"]:enabled');
  await checkPixels(probes.inserted);
  await order('置于底层');
  await checkPixels(probes.behind);
  const behind = await persist('behind-reopened');
  assert.match(behind.subarray(original.length).toString('latin1'), /\bB\*/u);
  await reopenSavedOffice(vectorAppearanceFixture, canvas);
  await checkPixels([...probes.outline, ...probes.behind]);
  await shot('checklist-pdf-83-vector-sent-behind-reopened');
  await enterEditor();
  await order('置于顶层');
  await checkPixels(probes.front);
  await persist('front-reopened');
  await reopenSavedOffice(vectorAppearanceFixture, canvas);
  await checkPixels([...probes.outline, ...probes.front]);
  await enterEditor();
  await choose(148, 123, stacking);
  const snapshot = (await host.runtime.dispatch('document.preview', { id:await activeDocument(), page:1, textHitGeometry:true })).content;
  assert.equal(snapshot.pages[0].pathHits.filter(item => item.source.vectorLayer).length, 2);
  await shot('checklist-pdf-83-vector-brought-front-reopened');
  const curve=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content.pages[0]
    .pathHits.find(item=>item.source.vectorLayer && item.points[3]===2);
  await choose(253,147,vertices+':enabled');
  const originalCurve=(await curve()).points;
  await hit('enter isolated vector point editing',vertices+':enabled');
  const handleAt=(selector)=>until(()=>evaluate(`(() => {
    for(const handle of document.querySelectorAll(${JSON.stringify(selector)})) {
      const b=handle.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
      if(b.width && handle===document.elementFromPoint(x,y)) return {x,y,index:handle.dataset.pdfVectorPoint};
    }
  })()`),'reach the true vector handle '+selector).catch(async error=>{
    await shot('pdf-vector-handle-diagnostic');
    throw new Error(error.message+' '+JSON.stringify(await evaluate(`({mode:${ui('.pdf-document')}?.dataset.pdfTool,
      handles:[...document.querySelectorAll('.pdf-vector-point')].map(h=>({index:h.dataset.pdfVectorPoint,control:h.hasAttribute('data-control'),
        point:[h.offsetLeft,h.offsetTop],box:h.getBoundingClientRect().toJSON(),hit:document.elementFromPoint(h.getBoundingClientRect().x+4,h.getBoundingClientRect().y+4)?.className}))})`)),
    {cause:error});
  });
  const start=await handleAt('.pdf-vector-point[data-control]');
  const curveHandle='.pdf-vector-point[data-control][data-pdf-vector-point='+JSON.stringify(start.index)+']';
  const pointer=(type,point)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  const firstPath=await evaluate(ui('.pdf-vector-edit path:not(.pdf-vector-control-lines)')+'?.getAttribute("d")');
  const to={x:start.x+13,y:start.y-32};
  await pointer('mousePressed',start);await pointer('mouseMoved',to);
  await until(()=>evaluate(`${ui('.pdf-vector-edit path:not(.pdf-vector-control-lines)')}?.getAttribute('d')!==${JSON.stringify(firstPath)}`),
    'redraw the live curve and its tangent after moving only a control point');
  assert.deepEqual((await curve()).points,originalCurve);
  await shot('pdf-native-vector-curve-control-and-tangents');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await pointer('mouseReleased',to);
  assert.deepEqual((await curve()).points,originalCurve);
  const retry=await handleAt(curveHandle);
  await pointer('mousePressed',retry);await pointer('mouseMoved',to);await pointer('mouseReleased',to);
  const changed=await until(async()=>{const next=(await curve()).points;return next.some((value,index)=>Math.abs(value-originalCurve[index])>1) && next},
    'write the adjusted cubic control into the local PDF path');
  assert.equal(changed.length,originalCurve.length);
  assert.equal(changed.filter((value,index)=>value!==originalCurve[index]).length,2);
  await hit('undo the local path adjustment','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>JSON.stringify((await curve()).points)===JSON.stringify(originalCurve),'restore the prior cubic path exactly');
  await hit('redo the same local path adjustment','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>JSON.stringify((await curve()).points)===JSON.stringify(changed),'restore the changed control and all unchanged vertices');
  await persist('local-curve-adjustment');
  await reopenSavedOffice(vectorAppearanceFixture,canvas);
  assert.deepEqual((await curve()).points,changed);
  await shot('pdf-native-vector-curves-reopened');
  passed('PDF-E090', 'PDF-E091');
}

export async function checkPdfFormObjectsDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { checkPixels, choose, enterEditor, submit } = vectorTools(context);
  const source = join(project, formFixture);
  const original = readFileSync(source);
  const button = label => 'button[aria-label="' + label + '"]:not(:disabled)';
  const detach = button('复制独立资源');
  const fill = button('修改独立图形填充');
  const place = button('再次放置所选图形');
  const remove = button('删除选中图形');
  const putShape = async (caption, spec, color) => {
    await hit(caption, button(caption));
    await valueOf(field('形状', 'select'), spec.shape);
    await valueOf(field('绘制方式', 'select'), 'fill');
    await valueOf(field('填充色'), color);
    for (const [key, label] of [['x','左侧 X（pt）'],['y','底部 Y（pt）'],['width','宽度（pt）'],['height','高度（pt）']]) {
      await valueOf(field(label), String(spec[key]));
    }
    await submit();
  };
  const current = async () => (await host.runtime.dispatch('document.preview', {
    id:await activeDocument(), page:1, textHitGeometry:true,
  })).content.pages[0].formHits.map(item => item.source);
  await resize(1440, 1000);
  await openOffice(formFixture, canvas);
  await checkPixels(formProbes.source);
  await enterEditor();
  assert.deepEqual((await current()).map(item=>[item.streamObjectNumber, item.streamIndex, item.formObjectNumber]), [[4,0,6], [4,2,6]]);
  await choose(64, 198, detach, '复用图形');
  await evaluate(`${ui(canvas)}.dataset.beforeDetach='true'`);
  await hit('copy only the selected visible Form occurrence', detach);
  await until(async () => (await current())[0]?.privateResources, 'commit the copied Form resource graph');
  await until(() => evaluate(`Boolean(${ui(canvas)}) && ${ui(canvas)}.dataset.beforeDetach !== 'true'`),
    'redraw the PDF paper with detached instance provenance');
  await choose(64, 198, fill, '复用图形');
  await hit('edit fill on the independent Form', fill);
  await valueOf(field('填充色'), '#009940');
  await submit();
  await checkPixels(formProbes.private);
  await shot('checklist-pdf-84-one-instance-changed');

  await putShape('插入可复用图形', reusable, '#991acc');
  await checkPixels([formProbes.authored[0]]);
  await choose(75, 58, place, '复用图形');
  await hit('reuse native Form XObject in another place', place);
  await valueOf(field('左侧 X（pt）'), String(repeated.x));
  await valueOf(field('底部 Y（pt）'), String(repeated.y));
  await submit();
  await checkPixels([...formProbes.private, ...formProbes.authored]);
  await saveDocument();
  const saved = readFileSync(source);
  assert.ok(saved.length > original.length);
  assert.deepEqual(saved.subarray(0, original.length), original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    writeFileSync(join(savedChecklistSamples, 'pdf-84-shared-form-desktop-reopened.pdf'), saved);
  }
  await reopenSavedOffice(formFixture, canvas);
  await checkPixels([...formProbes.private, ...formProbes.authored]);
  await enterEditor();
  const [first, sibling, created, repeatedPlacement] = await current();
  assert.equal(sibling.formObjectNumber, 6);
  assert.notEqual(first.formObjectNumber, sibling.formObjectNumber);
  assert.equal(first.privateResources, true);
  assert.equal(created.formObjectNumber, repeatedPlacement.formObjectNumber);
  assert.equal(created.reusableShape, 'triangle');
  await choose(195, 58, place, '复用图形');
  await hit('open the object hierarchy on the current physical page','button[aria-label="页面对象"]:enabled');
  const forms='.pdf-object-panel [data-pdf-object-kind="form"]';
  await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(forms)}).length>=4
    && Array.from(document.querySelectorAll(${JSON.stringify(forms)})).filter(row=>row.textContent.includes('共用 Form 资源 · 2 个实例')).length===2`),
    'separate the two shared native Form occurrences from the independently editable appearance');
  assert.ok(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(forms)})).some(row=>row.dataset.pdfObjectAccess==='editable')`));
  await shot('pdf-native-object-list-form-hierarchy-and-shared-resource');
  await hit('return to canvas editing','button[aria-label="关闭对象列表"]');
  await shot('checklist-pdf-84-shared-form-reopened');
  passed('PDF-E093', 'PDF-E094', 'PDF-V135');

  await choose(195, 58, remove, '复用图形');
  await hit('delete only the selected repeated instance', remove);
  await checkPixels([...formProbes.private, formProbes.authored[0], [195,58,[255,255,255]]]);
  const extra = {shape:'rectangle', x:316, y:48, width:78, height:46};
  await putShape('插入矢量形状', extra, '#e58b20');
  await checkPixels([[351,70,[229,139,32]]]);
  await choose(351, 70, remove);
  await hit('delete the selected vector path', remove);
  await checkPixels([[351,70,[255,255,255]]]);
  await saveDocument();
  const deleted = readFileSync(source);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pdf-84-selected-objects-deleted-reopened.pdf'), deleted);
  await reopenSavedOffice(formFixture, canvas);
  await checkPixels([...formProbes.private, formProbes.authored[0], [195,58,[255,255,255]], [351,70,[255,255,255]]]);
  await shot('checklist-pdf-84-deletions-reopened');
  passed('PDF-E096');
}

export async function checkPdfCoreMatricesDesktop(context) {
  const {activeDocument,evaluate,host,hit,openOffice,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,
    shot,ui,until,valueOf}=context;
  const {checkPixels,choose,enterEditor,submit}=vectorTools(context);
  const file=join(project,formFixture),original=readFileSync(file);
  const current=async()=>{
    const id=await activeDocument();
    const {content}=await host.runtime.dispatch('document.preview',{id,page:1,textHitGeometry:true});
    const shown=await evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision');
    if(String(content.astRevision.revision)!==shown)return;
    return content.pages[0].formHits.map(o=>[o.source.streamObjectNumber,o.source.streamIndex,o.source.formObjectNumber,o.matrix]);
  };
  await resize(1440,1000);
  await openOffice(formFixture,canvas);
  await checkPixels(formProbes.source);
  await enterEditor();
  const initial=await until(current,'读取两个共享实例的初始状态');
  const button='button[aria-label="变换所选图形"]:enabled';
  await choose(64,198,button,'复用图形');
  await hit('只旋转镜像第一个实例',button);
  await valueOf(field('水平位移（pt）'),'4');
  await valueOf(field('绕中心旋转（°）'),'90');
  await valueOf(field('水平缩放（%，负值镜像）'),'-100');
  await submit();
  const updated=async()=>{
    const actual=await current();
    if(!actual || actual[0][0]===initial[0][0])return;
    assert.equal(actual[0][2],6);
    assert.deepEqual(actual[1],initial[1]);
    const expected=[0,-1,-1,0,117,243];
    assert.ok(actual[0][3].every((n,i)=>Math.abs(n-expected[i])<.001),JSON.stringify(actual));
    return actual;
  };
  const changed=await until(updated,'仅改变第一个 Form 的放置');
  await shot('pdf-matrix-form-isolated');
  assert.deepEqual(readFileSync(file),original);
  await hit('撤销单一实例的矩阵变换','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>JSON.stringify(await current())===JSON.stringify(initial),'恢复原共享流与变换');
  await checkPixels(formProbes.source);
  await hit('重做镜像、平移和旋转','.office-quick-actions button[aria-label="重做"]:enabled');
  assert.deepEqual(await until(updated,'复核变换后的实例'),changed);
  await saveDocument();
  await reopenSavedOffice(formFixture,canvas);
  const reopened=await until(updated,'重开验证两个实例的独立坐标');
  await shot('pdf-matrix-form-reopened');
  const out=savedChecklistSamples??project;
  writeFileSync(join(out,'transformed-panel.pdf'),readFileSync(file));
  writeFileSync(join(out,'form-instances.json'),JSON.stringify({initial,changed,reopened}));
}

export async function checkTopBounds(ctx){
  const {hit,call,openOffice,ui,evaluate,until,host,activeDocument,shot,project,valueOf}=ctx;
  const {enterEditor,point,submit}=vectorTools(ctx);
  const {historyStep,waitPage,gesture}=await import('./check-pdf-local-desktop.mjs');
  await ctx.resize(1460,980);
  await openOffice(vectorFixture,canvas);
  await enterEditor();
  const look=async()=>{
    const page=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content.pages[0];
    return {boxes:page.pathHits.filter(path=>path.source.vectorLayer).map(p=>p.points.slice(1,5)),
      notes:page.annotations.filter(a=>a.subtype==='Square').map(a=>a.rect)};
  };
  for(const [name,x,y,w,h] of [['one',100,80,40,30],['two',188,137,65,48]]){
    await hit('insert native rectangle '+name,'button[aria-label="插入矢量形状"]:enabled');
    await valueOf(field('形状','select'),'rectangle');
    await valueOf(field('绘制方式','select'),'fill');
    for(const [label,v] of [['左侧 X（pt）',x],['底部 Y（pt）',y],['宽度（pt）',w],['高度（pt）',h]])await valueOf(field(label),String(v));
    await submit();await waitPage(ctx);
  }
  const old=await look();
  console.log('PDF top edge before',old);
  const click=async(x,y,m)=>{
    const target=await point(x,y);
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...target,modifiers:m,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  };
  await click(112,90,0);await click(210,151,4);
  await until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent==="已选 2 个对象"'),'select unequal shapes');
  await hit('show alignment reference','button[aria-label="排列对象"]:enabled');
  assert.ok(await evaluate(ui('[role=menuitem][aria-label="以所选对象的整体边界对齐"]')+'?.disabled'));
  console.log('alignment reference',await evaluate(ui('[role=menuitem][aria-label="顶端对齐"]')+'?.outerHTML'));
  await hit('align to the upper extent','[role=menuitem][aria-label="顶端对齐"]:enabled');
  const aligned=await until(async()=>{
    const state=await look();
    return state.boxes[0][1]===155&&state;
  },'both top edges at 185 pt');
  assert.equal(aligned.boxes[0][0],100);
  assert.deepEqual(aligned.boxes[1],old.boxes[1]);
  assert.equal(aligned.notes.length,0);
  await historyStep(ctx,'撤销',2);assert.deepEqual(await look(),old);
  await historyStep(ctx,'重做',3);assert.deepEqual(await look(),aligned);
  await waitPage(ctx);
  await shot('pdf-native-rectangles');
  await hit('switch to annotations','[role=tab][aria-label="批注"]');
  await hit('annotation menu','button[aria-label="在页上添加批注"]');
  await hit('choose a square note','[role=menuitemradio][aria-label="矩形标注"]');
  await until(()=>evaluate('!!'+ui('[data-pdf-drawing="annotation-area"]')),'annotation tool selected');
  await gesture(ctx,await point(275,185),await point(356,135),true);
  const state=await until(async()=>{const cur=await look();return cur.notes.length===1&&cur},'separate square annotation');
  assert.deepEqual(state.boxes,aligned.boxes);
  await waitPage(ctx);
  await shot('pdf-rectangle-annotation');
  await historyStep(ctx,'撤销',3);assert.deepEqual(await look(),aligned);
  await historyStep(ctx,'重做',4);assert.deepEqual(await look(),state);
  await ctx.saveDocument();
  writeFileSync(join(ctx.savedChecklistSamples,'pdf-80-top-and-annotation.pdf'),readFileSync(join(project,vectorFixture)));
  await ctx.reopenSavedOffice(vectorFixture,canvas);
  assert.deepEqual(await look(),state);
  await shot('pdf-rectangle-reopened');
}
