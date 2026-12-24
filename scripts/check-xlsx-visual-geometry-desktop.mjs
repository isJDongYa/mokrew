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
import { checkVisibleSelection } from './check-xlsx-name-box-desktop.mjs';
import assert from 'node:assert/strict';
import { copyFileSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

export const xlsxVisualOverflowFixtures = ['xlsx-27-text-layout-and-auto-fit.xlsx'];
export const xlsxVisualDirectionFixtures = ['xlsx-28-rtl-worksheet-and-split-view.xlsx','comparison-28-rtl-worksheet-and-split-view.xlsx'];
export const xlsxLocaleLayoutFixtures = [xlsxVisualDirectionFixtures[0],xlsxVisualOverflowFixtures[0]];
export const xlsxVisualDimensionsFixtures = ['xlsx-24-axis-geometry-and-visibility.xlsx','xlsx-24b-axis-geometry-arial.xlsx'];
export const xlsxVisualGridlinesFixtures = ['xlsx-04-tables-validation-review.xlsx'];
export const xlsxAutoFitContextFixtures = ['xlsx-24-axis-geometry-and-visibility.xlsx','xlsx-39-transitional-calibration-schema.xlsx'];
export const xlsxAccessibleSelectionFixtures=['xlsx-06-frozen-panes-merged-grid.xlsx',
  'xlsx-25-merge-anchors-and-edit-policy.xlsx','xlsx-39-transitional-calibration-schema.xlsx','xlsx-05-formula-references-and-errors.xlsx'];

export async function checkXlsxNumericProperties({activeDocument,call,evaluate,hit,host,mouseClick,mousePoint,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const [file] = xlsxVisualDimensionsFixtures;
  const grid = '.worksheet-grid:not([hidden])';
  const fields = '.form-popover .sheet-number-field';
  const entry = fields+' input[aria-label="行高"]';
  const plus = fields+' button[aria-label="增加 · 行高"]';
  const minus = fields+' button[aria-label="减少 · 行高"]';
  const head = grid+' .worksheet-row-heads [data-index="5"]';
  const state = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const height = async row=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'}))
    .content.workbook.sheets[0].layout.rows.find(item=>item.row===row)?.height;
  const cells = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
    rowStart:4,rowCount:3,columnStart:1,columnCount:4})).content.rows;
  const key = async(key,code,number,modifiers=0,commands)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode:number,modifiers,
      ...(type==='keyDown' && commands ? {commands} : {}),...(type==='keyDown' && key==='Enter' ? {text:'\r',unmodifiedText:'\r'} : {})});
  };
  const mouse = (type,at,button,buttons)=>call('Input.dispatchMouseEvent',{type,...at,button,buttons,clickCount:1});
  async function open() {
    const at = await mousePoint(head);
    await mouse('mousePressed',at,'right',2);
    await mouse('mouseReleased',at,'right',0);
    await hit('open row sizing from its actual context menu','[role=menuitem][aria-label="行高"]:not(:disabled)');
    await until(()=>evaluate('document.activeElement === '+ui(entry)),'the active number field belongs to row 5');
    assert.equal(await evaluate(ui(fields+' .sheet-number-unit')+'?.textContent'),'磅');
  }
  async function type(value) {
    await mouseClick(entry);
    await key('a','KeyA',65,process.platform==='darwin'?4:2,process.platform==='darwin'?['selectAll']:undefined);
    await call('Input.insertText',{text:value});
  }
  await resize(1600,930);
  await openOffice(file,grid);
  await hit('edit copied native row geometry','.document-mode[aria-label="编辑"]');
  const name='.worksheet-formula-editing > input:first-child';
  await until(()=>evaluate('Boolean('+ui(name)+')'),'the row editor is mounted');
  await pressEnter(name,'B5');
  const original = await state(),before = await height(5),next = await height(6),values = await cells();
  await open();
  await type('410');
  await key('Tab','Tab',9);
  await until(()=>evaluate(ui(entry)+'?.getAttribute("aria-invalid") === "true" && '+ui(fields+' .sheet-number-status')
    +'?.textContent.includes("409.5")'),'blur validates without clamping the in-progress input');
  assert.equal(await evaluate(ui(entry)+'?.value'),'410');
  assert.equal((await state()).revision,original.revision);
  await key('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(entry)),'Escape restores the actual authored row size');
  assert.equal(await height(5),before);
  await open();
  await type('0');
  assert.equal(await evaluate(ui(minus)+'?.disabled'),true);
  await type('408.5');
  await key('ArrowUp','ArrowUp',38);
  assert.equal(await evaluate(ui(entry)+'?.value'),'409.5');
  assert.equal(await evaluate(ui(plus)+'?.disabled'),true);
  await type('32.25');
  const at = await mousePoint(plus);
  await mouse('mousePressed',at,'left',1);
  await until(()=>evaluate('Number('+ui(entry)+'?.value)>=35.25'),'holding the increase button repeats without committing the workbook');
  await mouse('mouseReleased',at,'left',0);
  const wanted=Number(await evaluate(ui(entry)+'?.value'));
  assert.equal(wanted%1,.25);
  assert.equal((await state()).revision,original.revision);
  await shot('xlsx-visual-ui-018-microstep-and-unit');
  await mouseClick(entry);
  await key('Enter','Enter',13);
  await until(async()=>await height(5)===wanted,'the row’s native height is committed in points');
  assert.equal((await state()).cursor,original.cursor+1);
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await history('撤销');
  await until(async()=>await height(5)===before,'undo restores the prior height');
  await history('重做');
  await until(async()=>await height(5)===wanted,'redo restores the same precise height');
  await saveDocument();
  await reopenSavedOffice(file,grid);
  assert.equal(await height(5),wanted);
  assert.equal(await height(6),next);
  assert.deepEqual(await cells(),values);
  if (savedChecklistSamples) copyFileSync(join(project,file),join(savedChecklistSamples,'xlsx-visual-ui-018-row-size-reopened.xlsx'));
  console.log('XLSX-UI-018: limits, units, fractional row height, validation on blur, Escape, keyboard steps and held-step repeat verified.');
}

export async function checkXlsxLocaleLayout({activeDocument,call,evaluate,gridValue,hit,host,openOffice,pressEnter,
  resize,shot,toggleMax,ui,until}) {
  const [rtlFixture,typographyFixture] = xlsxLocaleLayoutFixtures;
  const grid = '.worksheet-grid:not([hidden])';
  const name = '.worksheet-formula-editing > input:first-child';
  const ribbon = '.document-ribbon:not([hidden])';
  const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const wait = (selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const language=async(code)=>{
    await host.runtime.dispatch('settings.set',{values:{appearance:{language:code}}});
    await until(()=>evaluate('document.documentElement.lang === '+JSON.stringify(code)),'the actual app uses '+code);
  };
  const select = async(ref)=>{
    await pressEnter(name,ref);
    await wait(cell(ref)+'.worksheet-active-cell','the original RTL position '+ref+' is selected');
  };
  await resize(1560,960);
  await openOffice(rtlFixture,grid);
  await hit('edit the existing RTL worksheet copy','.document-mode[aria-label="编辑"]');
  await wait(name,'editable locale controls are visible');
  await gridValue('East Locks','A6','ميناء ٤٢ / Dock A6');
  await gridValue('East Locks','E6','שער 12 / Dock E6');
  await select('E6');
  assert.equal(await evaluate(ui(grid)+'?.dir'),'rtl');
  const original = await state();
  const height = ()=>evaluate(ui(name)+'?.getBoundingClientRect().height');
  const chinese = await height();
  await language('en-US');
  await wait('.document-mode[aria-label="Read only"], '+name,'the translated worksheet controls are mounted');
  await wait(cell('E6')+'.worksheet-active-cell','switching the UI language retains the Hebrew cell');
  assert.ok(Math.abs(await height()-chinese)<2);
  assert.equal(await evaluate(ui(grid)+'?.dir'),'rtl');
  assert.equal(await evaluate(ui('.worksheet-formula-input')+'?.value'),'שער 12 / Dock E6');
  await resize(660,873);
  await wait(cell('E6')+'.worksheet-active-cell','the compact layout keeps the same active RTL cell');
  try {
    await hit('open the translated worksheet view',ribbon+' [role=tab][aria-label="View"]');
  } catch(error) {
    const labels = await evaluate(`[...document.querySelectorAll('[data-office-tab],.document-mode')].map(node=>
      [node.dataset.officeTab,node.getAttribute('aria-label'),node.getBoundingClientRect().width])`);
    throw new Error(error.message+' · '+JSON.stringify(labels),{cause:error});
  }
  const panes = ribbon+' [aria-label="Panes"]';
  if (await evaluate('Boolean('+ui(panes+' button[aria-label="Panes"]:not([hidden])')+')')) {
    await hit('expand the compact view group',panes+' button[aria-label="Panes"]');
  }
  await hit('open the long English freeze captions','button[aria-label="Freeze panes"]:not(:disabled)');
  const long='[role=menuitem][aria-label="Freeze above and left of active cell"]';
  await wait(long,'the full English action is available in the compact window');
  assert.ok(await evaluate(`(() => {
    const item=${ui(long)},bounds=item.getBoundingClientRect();
    return bounds.left>=0&&bounds.right<=innerWidth&&item.clientWidth>item.scrollWidth-1;
  })()`));
  await shot('xlsx-visual-ui-033-english-controls-and-rtl-values');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await resize(1560,960);
  await language('zh-CN');
  await wait(cell('E6')+'.worksheet-active-cell','returning to Chinese retains the same address');
  assert.equal((await state()).revision,original.revision);
  await gridValue('East Locks','A6','ميناء ٤٢ / Dock A6');
  await toggleMax(false);
  await openOffice(typographyFixture,grid);
  await gridValue('Typography','C10');
  const japanese=cell('C10')+' .worksheet-cell-base';
  const line=cell('C10')+' .worksheet-cell-content';
  await wait(japanese,'the ruby base preserves its original characters');
  assert.equal(await evaluate(`[...document.querySelectorAll(${JSON.stringify(japanese)})].map(node=>node.textContent).join('')`),'検品 記録');
  await call('DOM.enable',{});
  await call('CSS.enable',{});
  const fontNames=async()=>{
    const {root} = await call('DOM.getDocument',{depth:1});
    const {nodeId} = await call('DOM.querySelector',{nodeId:root.nodeId,selector:japanese});
    return (await call('CSS.getPlatformFontsForNode',{nodeId})).fonts.filter(font=>font.glyphCount>0).map(font=>font.familyName);
  };
  const fonts = await until(async()=>{const names=await fontNames(); return names.length ? names : undefined},'macOS supplies a real font for the Japanese base');
  const lineHeight = await evaluate(ui(line)+'?.getBoundingClientRect().height');
  assert.ok(fonts.some(name=>!name.includes('Carlito')));
  await language('en-US');
  await wait(japanese,'switching app language retains the original ruby spans');
  assert.deepEqual(await fontNames(),fonts);
  assert.equal(await evaluate(ui(line)+'?.getBoundingClientRect().height'),lineHeight);
  await shot('xlsx-visual-ui-033-stable-native-font-fallback');
  await language('zh-CN');
  console.log('XLSX-UI-033: Chinese and English controls, compact long menu, RTL cell values, and actual Japanese font fallback kept their layout.');
}

export async function checkXlsxAutoFitContext({activeDocument,call,evaluate,gridValue,hit,host,mousePoint,openOffice,pressEnter,
  project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}) {
  const [file,protectedFile] = xlsxAutoFitContextFixtures;
  const grid = '.worksheet-grid:not([hidden])';
  const name = '.worksheet-formula-editing > input:first-child';
  const heading = index=>grid+' .worksheet-column-heads [data-index='+JSON.stringify(String(index))+']';
  const grip = index=>heading(index)+' .worksheet-heading-resize';
  const guide = grid+' .worksheet-resize-guide:not([hidden])';
  const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const sheet = async()=>{
    const {content} = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    return content.workbook.sheets[0];
  };
  const cells = async()=>{
    const {content} = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:1,rowCount:9,columnStart:1,columnCount:7});
    return content.rows.flatMap(row=>row.cells).map(({ref,value,rawValue,formula,textKind,styleId})=>[ref,value,rawValue,formula,textKind,styleId]);
  };
  const wait = (selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const points = async index=>until(()=>mousePoint(grip(index)).catch(()=>undefined),'resize control for column '+index+' receives the real pointer');
  const mouse = (type,point,buttons,clickCount=1)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons,clickCount});
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const width = index=>evaluate(ui(heading(index))+'?.getBoundingClientRect().width');
  const band = (model,index)=>model.layout.columns.find(item=>item.min<=index && item.max>=index);
  const properties = (model,index)=>{
    const {id,...dimensions}=band(model,index);
    return dimensions;
  };
  await resize(1580,960);
  await openOffice(file,grid);
  await gridValue('Measurements','B5','81');
  await hit('edit a separate copy of the measured worksheet','.document-mode[aria-label="编辑"]');
  await wait(name,'the editable worksheet headers are present');
  await pressEnter(name,'B5:E5');
  await wait(cell('E5')+'.worksheet-active-cell','the range spans visible columns and hidden D');
  const original = await status(),model = await sheet(),scope = await cells();
  const initialWidths = await Promise.all([2,3,5].map(width));
  const boundary = await points(2);
  for (const count of [1,2]) {
    await mouse('mousePressed',boundary,1,count);
    await mouse('mouseReleased',boundary,0,count);
  }
  await until(async()=>{
    const updated=await Promise.all([2,3,5].map(width));
    return updated.every((value,index)=>typeof value==='number' && Math.abs(value-initialWidths[index])>5);
  },'one double click fits the three visible columns in the actual selection');
  assert.equal((await status()).cursor,original.cursor+1);
  assert.deepEqual(properties(await sheet(),4),properties(model,4));
  assert.deepEqual((await sheet()).merges,model.merges);
  assert.deepEqual(await cells(),scope);
  assert.equal(await evaluate(ui(name)+'?.value'),'B5:E5');
  assert.equal(await evaluate('Boolean('+ui(heading(4))+')'),false);
  const fitted = await sheet();
  await history('撤销');
  await until(async()=>Math.abs(await width(2)-initialWidths[0])<1,'undo restores the initial measured geometry');
  await history('重做');
  await until(async()=>band(await sheet(),2)?.width===band(fitted,2)?.width,'redo restores the fit');
  await shot('xlsx-visual-073-autofit-visible-columns-and-merged-title');
  const edge = await points(2);
  const right = await evaluate(`Math.min(innerWidth,${ui(grid)}.getBoundingClientRect().right)`);
  const nearby = {x:right-24,y:edge.y},beforeGuide = await status();
  await mouse('mousePressed',edge,1);
  await mouse('mouseMoved',nearby,1);
  await wait(guide+'[data-flip-readout] output','right-edge resize flips the dimension tooltip inward');
  assert.ok(await evaluate(`(() => {
    const output=${ui(guide+' output')}, info=output.getBoundingClientRect(), holder=${ui(grid)}.getBoundingClientRect();
    return /字符$/u.test(output.value) && info.left>=holder.left && info.right<=holder.right && getComputedStyle(output).pointerEvents==='none';
  })()`));
  await shot('xlsx-visual-ui-023-right-edge-dimension-readout');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await mouse('mouseReleased',nearby,0);
  await until(()=>evaluate('!'+ui(guide)),'cancelling removes the non-interactive dimension readout');
  assert.equal((await status()).revision,beforeGuide.revision);
  await saveDocument();
  await reopenSavedOffice(file,grid);
  await gridValue('Measurements','B5','81');
  const reopened = await sheet();
  for (const index of [2,3,4,5]) assert.deepEqual(properties(reopened,index),properties(fitted,index));
  assert.deepEqual(reopened.merges,model.merges);
  assert.deepEqual(await cells(),scope);
  if (savedChecklistSamples) copyFileSync(join(project,file),join(savedChecklistSamples,'xlsx-visual-073-physical-autofit-reopened.xlsx'));
  await toggleMax(false);
  await openOffice(protectedFile,grid);
  await hit('open the protected editor for the disabled boundary','.document-mode[aria-label="编辑"]');
  await wait(heading(2),'the protected worksheet header is painted');
  assert.equal(await evaluate('Boolean('+ui(grip(2))+')'),false);
  console.log('XLSX-073 XLSX-UI-023: native multi-column double click preserves hidden and merged areas; readout flips without intercepting the pointer.');
}

export async function checkXlsxAccessibleSelection({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,mousePoint,openOffice,
  pressEnter,resize,shot,toggleMax,ui,until}) {
  const grid='.worksheet-grid:not([hidden])';
  const name='.worksheet-formula-editing > input:first-child';
  const formula='.worksheet-formula-editing .worksheet-formula-input';
  const input=grid+' .worksheet-cell-input';
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const modifier=process.platform==='darwin'?4:2;
  async function key(key,code,windowsVirtualKeyCode,modifiers=0,command) {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers,
      ...(key==='Enter' && type==='keyDown' ? {text:'\r',unmodifiedText:'\r'} : {}),
      ...(command && type==='keyDown' ? {commands:[command]} : {})});
  }
  const focus=selector=>until(()=>evaluate('document.activeElement === '+ui(selector)),selector+' has keyboard focus');
  const select=async (ref,active=ref)=>{
    await pressEnter(name,ref);
    await until(()=>evaluate('Boolean('+ui(cell(active)+'.worksheet-active-cell')+')'),'the active worksheet address is '+active);
  };
  const edit=async()=>{
    if (!await evaluate('Boolean('+ui(name)+')')) await hit('open the worksheet editing controls','.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(formula)+')'),'the worksheet formula entry is available');
  };
  async function accessibleCell(sheet,ref,description) {
    const summary=sheet+' · '+ref+' · ';
    let nearby;
    try {
      return await until(async()=>{
        const {nodes}=await call('Accessibility.getFullAXTree',{});
        nearby=nodes.filter(node=>String(node.name?.value).includes(' · '+ref+' · '))
          .map(node=>({role:node.role?.value,name:node.name?.value,description:node.description?.value}));
        return nearby.find(node=>['cell','gridcell'].includes(node.role) && node.name.startsWith(summary)
          && (!description || node.description?.includes(description)));
      },summary+(description || 'cell value')+' is accessible');
    } catch (error) {
      const painted=await evaluate(ui(cell(ref))+'?.outerHTML.slice(0,650)');
      throw new Error(error.message+' '+JSON.stringify({nearby,painted}),{cause:error});
    }
  }
  const media=features=>call('Emulation.setEmulatedMedia',{features});
  await resize(1530,950);
  await openOffice(xlsxAccessibleSelectionFixtures[0],grid);
  await edit();
  await select('D4');
  const before=await status();
  await mouseClick(name);
  await focus(name);
  const formulaStops=await evaluate('Array.from(document.querySelectorAll(".worksheet-formula-editing .worksheet-formula-actions button"))'+
    '.filter(el=>el.tabIndex>=0&&!el.disabled&&el.getClientRects().length).map(el=>el.getAttribute("aria-label"))');
  assert.ok(formulaStops.includes('插入函数'));
  for(const caption of formulaStops){
    await key('Tab','Tab',9);
    await focus('.worksheet-formula-editing .worksheet-formula-actions button[aria-label='+JSON.stringify(caption)+']');
  }
  await key('Tab','Tab',9);
  await focus(formula);
  assert.match(await evaluate(ui(formula)+'?.getAttribute("aria-description")'),/Readings.*D4/u);
  await key('Escape','Escape',27);
  await focus(input);
  await mouseClick(name);
  await focus(name);
  await key('a','KeyA',65,modifier,'selectAll');
  assert.deepEqual(await evaluate(`[${ui(name)}.selectionStart,${ui(name)}.selectionEnd]`),[0,2]);
  await key('Backspace','Backspace',8);
  assert.equal(await evaluate(ui(name)+'?.value'),'');
  await key('Escape','Escape',27);
  await focus(input);
  assert.equal(await evaluate(ui(name)+'?.value'),'D4');
  assert.equal((await status()).revision,before.revision);
  await select('D4');
  await focus(input);
  await accessibleCell('Readings','D4');
  await select('D4:E5','D4');
  await checkVisibleSelection({evaluate,ui,until},'D4',['D4','E4','D5','E5']);
  await key('c','KeyC',67,modifier);
  const copy=grid+' .worksheet-copy-outline';
  await until(()=>evaluate('Boolean('+ui(copy)+')'),'the native copy displays its dashed source outline');
  await media([{name:'forced-colors',value:'active'},{name:'prefers-reduced-motion',value:'reduce'}]);
  assert.ok(await evaluate('matchMedia("(forced-colors: active)").matches && matchMedia("(prefers-reduced-motion: reduce)").matches'));
  assert.deepEqual(await evaluate('(()=>{const s=getComputedStyle('+ui(copy)+');return [s.borderStyle,s.filter]})()'),['dashed','none']);
  assert.equal(await evaluate('getComputedStyle('+ui(grid+' .worksheet-active-cell')+').outlineStyle'),'solid');
  await select('F6');
  await call('Input.insertText',{text:'=SUM(B4:C5,E4)'});
  await until(()=>evaluate(ui(formula)+'?.value === "=SUM(B4:C5,E4)"'),'the actual worksheet owns the formula draft');
  await mouseClick(formula);
  await evaluate(`(() => {
    const entry=${ui(formula)};
    entry.setSelectionRange(9,9);
    entry.dispatchEvent(new Event('select',{bubbles:true}));
  })()`);
  await until(()=>evaluate('Boolean('+ui(cell('B4')+'[data-active-reference]')+' && '+ui(cell('E4')+'[data-sheet-reference-color]')+')'),
    'both token identities render when the first one is active');
  assert.equal(await evaluate(ui(cell('E4'))+'.hasAttribute("data-active-reference")'),false);
  assert.deepEqual(await evaluate(`[getComputedStyle(${ui(cell('B4'))},'::before').borderTopStyle,
    getComputedStyle(${ui(cell('E4'))},'::before').borderTopStyle]`),['solid','dashed']);
  await shot('xlsx-visual-ui-040-forced-colors-reference-and-selection');
  await key('a','KeyA',65,modifier,'selectAll');
  assert.deepEqual(await evaluate(`[${ui(formula)}.selectionStart,${ui(formula)}.selectionEnd]`),[0,'=SUM(B4:C5,E4)'.length]);
  await key('Backspace','Backspace',8);
  assert.equal(await evaluate(ui(formula)+'?.value'),'');
  await key('z','KeyZ',90,modifier,'undo');
  await until(()=>evaluate(ui(formula)+'?.value === "=SUM(B4:C5,E4)"'),'undo in the formula draft restores only its text');
  await key('Escape','Escape',27);
  await key('Escape','Escape',27);
  assert.equal((await status()).revision,before.revision);
  await media([]);

  const propertyToggle = '.document-ribbon button[aria-label="属性窗格"]:not(:disabled)';
  const propertyPane = '.office-properties[data-sheet-properties]:not([hidden])';
  const inspector = propertyPane+' .office-side-content';
  const section = inspector+' [data-sheet-property-group="selection"]';
  const currentTab = '.worksheet-tab[aria-selected="true"]';
  await hit('show tools for the actual worksheet','.document-ribbon [role=tab][aria-label="工具"]');
  await hit('show the worksheet property pane',propertyToggle);
  await until(()=>evaluate('Boolean('+ui(inspector)+')'),'the sheet property pane is visible');
  await select('D4');
  await focus(input);
  await until(()=>evaluate(ui(section)+'?.textContent.includes("D4")'),'the property pane reflects D4 before keyboard traversal');
  await key('F6','F6',117);
  await focus(name);
  await key('F6','F6',117);
  await focus(formula);
  assert.equal(await evaluate(ui(grid)+'?.dataset.entryMode'),'ready');
  await key('F6','F6',117);
  await focus(currentTab);
  await key('F6','F6',117);
  await focus(inspector);
  assert.match(await evaluate(ui(section)+'?.textContent'),/D4/u);
  await key('F6','F6',117,8);
  await focus(currentTab);
  await key('F6','F6',117);
  await focus(inspector);
  await key('Tab','Tab',9);
  await focus(section+' > summary');
  await key('Enter','Enter',13);
  await until(()=>evaluate(ui(section)+'?.open === false'),'the actual selected-cell property group collapses with the keyboard');
  await key('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(propertyPane)),'Escape closes the pane without changing the worksheet');
  await focus(input);
  assert.equal(await evaluate(ui(name)+'?.value'),'D4');
  await hit('reopen the properties from the same sheet',propertyToggle);
  await until(()=>evaluate(ui(section)+'?.open === false'),'the properties group keeps the chosen folded state');
  await select('D4');
  const grip = '.office-pane-grip:not([hidden])';
  const width = ()=>evaluate(ui(propertyPane)+'?.getBoundingClientRect().width');
  const priorWidth = await width();
  const at = await mousePoint(grip);
  const destination = {x:at.x-45,y:at.y};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...destination,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...destination,button:'left',clickCount:1});
  await until(async()=>await width()>priorWidth+30,'the native divider expands the properties without shifting the active address');
  assert.equal(await evaluate(ui(name)+'?.value'),'D4');
  await shot('xlsx-visual-ui-024-dragged-properties-and-grid-focus');
  assert.equal(await evaluate('Boolean('+ui(propertyPane+' .word-properties-fold')+')'),false);
  await mouseClick(propertyPane+' .office-side-title button[aria-label="关闭窗格"]');
  await focus(input);
  assert.equal(await evaluate(ui(name)+'?.value'),'D4');
  assert.equal((await status()).revision,before.revision);

  await toggleMax(false);
  await openOffice(xlsxAccessibleSelectionFixtures[1],grid);
  await edit();
  await select('C6','B5');
  await accessibleCell('Layout','B5','合并区域 B5:D7');
  await toggleMax(false);
  await openOffice(xlsxAccessibleSelectionFixtures[2],grid);
  await edit();
  await gridValue('Calibration','A1');
  await select('D5');
  await accessibleCell('Calibration','D5','单元格已锁定');
  assert.equal(await evaluate(ui(formula)+'?.readOnly'),true);
  await toggleMax(false);
  await openOffice(xlsxAccessibleSelectionFixtures[3],grid);
  await edit();
  await gridValue('Calculations','C10','#DIV/0!');
  await select('C10');
  await accessibleCell('Calculations','C10','计算错误');
  await until(()=>evaluate(ui('.worksheet-cell-error-status:not([hidden])')+'?.textContent.includes("#DIV/0!")'),'the status bar exposes the real cell error');
  await select('B5');
  await until(()=>evaluate('!'+ui('.worksheet-cell-error-status:not([hidden])')),'the error status follows the active cell');
  await accessibleCell('Calculations','B5');
  console.log('XLSX-UI-024 XLSX-UI-032 XLSX-UI-040: native properties, focus traversal, accessibility roles, forced-color references, and formula errors checked.');
}

export async function checkXlsxWrappedHeight({activeDocument,call,evaluate,gridValue,hit,host,mousePoint,openOffice,pressEnter,
  project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf}) {
  const [filename] = xlsxVisualOverflowFixtures;
  const grid = '.worksheet-grid:not([hidden])';
  const field = '.worksheet-formula > input:first-child';
  const cell = grid+' td[data-cell="B12"]';
  const row = grid+' .worksheet-row-heads > [data-index="12"]';
  const grip = row+' .worksheet-heading-resize';
  const scroller = grid+' .worksheet-scroll';
  const zoom = '.sheet-status-tools input[data-zoom]';
  const guide = '.worksheet-resize-guide:not([hidden]) output';
  const snapshot = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',
    sheet:'workbook:sheet:2',rowStart:12,rowCount:2,columnStart:2,columnCount:2})).content.rows;
  const size = ()=>evaluate(ui(row)+'?.getBoundingClientRect().height');
  const newSize = expected=>until(async()=>Math.abs(await size()-expected)<1,'the row measures '+expected+' DIP');
  const height = ()=>evaluate(`(() => {
    const node=${ui(cell)};
    const last=node?.querySelector('.worksheet-cell-line:last-child');
    return node && last && { bottom:node.getBoundingClientRect().bottom,last:last.getBoundingClientRect().bottom };
  })()`);
  const location = ()=>evaluate(`[${ui(field)}?.value,${ui(scroller)}?.scrollTop]`);
  const mouse = (type,position,buttons,clickCount=1)=>call('Input.dispatchMouseEvent',{type,...position,button:'left',buttons,clickCount});
  const history = label=>hit(label,'button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await resize(1560,940);
  await openOffice(filename,grid);
  const originalText = await gridValue('Typography','B12');
  await hit('edit the wrapped Typography values','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(zoom)+')'),'editable worksheet has the zoom control');
  await valueOf(zoom,'125%');
  await until(()=>evaluate('getComputedStyle('+ui(grid)+').zoom === "1.25"'),'wrapped content is zoomed to 125%');
  await pressEnter(field,'B12');
  await evaluate(ui(scroller)+'.scrollTop=86');
  await until(()=>evaluate('Boolean('+ui(cell+'.worksheet-active-cell')+') && '+ui(scroller)+'.scrollTop > 60'),'scrolling retains B12 at a visible row anchor');
  const original = await until(size,'the original row height is available');
  const target = Math.round(14*1.25);
  const pos = await until(()=>mousePoint(grip),'the wrapped row resize grip is reachable');
  const end = {x:pos.x,y:pos.y+target-original};
  const selection = await location();
  const before = await snapshot();
  await mouse('mousePressed',pos,1);
  await until(()=>evaluate(ui(guide)+'?.value.includes("磅")'),'row resize shows its prior point value');
  await mouse('mouseMoved',end,1);
  await mouse('mouseReleased',end,0);
  await newSize(target);
  assert.deepEqual(await location(),selection);
  const clipped = await until(height,'the original wrapped lines still have actual layout');
  assert.ok(clipped.last>clipped.bottom+2,JSON.stringify(clipped));
  const fit = await until(()=>mousePoint(grip),'the shortened row still exposes its dedicated resize handle');
  for (const clicks of [1,2]) {
    await mouse('mousePressed',fit,1,clicks);
    await mouse('mouseReleased',fit,0,clicks);
  }
  const fitted = await until(async()=>{
    const box = await height(), measured = await size();
    return box && box.last<=box.bottom+1 && measured>target+3 && measured;
  },'double-click restores space for the wrapped lines');
  assert.deepEqual(await location(),selection);
  await history('撤销');
  await newSize(target);
  await history('撤销');
  await newSize(original);
  await history('重做');
  await newSize(target);
  await history('重做');
  await newSize(fitted);
  assert.deepEqual(await snapshot(),before);
  await saveDocument();
  await reopenSavedOffice(filename,grid);
  await gridValue('Typography','B12',originalText);
  await newSize(fitted);
  assert.deepEqual(await snapshot(),before);
  await shot('xlsx-visual-072-wrapped-height-reopened');
  if (savedChecklistSamples) copyFileSync(join(project,filename),join(savedChecklistSamples,'xlsx-visual-072-wrapped-height-reopened.xlsx'));
  await toggleMax(false);
  console.log('XLSX-072 XLSX-073: physical row sizing controls wrapped display and retains scroll and selection; double-click, undo/redo and native reopen checked.');
}

async function clickAt(call,point) {
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',buttons:0,clickCount:1});
}

async function press(call,key,code,modifiers=0) {
  await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode:code,modifiers});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode:code,modifiers});
}

export async function checkXlsxVisualOverflow({ activeDocument, call, evaluate, gridValue, hit, host, openOffice, passed, pressEnter, project, resize, saveDocument, shot, toggleMax, tree, ui, until }) {
  const name = 'xlsx-27-text-layout-and-auto-fit.xlsx';
  const ref = address => `.worksheet-window td[data-cell="${address}"]`;
  const field = '.worksheet-formula > input:first-child';
  const formulaValue = '.worksheet-formula-input';
  const spill = address => `.worksheet-overflow-text[data-source-cell="${address}"]`;
  const lineText = address => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(ref(address) + ' .worksheet-cell-line')}), node => node.textContent)`);
  const cellRect = address => evaluate(ui(ref(address)) + '.getBoundingClientRect().toJSON()');
  const pixelImage = async () => {
    const { data } = await call('Page.captureScreenshot', { format: 'png' });
    const image = await loadImage(Buffer.from(data, 'base64'));
    const context = createCanvas(image.width, image.height).getContext('2d');
    context.drawImage(image, 0, 0);
    return context;
  };
  const ink = (image, rect, test, top = rect.top, bottom = rect.bottom) => {
    const x = Math.ceil(rect.left + 1);
    const y = Math.ceil(top + 1);
    const block = image.getImageData(x, y, Math.max(1, Math.floor(rect.right - 1) - x), Math.max(1, Math.floor(bottom - 1) - y));
    let count = 0;
    for (let index = 0; index < block.data.length; index += 4) {
      if (test(block.data[index], block.data[index + 1], block.data[index + 2])) count++;
    }
    return count;
  };
  const blue = (r, g, b) => r < 95 && g >= r + 12 && b >= g + 18;
  const red = (r, g, b) => r >= g + 28 && r >= b + 28 && g < 125;
  await resize(1536, 960);
  await openOffice(name, '.worksheet-grid');
  await gridValue('Overflow', 'B5', 'OPEN RUN 47 EAST SHIPPING RELEASE');
  const overflow = await evaluate(`Array.from(document.querySelectorAll('.worksheet-overflow-text'), node => node.dataset.sourceCell)`);
  for (const address of ['B5', 'E8', 'D9', 'B12', 'B13']) assert.ok(overflow.includes(address), address);
  for (const address of ['B6', 'B7', 'B10', 'B11']) assert.ok(!overflow.includes(address), address);
  assert.equal(overflow.filter(address => address === 'D9').length, 2);
  const initialInk = await pixelImage();
  for (const address of ['C5', 'D5', 'D8', 'C9', 'E9', 'C12', 'D13']) {
    assert.ok(ink(initialInk, await cellRect(address), blue) >= 4, address);
  }
  for (const address of ['C6', 'C7', 'C10', 'D11']) assert.equal(ink(initialInk, await cellRect(address), blue), 0, address);
  const covered = await cellRect('C5');
  const x = Math.ceil(covered.left+3), y = Math.ceil(covered.top+2);
  const pixels = initialInk.getImageData(x,y,Math.floor(covered.width-6),Math.floor(covered.height-4));
  let painted;
  for (let index=0;index<pixels.data.length;index+=4) {
    if (!blue(...pixels.data.subarray(index,index+3))) continue;
    painted = {x:x+(index/4)%pixels.width,y:y+Math.floor(index/4/pixels.width)};
    break;
  }
  assert.ok(painted,'the screenshot shows B5 ink inside C5');
  await clickAt(call,painted);
  await until(()=>evaluate(ui(field)+'?.value === "C5"'),'clicking B5 ink in the neighbor still selects logical C5');
  assert.equal(await evaluate(ui(formulaValue)+'.value'),'');
  for (const [address, raw] of [['C6','STOP'],['C7','=""']]) {
    const cell = await cellRect(address);
    await clickAt(call,{x:cell.left+cell.width/2,y:cell.top+cell.height/2});
    await until(()=>evaluate(ui(field)+'?.value === '+JSON.stringify(address)), address+' intercepts its own pointer action');
    if (address==='C7') assert.equal(await evaluate(ui(formulaValue)+'.value'),raw);
  }
  await shot('checklist-xlsx-text-overflow');
  const start = await evaluate(ui(spill('B5')) + '.getBoundingClientRect().left');
  const frozen = await cellRect('B5');
  await evaluate(ui('.worksheet-scroll') + '.scrollLeft = 90');
  await until(() => evaluate(`Math.abs(${ui(spill('B5'))}.getBoundingClientRect().left - ${start - 90}) < 1
    && Math.abs(${ui(ref('B5'))}.getBoundingClientRect().left - ${frozen.left}) < 1`),
  'overflow follows the virtual pane under the frozen columns');
  const clipped = await evaluate(`(() => {
    const pane=${ui(spill('B5'))}.parentElement;
    return {edge:pane.getBoundingClientRect().left,clip:getComputedStyle(pane).overflow};
  })()`);
  assert.ok(Math.abs(clipped.edge-frozen.right)<1 && clipped.clip==='clip',
    'the overflow stays clipped at the actual frozen boundary');
  await evaluate(ui('.worksheet-scroll') + '.scrollLeft = 0');
  passed('XLSX-R032');

  await gridValue('Typography', 'B10', 'Hot / Cold');
  const wrapped = await lineText('B5');
  assert.ok(wrapped.length >= 2);
  assert.equal(wrapped.map(line => line.trim()).join(' '), 'Harbor clearance pending');
  assert.deepEqual(await lineText('C5'), ['Harbor', 'clearance']);
  assert.deepEqual(await lineText('D6'), ['Harbor', 'clearance']);
  assert.deepEqual(await lineText('B12'), ['Cold bay', 'HOT lane']);
  passed('XLSX-R033');
  assert.deepEqual(await lineText('D5'), ['Harbor clearance pending']);
  const scale = address => evaluate(`new DOMMatrixReadOnly(getComputedStyle(${ui(ref(address) + ' .worksheet-cell-text')}).transform).a`);
  assert.ok(await scale('D5') < 0.8);
  assert.equal(await scale('B6'), 1);
  assert.equal(await scale('D6'), 1);
  const shrinkBounds = await evaluate(ui(ref('D5') + ' .worksheet-cell-text') + '.getBoundingClientRect().toJSON()');
  assert.ok(shrinkBounds.right < (await cellRect('D5')).right);
  passed('XLSX-R034');
  const angle = address => evaluate(`(() => { const matrix = new DOMMatrixReadOnly(getComputedStyle(${ui(ref(address) + ' .worksheet-cell-text')}).transform);
    return Math.round(Math.atan2(matrix.b, matrix.a) * 180 / Math.PI); })()`);
  assert.deepEqual(await Promise.all(['B8', 'C8', 'D8', 'E8'].map(angle)), [-45, 45, -90, 90]);
  for (const address of ['B5','E8']) {
    const cell = await cellRect(address);
    await clickAt(call,{x:cell.left+cell.width/2,y:cell.top+cell.height/2});
    await until(()=>evaluate(ui(field)+'?.value === '+JSON.stringify(address)), address+' retains its logical hit bounds');
  }
  assert.deepEqual(await lineText('F8'), ['縦', 'A', 'B']);
  passed('XLSX-R035');
  const ruby = address => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(ref(address) + ' ruby')}), node => {
    const hint = node.querySelector('rt'), base = node.querySelector('.worksheet-cell-base');
    return [Number(node.dataset.start), Number(node.dataset.end), hint.textContent, base.textContent,
      hint.getBoundingClientRect().bottom <= base.getBoundingClientRect().top + 1];
  })`);
  assert.deepEqual(await ruby('C10'), [[0,2,'けんぴん','検品',true],[3,5,'きろく','記録',true]]);
  assert.deepEqual(await ruby('D10'), []);
  assert.deepEqual(await ruby('E10'), [[0,2,'とうきょう','東京',true],[3,4,'びん','便',true]]);
  assert.deepEqual(await ruby('F10'), []);
  assert.deepEqual(await ruby('B11'), [[1,3,'とうきょう','東京',true]]);
  await pressEnter(field, 'E10');
  assert.equal(await evaluate(ui(formulaValue) + '.value'), '東京 便');
  const typographyInk = await pixelImage();
  assert.ok(ink(typographyInk, await cellRect('B10'), red) >= 5);
  assert.ok(ink(typographyInk, await cellRect('B10'), blue) >= 5);
  await shot('checklist-xlsx-typography');
  passed('XLSX-R036');

  await gridValue('Fit audit', 'B7', '$3,298.40');
  await hit('edit the native text layout workbook', 'button.document-mode[aria-label="编辑"]');
  await hit('display worksheet Home commands', '[role=tab][aria-label="开始"]');
  const heading = (axis, index) => `.worksheet-${axis}-heads > [data-index="${index}"]`;
  const column = index => heading('column', index);
  const row = index => heading('row', index);
  const dimension = (selector, side) => evaluate(ui(selector) + '?.getBoundingClientRect().' + side);
  await until(() => evaluate(`Boolean(${ui('.worksheet-formula-editing')} && ${ui(column(3) + '[data-axis]')}
    && ${ui(row(10) + '[data-axis]')})`), 'fit audit headers are ready in editing mode');
  const widthB = await dimension(column(2), 'width');
  const widthC = await dimension(column(3), 'width');
  const row9 = await dimension(row(9), 'height');
  const row8 = await dimension(row(8), 'height');
  assert.ok(row8 > 28 && row9 > 60, JSON.stringify({ row8, row9 }));
  const id = await activeDocument();
  const state = () => host.runtime.dispatch('document.status', { id });
  await pressEnter(field, 'B5:C7');
  await until(() => evaluate(`Boolean(${ui(ref('C7') + '[aria-selected="true"]')})`), 'the selected rectangle includes B and C');
  await hit('open the worksheet AutoFit controls', '.office-ribbon-body button[aria-label="自动调整"]');
  await hit('measure the selected columns', '[role=menuitem][aria-label="按内容调整列宽"]');
  await until(async () => await dimension(column(2), 'width') > widthB + 20 && await dimension(column(3), 'width') < widthC - 20,
    'AutoFit grows the long column and shrinks the small column');
  assert.equal((await state()).cursor, 1);
  await pressEnter(field, 'F8:F10');
  await until(() => evaluate(`Boolean(${ui(ref('F10') + '[aria-selected="true"]')})`), 'the selected rectangle includes rows 8 through 10');
  await evaluate(`${ui(row(8))}.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true }))`);
  await hit('measure the selected rows from their header', '[role=menuitem][aria-label="按内容调整行高"]');
  await until(async () => await dimension(row(9), 'height') < row9 - 25, 'AutoFit shrinks excess row height');
  assert.equal((await state()).cursor, 2);
  assert.deepEqual(await lineText('F10'), ['North', 'East', 'South']);
  await hit('undo worksheet AutoFit row heights', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async () => Math.abs(await dimension(row(9), 'height') - row9) < 1, 'undo restores the fixed row height');
  await hit('redo worksheet AutoFit row heights', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(async () => await dimension(row(9), 'height') < row9 - 25, 'redo restores the measured row height');
  await saveDocument();
  const saved = readFileSync(join(project, name));
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const reopen = createXlsxDocumentSession(name, saved);
  const fit = [...reopen.ast().worksheets.values()][2];
  assert.ok(fit.columnRanges.find(record => record.min === 2).width > 10);
  assert.ok(fit.columnRanges.find(record => record.min === 3).width < 22);
  assert.ok(fit.rows.find(record => record.index === 9).height < 30);
  assert.equal(fit.cells.find(record => record.reference === 'B7').content.value, 3298.4);
  await hit('switch the fitted sheet to read-only', 'button.document-mode[aria-label="只读"]');
  await hit('open the fitted sheet print preview', '.document-reading-controls button[aria-label="打印预览"]');
  await until(() => evaluate(`Boolean(${ui('.sheet-paper-grid td[title="F10"] .worksheet-cell-line:nth-child(3)')})`),
    'print preview uses the saved row and column geometry');
  const visibleOnPaper = await evaluate(`(() => {
    const cell = address => document.querySelector('.sheet-paper-grid td[title="' + address + '"] .worksheet-cell-content');
    const text = (address, selector) => cell(address).querySelector(selector).getBoundingClientRect();
    const wide = cell('B6').getBoundingClientRect();
    const tall = cell('F10').getBoundingClientRect();
    return [
      text('B6', '.worksheet-cell-base').right - wide.right,
      text('F10', '.worksheet-cell-line:last-child').bottom - tall.bottom,
      new DOMMatrixReadOnly(getComputedStyle(cell('B6').firstElementChild).transform).a,
    ];
  })()`);
  assert.ok(visibleOnPaper[0] <= 1 && visibleOnPaper[1] <= 1 && visibleOnPaper[2] < 1, JSON.stringify(visibleOnPaper));
  if (process.env.MOKREW_TEST_SCREENSHOTS) writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS, 'xlsx-27-desktop-saved.xlsx'), saved);
  await shot('checklist-xlsx-auto-fit-print');
  passed('XLSX-E125', 'XLSX-E126');
  console.log('XLSX-005: native overflow ink, occupied and formula-blank neighbors, wrapped and rotated cells retain logical pointer targets.');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkXlsxVisualDirection({ call, evaluate, gridValue, hit, mouseClick, openOffice, passed, pressEnter, resize, shot, toggleMax, ui, until, valueOf }) {
  const canonical = 'xlsx-28-rtl-worksheet-and-split-view.xlsx';
  const control = 'comparison-28-rtl-worksheet-and-split-view.xlsx';
  const field = '.worksheet-formula > input:first-child';
  const bar = '.worksheet-formula-input';
  const grid = '.worksheet-grid';
  const scroll = '.worksheet-scroll';
  const td = address => `td[data-cell="${address}"]`;
  const visible = (pane, address) => pane + ' ' + td(address);
  const rect = selector => evaluate(ui(selector) + '?.getBoundingClientRect().toJSON()');
  const go = async (reference, active) => {
    await pressEnter(field, reference);
    await until(() => evaluate(`Boolean(${ui(td(active) + '.worksheet-active-cell')})`), 'grid selects ' + reference);
  };
  const setScroll = (selector, axis, value) => evaluate(ui(selector) + '.' + axis + ' = ' + value);
  const pressArrow = key => press(call,key,key==='ArrowLeft'?37:39);
  await resize(1536, 960);
  await openOffice(canonical, grid);
  await gridValue('East Locks', 'A5', 'ORDER-A');
  await gridValue('East Locks', 'E5', 'ORDER-E');
  assert.equal(await evaluate(ui(grid) + '.dir'), 'rtl');
  assert.ok((await rect(td('A5'))).left > (await rect(td('B5'))).left);
  assert.ok((await rect('.worksheet-row-heads')).left >= (await rect(td('A5'))).right - 1);
  for (const [column, address] of [[1,'A5'],[2,'B5'],[3,'C5'],[4,'D5']]) {
    const header = await rect(`.worksheet-column-heads > [data-index="${column}"]`);
    assert.ok(Math.abs(header.right - (await rect(td(address))).right) < 2);
  }
  const frozenA = await rect(td('A2'));
  const movingE = await rect(td('E5'));
  await setScroll(scroll, 'scrollLeft', -85);
  await until(() => evaluate(`Math.abs(${ui(td('A2'))}.getBoundingClientRect().right - ${frozenA.right}) < 2
    && Math.abs(${ui(td('E5'))}.getBoundingClientRect().right - ${movingE.right + 85}) < 2`), 'RTL pins A/B to the right while the moving body travels right');
  await setScroll(scroll, 'scrollTop', 45);
  await until(() => evaluate(`Math.abs(${ui(td('A2'))}.getBoundingClientRect().top - ${frozenA.top}) < 2`), 'RTL keeps the native frozen rows at the top');
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(td('B3'))}).length`), 1);
  assert.equal(await evaluate(ui(td('B3')) + '.textContent'), 'GATE REVIEW B3');
  await setScroll(scroll, 'scrollLeft', 0);
  await setScroll(scroll, 'scrollTop', 0);
  await go('E9', 'E9');
  assert.equal(await evaluate(ui(bar) + '.value'), '=B8+C8*2');
  await pressArrow('ArrowLeft');
  assert.equal(await evaluate(ui(field) + '.value'), 'F9');
  await pressArrow('ArrowRight');
  assert.equal(await evaluate(ui(field) + '.value'), 'E9');
  await go('EastConnector', 'E9');
  assert.equal(await evaluate(ui(field) + '.value'), 'C7:E9');
  await hit('edit the RTL workbook for formula pointing', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate(`Boolean(${ui('.worksheet-formula-editing')} && ${ui(td('C8'))})`), 'editable RTL grid is loaded');
  const zoom = '.sheet-status-tools input[data-zoom]';
  await valueOf(zoom,'125%');
  await until(() => evaluate(`getComputedStyle(${ui(grid)}).zoom === '1.25'`),'the native RTL grid zooms to 125%');
  await go('B5','B5');
  for (const [address, side] of [['B5','left'],['C5','right']]) {
    const bounds = await rect(td(address));
    await clickAt(call,{x:side==='left'?bounds.left+1.5:bounds.right-1.5,y:bounds.top+bounds.height/2});
    await until(()=>evaluate(ui(field)+'?.value === '+JSON.stringify(address)),address+' is hit on its side of the RTL freeze line');
  }
  const merged = await rect(td('B3'));
  await clickAt(call,{x:merged.left+2,y:merged.bottom-2});
  await until(()=>evaluate(ui(field)+'?.value === "B3"'),'the visible extent of the RTL merge hits B3');
  await press(call,'F2',113);
  await until(()=>evaluate(ui('.worksheet-editing .worksheet-cell-input')+'?.value === "GATE REVIEW B3"'),
    'an actual F2 opens the merged RTL caret at its source');
  await shot('xlsx-visual-033-rtl-frozen-merge-editor');
  await press(call,'Escape',27);
  await go('C8:D9','D9');
  const fill = '.worksheet-fill-handle:not([hidden])';
  await until(()=>evaluate('Boolean('+ui(fill)+')'),'the RTL range has one live fill handle');
  const corner = await rect(fill), end = await rect(td('D9'));
  assert.ok(Math.abs(corner.x+corner.width/2-end.left)<1 && Math.abs(corner.y+corner.height/2-end.bottom)<1);
  assert.ok(Math.abs(corner.width-14)<1);
  await shot('xlsx-visual-054-rtl-fill-corner');
  for (const [key,code,modifiers,target] of [
    ['Tab',9,0,'C8'],['Tab',9,0,'D8'],['Enter',13,0,'D9'],['Enter',13,8,'D8'],['Tab',9,8,'C8'],
  ]) {
    await press(call,key,code,modifiers);
    await until(()=>evaluate(`Boolean(${ui(td(target)+'.worksheet-active-cell')}) && ${ui(field)}.value === 'C8:D9'`),
      key+' follows the RTL range reading order, keeping its logical bounds');
  }
  await valueOf(zoom,'100%');
  await go('E9', 'E9');
  await evaluate(`${ui(bar)}.focus(); ${ui(bar)}.value = '='; ${ui(bar)}.setSelectionRange(1,1)`);
  await mouseClick(td('C8'));
  assert.equal(await evaluate(ui(bar) + '.value'), '=C8');
  await press(call,'Escape',27);
  await press(call,'Escape',27);
  assert.equal(await evaluate(ui(bar) + '.value'), '=B8+C8*2');
  await hit('return the RTL workbook to read mode', 'button.document-mode[aria-label="只读"]');
  await until(() => evaluate(`Boolean(${ui('.worksheet-formula:not(.worksheet-formula-editing)')} && ${ui(td('H6'))}
    && ${ui(td('B6'))})`), 'the read-only RTL grid has repainted both sides');
  await gridValue('East Locks', 'A6', 'ميناء ٤٢ / Dock A6');
  await gridValue('East Locks', 'H6', 'PIN-LEFT-H6');
  const block = address => td(address) + ' .worksheet-cell-text';
  assert.equal(await evaluate(`getComputedStyle(${ui(block('A6'))}).direction`), 'rtl');
  assert.equal(await evaluate(`getComputedStyle(${ui(block('E6'))}).direction`), 'rtl');
  assert.ok((await rect(td('B6'))).right - (await rect(block('B6'))).right < 6);
  assert.ok((await rect(block('H6'))).left - (await rect(td('H6'))).left < 6);
  await shot('checklist-xlsx-rtl-grid');
  await resize(1050, 850);
  await go('K32', 'K32');
  await gridValue('East Locks', 'K32', 'NAV TARGET K32');
  const target = await rect(td('K32'));
  const frame = await rect(scroll);
  assert.ok(target.left >= frame.left - 1 && target.right <= frame.right - 40);
  await gridValue('West Locks', 'E10', '37');
  assert.equal(await evaluate(ui(grid) + '.dir'), 'ltr');
  assert.ok((await rect(td('A5'))).left < (await rect(td('B5'))).left);
  assert.ok((await rect('.worksheet-row-heads')).right <= (await rect(td('A5'))).left + 1);
  await go('E10', 'E10');
  assert.equal(await evaluate(ui(bar) + '.value'), "='East Locks'!E9+1");
  await gridValue('East Locks', 'K32', 'NAV TARGET K32');
  assert.equal(await evaluate(ui(field) + '.value'), 'K32');
  await resize(1536, 960);
  await hit('show paper for the RTL worksheet', '.document-reading-controls button[aria-label="打印预览"]');
  await until(() => evaluate(`Boolean(${ui('.sheet-paper-grid td[title="A5"]')})`), 'RTL print surface');
  const order = () => evaluate(`Array.from(document.querySelectorAll('.sheet-paper-grid thead th'))
    .sort((a,b) => a.getBoundingClientRect().left-b.getBoundingClientRect().left).map(cell=>cell.textContent)`);
  assert.deepEqual(await order(), ['H','G','F','E','D','C','B','A','']);
  assert.ok((await rect('.sheet-paper-grid td[title="A5"]')).left > (await rect('.sheet-paper-grid td[title="H5"]')).left);
  assert.ok((await rect('.sheet-paper-grid tr:nth-child(5) th')).left > (await rect('.sheet-paper-grid td[title="A5"]')).left);
  assert.equal(await evaluate(ui('.sheet-paper-grid td[title="B3"]') + '.textContent'), 'GATE REVIEW B3');
  await shot('checklist-xlsx-rtl-paper');
  await hit('show grid after checking paper direction', '.document-reading-controls button[aria-label="工作表网格"]');
  passed('XLSX-R011');

  const roles = ['topLeft','topRight','bottomLeft','bottomRight'];
  const pane = role => `.worksheet-pane[data-pane="${role}"]`;
  const scroller = role => pane(role) + ' ' + scroll;
  const offsets = () => evaluate(`[${roles.map(role => ui(scroller(role))).join(',')}].map(node=>[node.scrollLeft,node.scrollTop])`);
  const leading = () => evaluate(`[${roles.map(role => ui(pane(role))).join(',')}].map((node,index) => {
    const box = node.getBoundingClientRect();
    const rows = node.querySelector('.worksheet-row-heads:not([hidden])');
    const columns = node.querySelector('.worksheet-column-heads:not([hidden])');
    const x = (rows?.getBoundingClientRect().right ?? box.left)+2;
    const y = (columns?.getBoundingClientRect().bottom ?? box.top)+2;
    return document.elementFromPoint(x,y)?.closest('td[data-cell]')?.dataset.cell;
  })`);
  const readySplit = async (expected, active, size) => {
    await gridValue('Split Log', expected[3]);
    try {
      await until(async () => JSON.stringify(await leading()) === JSON.stringify(expected), 'split leading cells ' + expected.join(' / '));
    } catch (error) {
      throw new Error(error.message+' · '+JSON.stringify({actual:await leading(),offsets:await offsets()}),{cause:error});
    }
    assert.equal(await evaluate(ui(pane(active) + '[data-active-pane]') + '?.dataset.pane'), active);
    const box = await rect(pane('topLeft'));
    assert.ok(Math.abs(box.width - size[0]) < 2 && Math.abs(box.height - size[1]) < 2, JSON.stringify(box));
  };
  await readySplit(['C7','H7','C27','H27'], 'bottomRight', [264,206]);
  assert.equal(await evaluate(ui(field) + '.value'), 'J31');
  assert.equal(await evaluate(ui(visible(pane('bottomRight'), 'J31') + '.worksheet-active-cell') + '.textContent'), 'S-J31');
  const baseline = await offsets();
  const point = await rect(scroller('bottomRight'));
  await call('Input.dispatchMouseEvent', {
    type:'mouseWheel', x:point.left+100, y:point.top+70, deltaX:0, deltaY:120,
  });
  await until(async () => {
    const now = await offsets();
    return now[2][1] > baseline[2][1] && now[2][1] === now[3][1] && now[0][1] === baseline[0][1] && now[1][1] === baseline[1][1];
  }, 'lower split scrolls vertically independently of the upper band');
  const upper = await rect(scroller('topLeft'));
  await call('Input.dispatchMouseEvent', {
    type:'mouseWheel', x:upper.left+100, y:upper.top+70, deltaX:125, deltaY:80,
  });
  await until(async () => {
    const now = await offsets();
    return now[0][0] > baseline[0][0] && now[0][0] === now[2][0]
      && now[0][1] > baseline[0][1] && now[0][1] === now[1][1]
      && now[1][0] === baseline[1][0] && now[3][0] === baseline[3][0]
      && now[3][1] > baseline[3][1] && now[3][1] === now[2][1];
  }, 'upper/left split scrolls without changing the opposite axes');
  const moved = await offsets();
  await gridValue('West Locks', 'A5', 'ORDER-A');
  await gridValue('Split Log', 'J31', 'S-J31');
  assert.deepEqual(await offsets(), moved);
  await shot('checklist-xlsx-split-positions');
  await toggleMax(false);
  await openOffice(control, grid);
  await gridValue('East Locks', 'A5', 'ORDER-A');
  assert.ok((await rect(td('A5'))).left < (await rect(td('B5'))).left);
  await readySplit(['E12','J12','E31','J31'], 'topRight', [212,246]);
  await shot('checklist-xlsx-split-differential');
  passed('XLSX-R007');
  console.log('XLSX-001 XLSX-006 XLSX-023 XLSX-033: RTL frozen-edge and merged-cell hits, keyboard movement and in-cell editing at a scaled viewport checked.');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkXlsxVisualGridlines({ activeDocument, evaluate, hit, host, mouseClick, openOffice, pressEnter,
  project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until }) {
  const [filename] = xlsxVisualGridlinesFixtures;
  const grid = '.worksheet-grid:not([hidden])';
  const field = '.worksheet-formula > input:first-child';
  const cell = ref => grid+' td[data-cell='+JSON.stringify(ref)+']';
  const ribbon = caption => '.document-ribbon button[aria-label='+JSON.stringify(caption)+']:not(:disabled)';
  const read = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const visibility = visible => until(()=>evaluate(ui(grid)+'?.dataset.gridlines === '+JSON.stringify(String(visible))),
    'the actual gridline setting is '+visible);
  const edges = (ref,side) => evaluate(`(() => {
    const cell=${ui(cell(ref))};
    const style=getComputedStyle(cell);
    return [style.border${side}Width,style.border${side}Color,cell.style.border${side}Width,style.border${side}Style];
  })()`);
  const authored = async () => {
    // Medium2 has an outer frame and horizontal rules, with no inner vertical rule.
    for (const [ref,side] of [['A3','Left'],['A3','Top'],['A3','Bottom'],['F3','Right']]) {
      const [width,color,authored,style]=await edges(ref,side);
      assert.deepEqual([authored,style,color],['1px','solid','rgb(70, 177, 225)'],ref+' '+side);
      assert.ok(parseFloat(width)>0);
    }
    assert.equal((await edges('A3','Right'))[1],'rgba(0, 0, 0, 0)');
    assert.equal((await edges('B3','Left'))[0],'0px');
    assert.equal((await edges('A4','Top'))[0],'0px');
  };
  const path = join(project,filename);
  const before = unzipSync(readFileSync(path));
  await resize(1620,980);
  await openOffice(filename,grid);
  await visibility(false);
  await authored();
  await pressEnter(field,'G6');
  await until(()=>evaluate('Boolean('+ui(cell('G6'))+')'),'the worksheet shows the unfilled cell beside the native table');
  assert.equal((await edges('G6','Right'))[1],'rgba(0, 0, 0, 0)');
  await mouseClick(cell('G6'));
  await until(()=>evaluate(ui(field)+'?.value === "G6"'),'gridlines off leaves G6 hittable');
  await hit('enable the worksheet editor','.document-mode[aria-label="编辑"]');
  await hit('open the worksheet View tab','[role=tab][aria-label="视图"]');
  const revision = (await read()).cursor;
  await hit('show the standard gridlines',ribbon('网格线'));
  await visibility(true);
  await authored();
  assert.notEqual((await edges('G6','Right'))[1],'rgba(0, 0, 0, 0)');
  const title = await evaluate(ui(cell('A1'))+'.hasAttribute("data-cell-fill")');
  assert.equal(title,true);
  assert.equal((await edges('A1','Bottom'))[1],'rgba(0, 0, 0, 0)');
  await mouseClick(cell('G6'));
  await until(()=>evaluate(ui(cell('G6'))+'?.classList.contains("worksheet-active-cell")'),'the active edge remains independent of the grid');
  await shot('xlsx-visual-003-native-borders-gridlines-on');
  assert.equal((await read()).cursor,revision+1);
  await hit('undo the gridline setting','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await visibility(false);
  await authored();
  await hit('redo the gridline setting','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await visibility(true);
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(saved['xl/styles.xml'],before['xl/styles.xml']);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-003-authored-borders-reopened.xlsx'));
  await reopenSavedOffice(filename,grid);
  await visibility(true);
  await pressEnter(field,'A3');
  await until(()=>evaluate(`Boolean(${ui(cell('A3'))} && ${ui(cell('B3'))} && ${ui(cell('A4'))})`),'the authored shared boundaries are visible after reopen');
  await authored();
  await pressEnter(field,'G6');
  await until(()=>evaluate('Boolean('+ui(cell('G6'))+')'),'the unfilled cell beside the table is visible after reopen');
  await mouseClick(cell('G6'));
  await until(()=>evaluate(ui(field)+'?.value === "G6"'),'the reopened grid still hits the same cell');
  await shot('xlsx-visual-003-native-borders-reopened');
  console.log('XLSX-003: independent gridlines, fill, authored shared borders, selection, history and file round-trip checked.');
}

export async function checkXlsxVisualDimensions({ activeDocument, call, evaluate, gridValue, hit, host, mouseClick, mousePoint, openOffice, passed, pressEnter, project, reopenSavedOffice, resize, savedChecklistSamples, saveDocument, shot, toggleMax, ui, until, valueOf }) {
  const name = 'xlsx-24-axis-geometry-and-visibility.xlsx';
  const grid = '.worksheet-grid';
  const field = '.worksheet-formula > input:first-child';
  const col = index => `.worksheet-column-heads > [data-index="${index}"]`;
  const row = index => `.worksheet-row-heads > [data-index="${index}"]`;
  const square = address => `td[data-cell="${address}"]`;
  const rectangle = selector => evaluate(`(() => {
    const target = ${ui(selector)};
    const box = target?.getBoundingClientRect();
    return box && { width: box.width, height: box.height };
  })()`);
  const measured = async (selector, axis, expected) => until(async () => {
    const extent = (await rectangle(selector))?.[axis];
    return extent !== undefined && Math.abs(extent - expected) < 1;
  }, `${selector} is ${expected}px along its ${axis}`);
  const open = file => openOffice(file, grid);
  const go = async (selection, active = selection) => {
    await pressEnter(field, selection);
    await until(() => evaluate(`${ui(field)}?.value === ${JSON.stringify(active)} &&
      ${ui(field)}?.getAttribute("aria-description") === ${JSON.stringify(selection)} &&
      ${ui('.worksheet-active-cell')}?.dataset.cell === ${JSON.stringify(active)}`), 'worksheet selects ' + selection);
  };
  const saveGeometry = async () => {
    await evaluate(`${ui(grid)}.setAttribute('data-checklist-before-save', '')`);
    await saveDocument();
    await until(() => evaluate(`Boolean(${ui(grid + ':not([data-checklist-before-save]) ' + square('B5'))})`),
      'the saved worksheet remounts and paints its updated grid');
  };
  const pointerAt = selector => until(() => mousePoint(selector), 'pointer can reach ' + selector);
  await resize(1536, 960);
  await open('xlsx-24b-axis-geometry-arial.xlsx');
  await gridValue('Measurements', 'B5', '81');
  await measured(col(2), 'width', 100);
  await measured(square('B5'), 'width', 100);
  await toggleMax(false);
  await open(name);
  await gridValue('Measurements', 'B5', '81');
  await measured(col(2), 'width', 175);
  await measured(col(3), 'width', 175);
  await measured(square('B5'), 'width', 175);
  await measured(col(6), 'width', 157);
  passed('XLSX-R029');
  await measured(square('B5'), 'height', 43);
  await measured(square('B7'), 'height', 24);
  await measured(square('B8'), 'height', 17);
  assert.equal(await evaluate(`Boolean(${ui(row(6))} || ${ui(col(4))} || ${ui(square('D6'))})`), false);
  passed('XLSX-R030');

  await hit('enable workbook geometry edits', 'button.document-mode[aria-label="编辑"]');
  const status = async () => host.runtime.dispatch('document.status', { id:await activeDocument() });
  await hit('show the workbook view ribbon', '[role=tab][aria-label="视图"]');
  const zoom = '.zoom-controls input[data-zoom]';
  await until(() => evaluate(`Boolean(${ui(zoom)})`), 'the zoom control is available');
  await valueOf(zoom, '125%');
  await until(() => evaluate(`${ui(grid)}.style.zoom === '1.25'`), 'grid zoom is set to 125 percent');
  await go('B5:C5', 'B5');
  const guide = '.worksheet-resize-guide:not([hidden])';
  const handle = await evaluate(`(() => {
    const header = ${ui(col(2))};
    const h = header.getBoundingClientRect();
    const y = h.top+h.height/2;
    const grip = header.querySelector('.worksheet-heading-resize').getBoundingClientRect();
    const hits = [-5.2,-3.2,3.2,5.2].map(offset => {
      const target = document.elementFromPoint(h.right+offset,y);
      return [getComputedStyle(target).cursor,target.closest('[data-index]')?.dataset.index];
    });
    return {hits,width:grip.width,center:(grip.left+grip.right)/2-h.right};
  })()`);
  assert.ok(Math.abs(handle.width-8)<1 && Math.abs(handle.center)<1,JSON.stringify(handle));
  assert.deepEqual(handle.hits,[['s-resize','2'],['col-resize','2'],['col-resize','2'],['s-resize','3']]);
  await shot('xlsx-visual-070-zoomed-column-boundary');
  const moveHandle = async (header, x, y, cancel = false, hides = false) => {
    const at = await until(()=>evaluate(`(() => {
      const target = ${ui(header+' .worksheet-heading-resize')};
      if (!target) return;
      const box = target.getBoundingClientRect();
      for (const fraction of [.5,.25,.75,.08,.92]) {
        const x = box.left+box.width/2, y = box.top+box.height*fraction;
        if (target.contains(document.elementFromPoint(x,y))) return {x,y};
      }
    })()`),'the exposed side of '+header+' receives the pointer');
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1 });
    const readout = await evaluate(ui(guide+' output')+'?.value');
    assert.match(readout, y ? /磅$/u : /字符$/u, 'pressing shows the original dimension and its unit');
    const position = { x: at.x + x, y: at.y + y };
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...position, button: 'left', buttons: 1 });
    await until(() => evaluate(`Boolean(${ui(guide)})`), 'dragging an axis shows the live guide');
    if (hides) await until(()=>evaluate(ui(guide+' output')+'?.value.includes("隐藏")'),'the zero-size drag previews hiding the selected column');
    if (cancel) {
      await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      await until(() => evaluate(`!${ui(guide)}`), 'Escape cancels resize and clears the guide');
    }
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...position, button: 'left', buttons: 0, clickCount: 1 });
    await until(() => evaluate(`!${ui(guide)}`), 'the temporary resize guide is removed');
  };
  const original = await status();
  await moveHandle(col(2), 52.5, 0);
  await measured(col(2), 'width', 217 * 1.25);
  await measured(col(3), 'width', 175 * 1.25);
  await measured(square('B5'), 'width', 217 * 1.25);
  assert.equal((await status()).cursor, original.cursor + 1);
  await go('B5:C5', 'B5');
  await hit('undo one native column resize', 'button[aria-label="撤销"]:not(:disabled)');
  await measured(col(2), 'width', 175 * 1.25);
  assert.equal((await status()).dirty, false);
  await hit('redo one native column resize', 'button[aria-label="重做"]:not(:disabled)');
  await measured(col(2), 'width', 217 * 1.25);
  assert.equal(await evaluate(`${ui(field)}.value`), 'B5:C5');
  await saveGeometry();
  passed('XLSX-E123');

  await moveHandle(row(5), 0, 30, true);
  assert.equal((await status()).dirty, false);
  await measured(square('B5'), 'height', 43 * 1.25);
  await moveHandle(row(5), 0, 30);
  await measured(row(5), 'height', 67 * 1.25);
  await measured(square('B5'), 'height', 67 * 1.25);
  await measured(square('B8'), 'height', 17 * 1.25);
  assert.equal(await evaluate(`${ui(field)}.value`), 'B5');
  assert.equal(await evaluate(`${ui(field)}.getAttribute("aria-description")`), 'B5:C5');
  await saveGeometry();
  passed('XLSX-E124');

  const visibility = async label => {
    await hit('show spreadsheet cell ribbon', '[role=tab][aria-label="开始"]');
    await hit('open row and column visibility commands', 'button[aria-label="行列可见性"]');
    await hit(label, `[role=menuitem][aria-label="${label}"]`);
  };
  const at = await pointerAt(row(7));
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'right', buttons: 0, clickCount: 1 });
  await hit('hide via the row heading context menu', '[role=menuitem][aria-label="隐藏行"]');
  await until(() => evaluate(`!${ui(row(7))} && !${ui(square('B7'))}`), 'row 7 no longer occupies the grid');
  await go('C5');
  const priorWidth = (await rectangle(col(3))).width;
  await moveHandle(col(3),1-priorWidth,0,false,true);
  await until(() => evaluate(`!${ui(col(3))} && !${ui(square('C5'))}`), 'column C no longer occupies the grid');
  await hit('undo dragging the column below the hide threshold','button[aria-label="撤销"]:not(:disabled)');
  await measured(col(3),'width',priorWidth);
  await hit('redo the column hide','button[aria-label="重做"]:not(:disabled)');
  await until(() => evaluate(`!${ui(col(3))} && !${ui(square('C5'))}`), 'redo hides precisely the same native column');
  await saveGeometry();
  const hiddenFile = readFileSync(join(project, name));
  const reopened = async () => {
    await reopenSavedOffice(name,grid);
    const id = await activeDocument();
    const view = async params => (await host.runtime.dispatch('document.preview', { id, ...params })).content;
    const sheets = (await view({ view: 'workbench' })).workbook.sheets;
    const measured = (await view({ view: 'grid', sheet: sheets[0].id, rowStart: 5, rowCount: 3, columnStart: 2, columnCount: 3 })).rows.flatMap(row => row.cells);
    const audit = (await view({ view: 'grid', sheet: sheets[1].id, rowStart: 5, rowCount: 1, columnStart: 2, columnCount: 1 })).rows[0].cells[0];
    assert.equal(measured.find(cell => cell.ref === 'D6').value, '135');
    assert.equal(audit.formulaBarValue, '=Measurements!D6');
    assert.equal(audit.value, '135');
    return sheets[0].layout;
  };
  const hidden = await reopened();
  assert.ok(hidden.rows.find(row => row.row === 7).hidden);
  assert.ok(hidden.columns.find(col => col.min <= 3 && col.max >= 3).hidden);
  passed('XLSX-E127');
  await hit('reenter edit mode after reopening hidden dimensions','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'editable worksheet is back');
  await hit('reveal the adjacent hidden columns with the heading marker', '.worksheet-column-heads .worksheet-hidden-axis[data-first="3"][data-last="4"]');
  await gridValue('Measurements', 'D5', '40');
  await measured(col(4), 'width', 276 * 1.25);
  await pressEnter(field, 'A6:A7');
  await until(() => evaluate(`${ui(field)}?.value === 'A6' && ${ui(field)}?.getAttribute('aria-description') === 'A6:A7'`), 'the hidden row range is selected by address');
  await visibility('取消隐藏所选行');
  await gridValue('Measurements', 'D6', '135');
  await measured(row(6), 'height', 50 * 1.25);
  await saveGeometry();
  const saved = readFileSync(join(project, name));
  const restored = await reopened();
  assert.deepEqual(restored.rows.filter(row => [5, 6].includes(row.row)).map(row => [row.height, row.hidden]), [[50.25, false], [37.5, false]]);
  assert.deepEqual(restored.columns.filter(col => col.min >= 2 && col.min <= 4).map(col => [col.width, Boolean(col.hidden)]),
    [[15.46484375, false], [12.5, false], [19.75, false]]);
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples, 'checklist-xlsx-axis-hidden.xlsx'), hiddenFile);
    writeFileSync(join(savedChecklistSamples, 'checklist-xlsx-axis-restored.xlsx'), saved);
  }
  passed('XLSX-E128');
  console.log('XLSX-007 XLSX-070 XLSX-071 XLSX-072: hidden axes, screen-size hover, physical threshold, Escape, native dimensions and reopening checked.');
  await shot('checklist-xlsx-axis-geometry');
  await gridValue('Outline','A6','Outer scope');
  await go('A6');
  await press(call,'ArrowDown',40);
  await until(()=>evaluate(ui(field)+'?.value === "A10"'),'keyboard skips the manually hidden and collapsed rows');
  assert.equal(await evaluate('Boolean('+[7,8,9].map(index=>ui(row(index))).join(' || ')+')'),false);
  await hit('enter the Outline sheet editor','button.document-mode[aria-label="编辑"]');
  const outline = title => '.worksheet-outline-control[aria-label='+JSON.stringify(title)+']';
  await hit('expand the authored nested row group',outline('展开行组 8:9')+':not(:disabled)');
  await gridValue('Outline','A8','Detail B');
  await hit('undo the outline expansion','button[aria-label="撤销"]:not(:disabled)');
  await until(()=>evaluate('!'+ui(row(8))),'undo restores the nested hidden row');
  await hit('redo the outline expansion','button[aria-label="重做"]:not(:disabled)');
  await gridValue('Outline','A9','Detail C');
  await hit('expand the outer column group',outline('展开列组 B:D')+':not(:disabled)');
  await gridValue('Outline','B10','63');
  await hit('expand the inner column group',outline('展开列组 C:D')+':not(:disabled)');
  await until(()=>evaluate('Boolean('+ui(col(3))+' && '+ui(col(4))+')'),'both nested columns receive their actual heading geometry');
  const level = (axis,depth)=>outline((axis==='row'?'行':'列')+'大纲级别 '+depth);
  const levelButton = async (axis,depth)=>{
    const selector = level(axis,depth);
    await until(()=>evaluate('Boolean('+ui(selector+':not(:disabled)')+')'),'outline level '+axis+' '+depth+' is available');
    await mouseClick(selector);
  };
  const displayed = (axis,depth)=>until(()=>evaluate(ui(level(axis,depth))+'?.getAttribute("aria-pressed") === "true"'),
    'the native outline shows level '+axis+' '+depth);
  const visibleBands = async (rows,columns)=>{
    const terms = [
      ...[6,7,8,9].map(index=> (rows.includes(index)?'':'!')+ui(row(index))),
      ...[2,3,4].map(index=> (columns.includes(index)?'':'!')+ui(col(index))),
    ];
    await until(()=>evaluate('Boolean('+terms.join(' && ')+')'),'outline rows '+rows+' and columns '+columns+' match their native levels');
  };
  await displayed('row',3);
  await displayed('column',3);
  for (const axis of ['row','column']) {
    const line = '.worksheet-outline[data-outline-axis='+JSON.stringify(axis)+'] .worksheet-outline-connection';
    await until(()=>evaluate('Boolean('+ui(line)+')'),'expanded '+axis+' groups have their own connection lines');
    const sizes = await evaluate(`(() => {
      const gutter=${ui(level(axis,1))}.getBoundingClientRect();
      const heading=${ui(axis==='row'?row(6):col(2))}.getBoundingClientRect();
      return [gutter.right<=heading.left,gutter.bottom<=heading.top];
    })()`);
    assert.ok(sizes[axis==='row'?0:1],axis+' level buttons stay outside the title area');
  }
  await go('A8');
  const preOutline = await status();
  await levelButton('row',1);
  await displayed('row',1);
  await visibleBands([],[2,3,4]);
  await until(()=>evaluate(ui('.worksheet-active-cell')+'?.dataset.cell === "A10"'),'a collapsed detail focuses its visible summary');
  assert.equal((await status()).cursor,preOutline.cursor+1);
  await hit('undo choosing the most collapsed row level','button[aria-label="撤销"]:not(:disabled)');
  await visibleBands([6,8,9],[2,3,4]);
  await hit('redo choosing the most collapsed row level','button[aria-label="重做"]:not(:disabled)');
  await visibleBands([],[2,3,4]);
  await levelButton('column',1);
  await displayed('column',1);
  await visibleBands([],[]);
  await go('A5:A10','A5');
  await hit('open the current worksheet selection commands','.worksheet-display');
  await hit('show selection criteria','[role=menuitem][aria-label="定位条件"]');
  await hit('select only the outline-visible worksheet cells','[role=menuitem][aria-label="仅选可见单元格"]');
  await until(()=>evaluate(ui('.worksheet-formula > input:first-child')+'?.getAttribute("aria-description") === "A5,A10"'),
    'collapsed outline rows are excluded from the actual logical selection');
  await shot('xlsx-visual-015-collapsed-levels');
  await saveDocument();
  await reopenSavedOffice(name,grid);
  await gridValue('Outline','A10');
  await displayed('row',1);
  await displayed('column',1);
  await visibleBands([],[]);
  await hit('enable edits after opening the collapsed workbooks','button.document-mode[aria-label="编辑"]');
  await levelButton('row',2);
  await displayed('row',2);
  await levelButton('column',2);
  await displayed('column',2);
  await visibleBands([6],[2]);
  await levelButton('row',3);
  await displayed('row',3);
  await levelButton('column',3);
  await displayed('column',3);
  await visibleBands([6,8,9],[2,3,4]);
  await gridValue('Outline','A8','Detail B');
  await gridValue('Outline','B10','63');
  await shot('xlsx-visual-015-expanded-levels');
  console.log('XLSX-015: separate outline lanes, nested hit targets, single-step level change, reopened levels, manual row 7 and active summary verified.');
  console.log('XLSX-031: Go To Special omits the actual collapsed outline rows and preserves the visible summary.');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'xlsx-visual-007-native-outline-reopened.xlsx'));
  await reopenSavedOffice(name,grid);
  await gridValue('Outline','A8','Detail B');
  await gridValue('Outline','B10','63');
  await until(()=>evaluate('Boolean('+ui(col(3))+' && '+ui(row(9))+')'),'the expanded grouped headings are still visible after reopening');
  await shot('xlsx-visual-007-reopened-native-outline');
  await gridValue('Measurements','B5','81');
  await hit('open the saved frozen-measurement editor','button.document-mode[aria-label="编辑"]');
  await go('B5');
  const wide = (await until(()=>rectangle(col(2)),'the editable column headings have rendered')).width;
  await moveHandle(col(2),5-wide,0);
  await measured(col(2),'width',5);
  const enclosingGrips = await evaluate(`(() => {
    const narrow = ${ui(col(2))}.getBoundingClientRect();
    const y = narrow.top+narrow.height/2;
    return [narrow.left+.8,narrow.right-.8].map(x=>{
      const target=document.elementFromPoint(x,y);
      return [target.closest('[data-index]')?.dataset.index,getComputedStyle(target).cursor];
    });
  })()`);
  assert.deepEqual(enclosingGrips,[['1','col-resize'],['2','col-resize']]);
  const frozen = (await rectangle(col(1))).width;
  await moveHandle(col(1),20,0);
  await measured(col(1),'width',frozen+20);
  await measured(col(2),'width',5);
  assert.equal(await evaluate(ui(field)+'?.value'),'B5');
  await shot('xlsx-visual-070-narrow-nearest-frozen-boundaries');
  await hit('undo altering the frozen column','button[aria-label="撤销"]:not(:disabled)');
  await measured(col(1),'width',frozen);
  await hit('undo altering the narrow column','button[aria-label="撤销"]:not(:disabled)');
  await measured(col(2),'width',wide);
  await hit('redo the same narrow column','button[aria-label="重做"]:not(:disabled)');
  await measured(col(2),'width',5);
  await hit('redo the same frozen column','button[aria-label="重做"]:not(:disabled)');
  await measured(col(1),'width',frozen+20);
  await saveDocument();
  await reopenSavedOffice(name,grid);
  await gridValue('Measurements','B5');
  await measured(col(1),'width',frozen+20);
  await measured(col(2),'width',5);
  const narrowRead = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
    rowStart:5,rowCount:1,columnStart:2,columnCount:1})).content.rows[0].cells[0];
  assert.deepEqual([String(narrowRead.rawValue),narrowRead.textKind],['81','number']);
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'xlsx-visual-071-frozen-narrow-reopened.xlsx'));
  console.log('XLSX-070 XLSX-071: adjacent grips in a five-DIP column route to the nearest boundary, including the frozen edge.');
  await toggleMax(false);
  await resize(1280, 900);
}
