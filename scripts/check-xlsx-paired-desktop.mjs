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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';

const fixture = 'xlsx-46-retention-grid-workbench.xlsx';
const otherWorkbook = 'xlsx-06-frozen-panes-merged-grid.xlsx';
export const xlsxPairedFixtures = [fixture,otherWorkbook];
const primary = '.office-center > .document-body';
const secondary = '.worksheet-companion';
const grid = ' .worksheet-grid:not([hidden])';
const name = ' .worksheet-formula > input:first-child';
const cell = (root,ref) => root + grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
const mode = name => '.document-mode[aria-label=' + JSON.stringify(name) + ']';
const viewTab = '.document-ribbon [data-office-tab=view]';
const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
const action = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
const pane = name => primary + ' .worksheet-pane[data-pane=' + JSON.stringify(name) + ']';

export async function checkXlsxNativeViewport({activeDocument,call,desktopPid,evaluate,hit,host,mouseClick,openOffice,
  pressEnter,resize,savedChecklistSamples,shot,toggleMax,ui,until,valueOf}) {
  const run=promisify(execFile);
  const nativeSize=(width,height)=>{
    const app='(first application process whose unix id is '+desktopPid+')';
    return run('/usr/bin/osascript',['-e','tell application id "com.apple.systemevents" to set size of window 1 of '+app+
      ' to {'+width+','+height+'}'],{timeout:8000});
  };
  const root=primary+grid;
  const side=secondary+grid;
  const size=()=>evaluate('[innerWidth,innerHeight,devicePixelRatio]');
  const selected=(scope,ref)=>until(()=>evaluate(ui(scope+name)+'?.value === '+JSON.stringify(ref)),scope+' retains '+ref);
  await resize(1520,930);
  await openOffice(fixture,root);
  await hit('edit the native window viewport sample',mode('编辑'));
  await until(()=>evaluate('Boolean('+ui(primary+' .worksheet-formula-editing')+')'),'the primary worksheet is editable');
  await pressEnter(primary+name,'B2');
  await hit('opt into the independent second view',viewTab);
  await hit('open the second worksheet view menu','.worksheet-companion-menu');
  await hit('duplicate the active sheet in the other pane',menu('打开另一视图'));
  await until(()=>evaluate('Boolean('+ui(side)+')'),'the two viewports have loaded');
  await pressEnter(secondary+name,'D62');
  const leftZoom='.sheet-status-tools .zoom-controls input[data-zoom]';
  const rightZoom=secondary+' .worksheet-companion-tools .zoom-controls input[data-zoom]';
  await valueOf(leftZoom,'125%');
  await valueOf(rightZoom,'80%');
  await selected(primary,'B2');
  await selected(secondary,'D62');
  await mouseClick(secondary+name);
  const baseline=await host.runtime.dispatch('document.status',{id:await activeDocument()});
  let nativeDisplayCount;
  if (process.platform==='darwin') {
    await call('Emulation.clearDeviceMetricsOverride');
    await nativeSize(1420,910);
    await until(async()=>{const [width]=await size(); return width>=1350&&width<=1450},'the actual macOS window settles to its first width');
    const physical=await size();
    await nativeSize(1140,785);
    await until(async()=>{const [width]=await size(); return width>=1080&&width<=1180},'the actual macOS window resizes');
    assert.equal((await size())[2],physical[2]);
    const screens=JSON.parse((await run('/usr/bin/swift',['-e',`
      import AppKit
      let top=NSScreen.screens[0].frame.maxY
      let list=NSScreen.screens.map { s -> [String:Any] in
        let f=s.visibleFrame
        return ["display":s.localizedName,"left":f.minX,"top":top-f.maxY,
                "width":f.width,"height":f.height,"scale":s.backingScaleFactor]
      }
      print(String(data:try JSONSerialization.data(withJSONObject:list),encoding:.utf8)!)
    `],{timeout:20000})).stdout);
    nativeDisplayCount=screens.length;
    assert.ok(nativeDisplayCount>=1);
    const visits=[];
    const targets=screens.filter(s=>s.width>=1140&&s.height>=785);
    if (targets.length>1) targets.push(targets[0]);
    for (const screen of targets) {
      const x=Math.round(screen.left+(screen.width-1140)/2);
      const y=Math.round(screen.top+(screen.height-785)/2);
      const app='(first application process whose unix id is '+desktopPid+')';
      await run('/usr/bin/osascript',['-e','tell application id "com.apple.systemevents" to set position of window 1 of '+app+
        ' to {'+x+','+y+'}'],{timeout:8000});
      const position=()=>evaluate('({x:screenX,y:screenY,width:outerWidth,height:outerHeight,scale:devicePixelRatio})');
      await until(async()=>{
        const p=await position();
        return Math.abs(p.x-x)<=2 && Math.abs(p.y-y)<=2 && p.scale===screen.scale;
      },'the native window reaches '+screen.display+' at '+x+','+y);
      await selected(primary,'B2');
      await selected(secondary,'D62');
      assert.equal(await evaluate('document.activeElement === '+ui(secondary+name)),true);
      const windows=await position();
      assert.ok(windows.x>=screen.left&&windows.y>=screen.top&&windows.x+windows.width<=screen.left+screen.width
        &&windows.y+windows.height<=screen.top+screen.height);
      const panes=await evaluate(`[${ui(cell(primary,'B2')+'.worksheet-active-cell')},${ui(cell(secondary,'D62')+'.worksheet-active-cell')}].map(c=>{
        const r=c.getBoundingClientRect(), x=r.x+r.width/2, y=r.y+r.height/2;
        return {cell:c.dataset.cell,x,y,hit:document.elementFromPoint(x,y)?.closest('td')?.dataset.cell,
          zoom:getComputedStyle(c.closest('.worksheet-grid')).zoom};
      })`);
      assert.deepEqual(panes.map(p=>[p.cell,p.hit,p.zoom]),[['B2','B2','1.25'],['D62','D62','0.8']]);
      assert.ok(panes[0].x<panes[1].x);
      visits.push({screen,window:windows,panes,focus:'D62'});
      console.log('Window visit', JSON.stringify(visits.at(-1)));
      await shot('xlsx-visual-ui-031-display-'+visits.length);
    }
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'native-displays.json'),JSON.stringify({screens,visits},null,2));
  }
  await selected(primary,'B2');
  await selected(secondary,'D62');
  assert.equal(await evaluate('document.activeElement === '+ui(secondary+name)),true);
  for (const deviceScaleFactor of [1,2]) {
    await call('Emulation.setDeviceMetricsOverride',{width:1440,height:912,screenWidth:1440,screenHeight:912,deviceScaleFactor,mobile:false});
    await until(()=>evaluate('devicePixelRatio === '+deviceScaleFactor),'the desktop renderer uses scale '+deviceScaleFactor);
    assert.equal(await evaluate(`getComputedStyle(${ui(root)}).zoom`),'1.25');
    assert.equal(await evaluate(`getComputedStyle(${ui(side)}).zoom`),'0.8');
    await selected(primary,'B2');
    await selected(secondary,'D62');
  }
  await toggleMax(false);
  await toggleMax(true);
  await selected(primary,'B2');
  await selected(secondary,'D62');
  const required = await evaluate(`[
    ${ui(root)}.getBoundingClientRect().toJSON(),
    ${ui(side)}.getBoundingClientRect().toJSON()
  ]`);
  assert.ok(required.every(bounds=>bounds.width>210&&bounds.height>300) && required[0].right<=required[1].left);
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision,baseline.revision);
  await shot('xlsx-visual-ui-031-native-window-independent-viewports');
  console.log('XLSX-UI-031: native display count '+nativeDisplayCount+'; native resize, 1x/2x renderer, maximum dock and separate pane focus, selection and scale checked.');
}

export async function checkXlsxPaired({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,click,resize,project,
  savedChecklistSamples,host,pressEnter,valueOf,ui,passed,mouseClick,call,toggleMax}) {
  const wait = (selector,label) => until(() => evaluate('Boolean('+ui(selector)+')'),label);
  const read = (root,ref,expected) => until(() => evaluate(ui(cell(root,ref))+'?.textContent.trim() === '+JSON.stringify(expected)),root+' '+ref+' shows '+expected);
  const select = async (root,ref) => {
    await pressEnter(root+name,ref);
    await wait(cell(root,ref)+'.worksheet-active-cell',root+' has selection '+ref);
  };
  const open = async (caption) => {
    await hit('open workbook view command menu','.worksheet-companion-menu');
    await hit(caption,menu(caption));
    await wait(secondary+grid,'the second view loads a genuine worksheet');
  };
  const close = async () => {
    await hit('close the second workbook view',secondary+' .worksheet-companion-close');
    await until(() => evaluate('!'+ui(secondary)),'the first workbook remains open by itself');
  };
  const key = async(key,code,windowsVirtualKeyCode,modifiers=0)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  const modifier=process.platform==='darwin' ? 4 : 2;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});

  await resize(1570,1000);
  await openOffice(fixture,primary+grid);
  await hit('enter XLSX edit mode',mode('编辑'));
  await wait(primary+' .worksheet-formula-editing','primary workbook is in editing mode');
  await select(primary,'B2');
  await hit('activate Workbook view ribbon',viewTab);
  const original = await activeDocument();
  await open('打开另一视图');
  await read(primary,'B2','10');
  await read(secondary,'B2','10');
  await select(secondary,'D62');
  assert.equal(await evaluate(ui(primary+name)+'.value'),'B2');
  const companionZoom = secondary+' .worksheet-companion-tools .zoom-controls input[data-zoom]';
  await valueOf(companionZoom,'125%');
  await until(() => evaluate(`getComputedStyle(${ui(secondary+grid)}).zoom === '1.25'`),'second view maintains its own worksheet scale');
  assert.equal(await evaluate(`getComputedStyle(${ui(primary+grid)}).zoom`),'1');
  assert.equal(await activeDocument(),original);
  passed('XLSX-E035');
  await close();

  await open('并排比较工作表');
  await read(primary,'B2','10');
  await read(secondary,'B2','15');
  const leftDifference=cell(primary,'B2')+'[data-sheet-difference="different"]';
  const rightDifference=cell(secondary,'B2')+'[data-sheet-difference="different"]';
  await wait(leftDifference,'the original worksheet paints its own comparison difference');
  await wait(rightDifference,'the side worksheet paints its own comparison difference');
  const peerName = await evaluate(ui(secondary+' .worksheet-tab[aria-selected="true"]')+'?.getAttribute("aria-label")');
  assert.ok(await evaluate(ui(leftDifference)+'?.title.includes('+JSON.stringify(peerName)+')'));
  const unchanged = await status();
  await mouseClick(cell(secondary,'B2'));
  await key('c','KeyC',67,modifier);
  await until(()=>evaluate('navigator.clipboard.readText().then(value=>value==="15")'),'copy uses the actual selected value from the read-only side');
  assert.equal(await evaluate(ui(secondary+' .worksheet-formula-input')+'?.readOnly'),true);
  assert.equal(await evaluate('Boolean('+ui(secondary+' .worksheet-cell-input')+')'),false);
  await call('Input.insertText',{text:'9912'});
  await read(secondary,'B2','15');
  await read(primary,'B2','10');
  assert.equal((await status()).revision,unchanged.revision);
  const placement = await evaluate(`[
    ${ui(primary+grid)}.getBoundingClientRect().toJSON(),
    ${ui(secondary+grid)}.getBoundingClientRect().toJSON()
  ]`);
  assert.ok(placement[0].right <= placement[1].left && Math.abs(placement[0].top - placement[1].top) < 12);
  await shot('xlsx-paired-two-native-worksheets');
  passed('XLSX-E036');
  await close();
  await until(()=>evaluate('!'+ui(primary+' [data-sheet-difference]')+' && document.activeElement === '+ui(primary+' .worksheet-cell-input')),
    'closing the comparison removes its marks and restores primary grid focus');
  await select(primary,'B2');
  await key('c','KeyC',67,modifier);
  const sourceOutline=primary+' .worksheet-copy-outline';
  await wait(sourceOutline,'clipboard shows the range source in its own document');
  await toggleMax(false);
  await openOffice(otherWorkbook,primary+grid);
  assert.notEqual(await activeDocument(),original);
  assert.ok(await evaluate('!'+ui(sourceOutline)+' && !'+ui(primary+' [data-sheet-difference]')+' && !'+ui(primary+' .worksheet-fill-options:not([hidden])')));
  await toggleMax(false);
  await openOffice(fixture,primary+grid);
  assert.equal(await activeDocument(),original);
  await select(primary,'B2');
  await key('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(sourceOutline)),'clear the retained copy outline in the owning worksheet');
  await read(primary,'B2','10');
  await select(primary,'B2');
  await pressEnter(primary+' .worksheet-formula-editing > .worksheet-formula-input','11');
  await read(primary,'B2','11');
  await select(primary,'D15');
  await hit('activate worksheet view controls',viewTab);
  await hit('apply native four pane split',action('拆分窗口'));
  await wait(pane('bottomRight'),'split produces the bottom-right pane');
  const bottomRight = pane('bottomRight') + ' .worksheet-scroll';
  const liveOrigin = () => evaluate(`[Math.abs(${ui(bottomRight)}.scrollLeft),${ui(bottomRight)}.scrollTop]`);
  await until(async () => (await liveOrigin()).every(offset => offset > 0),
    'the four-pane view applies its authored origin before saving');
  const savedOrigin = await liveOrigin();
  await saveDocument();
  await reopenSavedOffice(fixture,primary+grid);
  await wait(pane('bottomRight'),'native split is reopened in the reader');
  const reopenedSheet = (await host.runtime.dispatch('document.preview',{ id:await activeDocument(),view:'workbench' })).content.workbook.sheets[0];
  const authored = reopenedSheet.paneOrigins.find(item => item.name === 'bottomRight');
  assert.deepEqual([authored.row,authored.column],[15,4]);
  // The installed font and display scale determine the actual pixel width of a column.
  // Check the authored cell's edges and hit target, as well as the offsets across reopening.
  await until(async () => (await liveOrigin()).every((value,index) => Math.abs(value-savedOrigin[index])<2)
    && await evaluate(`(() => {
      const pane=${ui(bottomRight)}, target=pane.querySelector('td[data-cell="D15"]');
      if (!target) return false;
      const frame=pane.getBoundingClientRect(), bounds=target.getBoundingClientRect();
      return Math.abs(bounds.left-frame.left)<2 && Math.abs(bounds.top-frame.top)<2
        && document.elementFromPoint(frame.left+3,frame.top+3)?.closest('td')===target;
    })()`), 'the reopened bottom-right pane begins at the saved D15 edges and hit target');
  const controls = name => '[data-worksheet-pane-zoom=' + JSON.stringify(name) + ']:not([hidden]) input';
  const focusPane = async name => {
    const scroll = pane(name)+' .worksheet-scroll';
    await mouseClick(scroll);
    await wait(controls(name),name+' owns the scale control when focused');
  };
  const scalar = name => evaluate(`getComputedStyle(${ui(pane(name)+' .worksheet-scaled-pane')}).zoom`);
  await focusPane('topLeft');
  await valueOf(controls('topLeft'),'130%');
  await until(async () => await scalar('topLeft') === '1.3','first pane renders at its adjusted scale');
  await focusPane('bottomRight');
  assert.equal(await evaluate(ui(controls('bottomRight')) + '.value'),'100%');
  await valueOf(controls('bottomRight'),'75%');
  await until(async () => await scalar('bottomRight') === '0.75','fourth pane renders at its own adjusted scale');
  assert.equal(await scalar('topLeft'),'1.3');
  assert.equal(await scalar('topRight'),'1');
  const frame = await evaluate(`[
    ...document.querySelectorAll(${JSON.stringify(primary+' .worksheet-pane')})
  ].map(item => {
    const pane=item.getBoundingClientRect(), scroll=item.querySelector('.worksheet-scroll').getBoundingClientRect();
    return ['left','top','right','bottom'].map(edge=>Math.abs(pane[edge]-scroll[edge]));
  })`);
  assert.equal(frame.length,4);
  assert.ok(frame.every(delta=>delta.every(d=>d<3)),JSON.stringify(frame));
  await focusPane('topLeft');
  assert.equal(await evaluate(ui(controls('topLeft')) + '.value'),'130%');
  await shot('xlsx-paired-independent-native-pane-zoom');
  const path = join(project,fixture);
  assert.match(Buffer.from(unzipSync(readFileSync(path))['xl/worksheets/sheet1.xml']).toString(),/<[^>]*pane [^>]*state="split"/u);
  const nativeView = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
  assert.equal(nativeView.content.workbook.sheets[0].view.pane.state,'split');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-paired-saved-native-split.xlsx'));
  console.log('XLSX-105 XLSX-UI-030: independent comparison selection and rights, copy scope, tab isolation, and mark and focus restoration checked.');
  passed('XLSX-R018');
}

export async function checkXlsxSplit({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,mousePoint,openOffice,pressEnter,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const root = primary+grid;
  const field = primary+name;
  const handle = axis=>root+' .worksheet-splitter[data-axis='+JSON.stringify(axis)+']:not([hidden])';
  const guide = root+' .worksheet-split-guide:not([hidden])';
  const scroller = value=>pane(value)+' .worksheet-scroll';
  const current = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets[0];
  const nativePane = async()=> (await current()).view.pane;
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const wait = (selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const expectPane = (x,y)=>until(async()=>{
    const value = await nativePane();
    if(value?.state!=='split' || (value.xSplit ?? 0)!==x || (value.ySplit ?? 0)!==y)return false;
    const {revision}=await status();
    return evaluate(ui(root)+'?.dataset.documentRevision === '+JSON.stringify(String(revision)));
  },`the native split is ${x} by ${y} twips`);
  const selected = value=>until(()=>evaluate(ui(field)+'?.value === '+JSON.stringify(value)),'worksheet selection '+value);
  const key = async (key,windowsVirtualKeyCode)=>{
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode});
  };
  const pointer = (type,at,buttons,count=1)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons,clickCount:count});
  const history = label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const offsets = value=>evaluate(`[Math.abs(${ui(scroller(value))}.scrollLeft),${ui(scroller(value))}.scrollTop]`);
  const read = async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
    rowStart:2,rowCount:4,columnStart:2,columnCount:4})).content.rows.flatMap(row=>row.cells);
  async function drag(axis,distance,escape=false) {
    const selector = handle(axis);
    await wait(selector,axis+' splitter can be edited');
    const at = await mousePoint(selector);
    assert.equal(await evaluate('getComputedStyle('+ui(selector)+').cursor'),axis==='column'?'col-resize':'row-resize');
    const next = {x:at.x+(axis==='column'?distance:0),y:at.y+(axis==='row'?distance:0)};
    await pointer('mousePressed',at,1);
    await pointer('mouseMoved',next,1);
    await wait(guide+'[data-axis='+JSON.stringify(axis)+']','the divider previews its new position');
    if (escape) {
      await key('Escape',27);
      await wait(guide,'Escape keeps the drag preview until release');
    }
    await pointer('mouseReleased',next,0);
    await until(()=>evaluate('!'+ui(guide)),'the splitter preview has been cleared');
  }

  await resize(1640,980);
  await openOffice(fixture,root);
  await hit('allow changes to the native split','button.document-mode[aria-label="编辑"]');
  await wait(primary+' .worksheet-formula-editing','editable formula field is ready');
  await pressEnter(field,'D15');
  await selected('D15');
  await hit('open worksheet view commands',viewTab);
  await hit('create a native four-pane split',action('拆分窗口'));
  await wait(handle('column'),'vertical splitter is visible');
  await wait(handle('row'),'horizontal splitter is visible');
  const first = await nativePane(), seed = await status(), original = await read();
  await drag('row',44,true);
  await until(async()=>Math.abs((await nativePane()).ySplit-first.ySplit-44*15)<=15,'row drag commits on release after Escape');
  assert.equal((await status()).cursor,seed.cursor+1);
  await history('撤销');
  await expectPane(first.xSplit,first.ySplit);
  assert.equal((await status()).cursor,seed.cursor);
  await selected('D15');
  await drag('column',48);
  const moved = await until(async()=>{
    const view = await nativePane();
    return view?.xSplit>first.xSplit ? view : undefined;
  },'the vertical splitter updates its native size');
  assert.ok(Math.abs(moved.xSplit-first.xSplit-48*15)<=15);
  assert.equal(moved.ySplit,first.ySplit);
  await selected('D15');
  await history('撤销');
  await expectPane(first.xSplit,first.ySplit);
  await history('重做');
  await expectPane(moved.xSplit,moved.ySplit);

  const beforeTop = await offsets('topLeft'), beforeEnd = await offsets('bottomRight');
  const at = await mousePoint(scroller('bottomRight'));
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...at,deltaX:48,deltaY:180});
  await until(async()=>{
    const [x,y] = await offsets('bottomRight');
    return x>beforeEnd[0] && y>beforeEnd[1];
  },'bottom-right scrolling leaves the other row and column bands independent');
  assert.deepEqual(await offsets('topLeft'),beforeTop);
  const target = value=>until(()=>evaluate(`(() => {
    const panel = ${ui(scroller(value))};
    const box = panel.getBoundingClientRect();
    const x = box.left+box.width*.52, y = box.top+box.height*.42;
    const node = document.elementFromPoint(x,y)?.closest('td[data-cell]');
    return node && panel.contains(node) && {x,y,ref:node.dataset.cell,row:Number(node.dataset.row),column:Number(node.dataset.column)};
  })()`),value+' exposes a real cell at its own scrolled coordinates');
  const from = await target('topLeft'), to = await target('topRight');
  const selection = from.ref;
  await pointer('mousePressed',{x:from.x,y:from.y},1);
  await pointer('mouseMoved',{x:to.x,y:to.y},1);
  await until(async()=> (await offsets('topLeft'))[0]>beforeTop[0],'origin scrolls to the right while dragging');
  await pointer('mouseReleased',{x:to.x,y:to.y},0);
  await selected(selection);
  assert.ok(await evaluate(ui(pane('topLeft'))+`.querySelectorAll('td[aria-selected=true]').length>1`));
  await shot('xlsx-visual-009-cross-pane-selection');
  const divider = await mousePoint(handle('column'));
  for (const clicks of [1,2]) {
    await pointer('mousePressed',divider,1,clicks);
    await pointer('mouseReleased',divider,0,clicks);
  }
  await expectPane(0,moved.ySplit);
  await until(()=>evaluate('!'+ui(handle('column'))),'double-click removes the vertical divider');
  await selected(selection);
  await history('撤销');
  await expectPane(moved.xSplit,moved.ySplit);
  await history('重做');
  await expectPane(0,moved.ySplit);
  const beforeMenu = await status();
  await until(()=>evaluate(ui(root)+'?.dataset.documentRevision === '+JSON.stringify(String(beforeMenu.revision))),
    'the displayed pane and view ribbon use the restored revision');
  await mouseClick(action('取消拆分')+'[aria-pressed="true"]:not(:disabled)');
  await until(async()=>!(await nativePane())?.state,'the ribbon removes the remaining pane');
  await history('撤销');
  await expectPane(0,moved.ySplit);
  await saveDocument();
  await reopenSavedOffice(fixture,root);
  await expectPane(0,moved.ySplit);
  await gridValue('Dispatch shifts','B2','10');
  assert.deepEqual(await read(),original);
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'xlsx-visual-009-native-split-reopened.xlsx'));
  await shot('xlsx-visual-009-native-split-reopened');
  console.log('XLSX-009: pane hit zones, drag preview/release, native size, independent bands, cross-divider selection, close and reopen verified.');
}
