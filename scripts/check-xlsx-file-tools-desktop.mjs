// MOKREW_XLSX_SCENARIO_ONLY=1 MOKREW_XLSX_SCENARIO=fileTools node scripts/check-desktop.mjs
import assert from 'node:assert/strict';
import {mkdirSync, readFileSync, copyFileSync} from 'node:fs';
import {loadImage} from '@napi-rs/canvas';
import {finishedOutput} from './print-download.mjs';
import {join} from 'node:path';
import {setTimeout as delay} from 'node:timers/promises';
import {unzipSync} from 'fflate';

const source = 'xlsx-47-retention-draft-journey.xlsx';
export const fileToolsFixtures = [source];
export async function checkFileTools({resize, openOffice, activeDocument, evaluate, ui, until, host, savedChecklistSamples,
  call, hit, pressEnter, shot, passed, project, mousePoint}) {
  const quick = '.office-quick-actions';
  const panel = '.sheet-file-panel';
  const prefs = '.sheet-preferences[open]';
  const grid = '.worksheet-grid:not([hidden])';
  const name = '.worksheet-formula-editing > input:first-child';
  const button = label => ' button[aria-label="'+label+'"]';
  const shown = selector => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)');
  const wait = selector => until(() => shown(selector), selector);
  const gone = selector => until(async () => !await shown(selector), 'closed '+selector);
  const invoke = async selector => {
    await wait(selector+':not(:disabled)');
    await hit(selector,selector);
  };
  const item = label => '[role=menu]'+button(label);
  const escape = async () => {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent', {type, key:'Escape', code:'Escape', windowsVirtualKeyCode:27});
    await delay(90);
  };
  const files = async label => {
    await invoke('.document-ribbon .office-file-menu');
    await invoke(panel+button(label));
    await gone(panel);
  };
  await resize(1440,900);
  await openOffice(source,grid);
  if (!await shown(name)) await invoke('.document-mode[aria-label="编辑"]');
  await wait(name);
  const id = await activeDocument();
  const state = () => host.runtime.dispatch('document.status',{id});
  const initial = await state();
  const data = readFileSync(join(project,source));

  const output = '.sheet-print-output[open]';
  const directory = join(project,'exports');
  mkdirSync(directory, {recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:directory});
  try {
    for (const [label,ext,magic] of [['输出为 PDF','pdf','25504446'],['输出为图片','png','89504e47']]) {
      await files(label);
      await wait(output+button('开始输出')+':not(:disabled)');
      await invoke(output+button('开始输出'));
      await gone(output);
      const path = join(directory,source.replace(/\.xlsx$/u, '.'+ext));
      await until(() => finishedOutput(path), 'complete worksheet '+ext, 30_000);
      const bytes = readFileSync(path);
      assert.equal(bytes.subarray(0,4).toString('hex'),magic);
      if (ext === 'pdf') {
        const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs');
        const task = getDocument({ data: new Uint8Array(bytes), isEvalSupported: false });
        try {
          const pdf = await task.promise;
          assert.ok(pdf.numPages > 0);
          for (let i = 1; i <= pdf.numPages; i++) {
            const page = await pdf.getPage(i);
            assert.ok((await page.getOperatorList()).fnArray.length > 0, 'exported worksheet page has content');
          }
        } finally { await task.destroy() }
      } else {
        const image = await loadImage(bytes);
        assert.ok(image.width > 0 && image.height > 0);
      }
      if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'xlsx-file-tools.'+ext));
    }
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  passed('U-A10 local PDF and PNG bytes');

  // Intercept only the native print handoff, leave paging and the print iframe real.
  const interceptPrint = () => evaluate(`(() => {
    const p=HTMLIFrameElement.prototype,d=Object.getOwnPropertyDescriptor(p,'contentWindow');
    window.printCalls=[];
    window.restorePrint=()=>Object.defineProperty(p,'contentWindow',d);
    Object.defineProperty(p,'contentWindow',{...d,get(){
      const frame=d.get.call(this);
      if(frame&&this.matches('.office-print-frame')) frame.print=()=>{
        window.printCalls.push(frame.document.querySelectorAll('.print-page > .sheet-paper-surface').length);
        frame.dispatchEvent(new frame.Event('afterprint'));
      };
      return frame;
    }});
  })()`);
  await interceptPrint();
  try {
    await files('打印');
    await until(() => evaluate('window.printCalls.length===1'),'direct print');
    await invoke(quick+button('打印'));
    await until(() => evaluate('window.printCalls.length===2'),'quick print');
    assert.ok(await evaluate('window.printCalls.every(n=>n>0)'));
    await gone('iframe.office-print-frame');
    await gone('.spreadsheet-print-preview[open]');
    await files('打印预览');
    await wait('.worksheet-print:not([hidden]) .sheet-paper');
    await invoke('.worksheet-print-controls:not([hidden])'+button('定位到该页网格'));
    await wait(grid);
    assert.equal(await evaluate('window.printCalls.length'),2);
    await files('打印设置');
    await wait('.spreadsheet-print-preview[open] .sheet-paper-surface');
    await invoke('.spreadsheet-print-preview[open]'+button('关闭'));
    await gone('.spreadsheet-print-preview[open]');
  } finally { await evaluate('window.restorePrint();true') }
  passed('U-A11 UI handoff only, simulated afterprint, no physical printing');

  const customize=async()=>{await invoke(quick+button('自定义快速访问工具栏'));await wait(item('自定义命令'))};
  const commands=async()=>{await customize();await invoke(item('自定义命令'));await wait(item('恢复'))};
  const ids=()=>evaluate('Array.from(document.querySelectorAll(".office-quick-actions [data-sheet-quick]"),b=>b.dataset.sheetQuick)');
  const checked=label=>evaluate(ui(item(label))+'.ariaChecked === "true"');
  assert.deepEqual(await ids(),['save','pdf','print','preview','undo','redo']);
  assert.ok(await shown(quick+' [data-sheet-quick=redo]:disabled'));
  assert.ok(await evaluate(ui(quick+' [data-sheet-quick=redo]')+'.dataset.hint.startsWith("恢复")'));
  await customize();
  await delay(220);
  const point = async label => call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(item(label))});
  await point('自定义命令');
  await wait(item('恢复'));
  await point('显示功能区');
  await gone(item('恢复'));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:1000,y:700});
  await invoke(item('自定义命令'));
  for (const label of ['保存','输出为PDF','打印','打印预览','撤销','恢复']) assert.ok(await checked(label));
  await delay(220);
  await shot('xlsx-quick-menu');
  await escape();
  await gone(item('恢复'));
  await wait(item('自定义命令'));
  await escape();
  await gone(item('自定义命令'));
  for (const [action,label] of [['new','新建'],['open','打开'],['direct','直接打印'],['duplex','手动双面打印']]) {
    await commands();
    assert.ok(!await checked(label));
    await invoke(item(label));
    await wait(quick+' [data-sheet-quick='+action+']');
    if (action==='new'||action==='open') {
      await invoke(quick+' [data-sheet-quick='+action+']');
      await wait('.path-picker[open]');
      await invoke('.path-picker[open]'+button('取消'));
    } else {
      await interceptPrint();
      try {
        await invoke(quick+' [data-sheet-quick='+action+']');
        if (action==='duplex') {
          await wait('.form-popover [aria-label="当前工作表页码"]');
          await invoke('.form-popover button[type=submit]');
        }
        await until(()=>evaluate('window.printCalls.length===1 && window.printCalls[0]>0'),action+' native handoff');
      } finally { await evaluate('window.restorePrint();true') }
    }
    await commands();
    assert.ok(await checked(label));
    await invoke(item(label));
    await gone(quick+' [data-sheet-quick='+action+']');
  }
  await commands();
  await invoke(item('其他命令…'));
  await wait('[role=menu] button[aria-label$=" · 开始"]');
  await escape();await escape();await escape();
  passed('U-A14 U-A15 U-A16');
  const body = '.sheet-ribbon .office-ribbon-body';
  await customize();
  await invoke(item('显示功能区'));
  await gone(body);
  await wait(quick);
  await customize();
  assert.equal(await checked('显示功能区'),false);
  await invoke(item('显示功能区'));await wait(body);
  await invoke('[data-office-tab=home]');
  await customize();await invoke(item('显示功能区分组名'));
  const labels=()=>evaluate('Array.from(document.querySelectorAll(".sheet-ribbon .office-group-caption"),c=>c.textContent)');
  assert.ok((await labels()).includes('对齐方式'));
  assert.ok((await labels()).includes('数字格式'));
  await invoke('[data-office-tab=insert]');
  assert.ok((await labels()).some(Boolean));
  await customize();await invoke(item('显示功能区分组名'));
  assert.ok(!(await labels()).some(Boolean));
  await customize();
  assert.ok(await checked('功能区自动折叠') && await checked('功能区按钮居中'));
  await invoke(item('功能区按钮居中'));
  await wait('.sheet-ribbon[data-align-left]');
  await customize();assert.ok(await checked('功能区自动折叠'));await invoke(item('功能区按钮居中'));
  await resize(470,720);await gone(body);
  await resize(1440,900);await wait(body);
  await customize();await invoke(item('功能区自动折叠'));
  await resize(470,720);await delay(250);await wait(body);
  await resize(1440,900);
  await customize();assert.ok(!await checked('功能区自动折叠'));await invoke(item('功能区自动折叠'));
  assert.equal((await state()).revision,initial.revision);
  passed('U-A17 U-A18 U-A19');

  await pressEnter(name,'D2:D5');
  await files('表格偏好设置');
  await wait(prefs);
  await evaluate(ui(prefs+' [aria-label="计算方式"]')+'.value="manual"');
  await invoke(prefs+button('自定义序列'));
  await wait(prefs+' textarea');
  const fill=prefs+' input[aria-label^="填充当前选区"]';
  assert.ok(await evaluate(ui(fill)+'.ariaLabel.includes("D2:D5")'));
  await evaluate(ui(prefs+' textarea')+'.value="North\\nSouth"');
  await invoke(prefs+button('取消'));
  assert.equal((await state()).revision,initial.revision);
  await files('表格偏好设置');
  assert.notEqual(await evaluate(ui(prefs+' [aria-label="计算方式"]')+'.value'),'manual');
  await invoke(prefs+button('备份')); await invoke(prefs+button('查看本机备份'));
  await wait('.word-file-versions[open]');
  await invoke('.word-file-versions[open]'+button('关闭'));
  await invoke(prefs+button('重新计算'));
  await evaluate(ui(prefs+' [aria-label="计算方式"]')+'.value="manual"');
  await invoke(prefs+button('自定义序列'));
  assert.equal(await evaluate(ui(prefs+' textarea')+'.value'),'');
  await evaluate(ui(prefs+' textarea')+'.value="North\\nSouth"');
  await invoke(fill);
  await shot('xlsx-preferences');
  await invoke(prefs+button('确认'));await gone(prefs);
  await until(()=>evaluate('["D2","D3","D4","D5"].map(ref=>document.querySelector(\'td[data-cell="\'+ref+\'"]\')?.textContent.trim()).join(",")==="North,South,North,South"'),'custom list fill');
  await files('表格偏好设置');
  assert.equal(await evaluate(ui(prefs+' [aria-label="计算方式"]')+'.value'),'manual');
  await invoke(prefs+button('自定义序列'));
  assert.equal(await evaluate(ui(prefs+' [aria-label="已保存的序列"]')+'.options.length'),2);
  await invoke(prefs+button('取消'));
  await invoke(quick+button('保存'));
  await until(async()=>!(await state()).dirty,'preferences saved');
  const xml=unzipSync(readFileSync(join(project,source)));
  assert.match(Buffer.from(xml['xl/workbook.xml']).toString(),/calcMode="manual"/);
  assert.notDeepEqual(readFileSync(join(project,source)),data);
  passed('U-A13');
}
