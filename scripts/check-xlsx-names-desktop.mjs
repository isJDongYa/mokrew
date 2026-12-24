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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {strFromU8,unzipSync} from 'fflate';

const fixture='xlsx-98-name-scopes-and-autosum.xlsx';
export const xlsxNameFixtures=[fixture];
const grid='.worksheet-grid:not([hidden])';
const manager='.sheet-name-manager[role=dialog]';
const workbook='workbook:sheet:1';
const ribbon='.document-ribbon:not([hidden])';
const row=name=>manager+' .sheet-name-row[data-name='+JSON.stringify(name)+']';
const uiField=(container,label)=>container+'[aria-label='+JSON.stringify(label)+']';
const namedCell=(session,sheet,ref)=>session.ast().worksheets.get(sheet).cells.find(cell=>cell.reference===ref);

export async function checkXlsxNames({openOffice,reopenSavedOffice,saveDocument,evaluate,until,activeDocument,host,tree,gridValue,
  project,pressEnter,hit,mouseClick,call,ui,valueOf,resize,shot,passed,savedChecklistSamples}) {
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path=join(project,fixture);
  const mode=()=>hit('edit native formula worksheet','.document-mode[aria-label="编辑"]');
  const formulas=()=>hit('open native Formula ribbon',uiField(ribbon+' [role=tab]','公式'));
  const names=()=>hit('open accessible name manager',uiField(ribbon+' button','名称管理器'));
  const select=async ref=>{
    await pressEnter('.worksheet-formula > input:first-child',ref);
    await until(()=>evaluate(ui('.worksheet-formula > input:first-child')+'?.value==='+JSON.stringify(ref.split(':')[0])),'actual spreadsheet range '+ref);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  };
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const changed=async (label,work)=>{
    const before=(await status()).revision;
    await work();
    await until(async()=>(await status()).revision>before,label);
  };
  const present=(target,caption)=>until(()=>evaluate('Boolean('+ui(target)+')'),caption);
  const absent=(target,caption)=>until(()=>evaluate('!'+ui(target)),caption);
  const closeNames=()=>hit('close the manager',uiField(manager+' button','关闭'));
  const shownSelection = ref=>{
    const expected=ref==='C3:C5'?'MoveScope':ref;
    const [start,last]=ref.split(':');
    return until(()=>evaluate(`(()=>{
      const grid=${ui(grid)};
      const selected=[...grid.querySelectorAll('td[aria-selected=true]')].map(cell=>cell.dataset.cell);
      return ${ui('.worksheet-formula > input:first-child')}?.value===${JSON.stringify(expected)} &&
        grid.querySelector('td.worksheet-active-cell')?.dataset.cell===${JSON.stringify(start)} &&
        selected[0]===${JSON.stringify(start)} && selected.at(-1)===${JSON.stringify(last)} &&
        selected.length===${Number(last.slice(1))-Number(start.slice(1))+1};
    })()`),'name navigation selects '+ref+' with '+expected+' displayed');
  };
  const chooseDefinition = async (caption,ref) => {
    await hit('open the names next to the address field','.worksheet-name-list:not([hidden])');
    await hit('choose '+caption,'[role=menuitem][aria-label='+JSON.stringify(caption)+']');
    await shownSelection(ref);
  };
  const history = async label=>{
    const before = await status();
    await hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
    const after = await until(async()=>{
      const record=await status();
      return record.cursor!==before.cursor ? record : undefined;
    },'the name change reaches native history');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(String(after.revision))),
      'the grid and name controls display the current history revision');
  };
  const selectFormulaName = async (ref,prefix,label) => {
    await select(ref);
    const input = '.worksheet-formula-editing .worksheet-formula-input';
    await mouseClick(input);
    await call('Input.insertText',{text:prefix});
    const suggestion = '.worksheet-function-candidates [data-suggestion-kind="name"][aria-label^="TrialScope · "]';
    await until(()=>evaluate(ui(suggestion)+'?.getAttribute("aria-label").includes('+JSON.stringify(label)+')'),
      'the active formula candidate identifies '+label);
    const key = async (key,windowsVirtualKeyCode) => {
      for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
    };
    await key('Tab',9);
    await call('Input.insertText',{text:')'});
    const expected = prefix.replace(/Tria$/u,'TrialScope)');
    await until(()=>evaluate(ui(input)+'?.value === '+JSON.stringify(expected)),'the actual name is present in the original draft');
    await key('Enter',13);
  };

  await resize(1740,990);
  await openOffice(fixture,grid);
  await gridValue('Schedule','A1','Dock totals');
  await mode();
  await pressEnter('.worksheet-formula > input:first-child','MoveScope');
  await shownSelection('C3:C5');
  await formulas();
  await select('B3:C6');
  await changed('perform one edit for two selected columns',()=>hit('run native AutoSum',uiField(ribbon+' button','自动求和')));
  await gridValue('Schedule','B6','60');
  await gridValue('Schedule','C6','14');
  await select('B3:B5');
  await names();
  await present(row('MoveScope'),'authored workbook name displayed');
  await valueOf(uiField(manager+' input','名称'),'TrialScope');
  await until(()=>evaluate(ui(uiField(manager+' input','引用位置'))+'?.value.includes("$B$3:$B$5")'),
    'the real selection provides the name default range');
  await changed('create a native workbook named range',()=>hit('create the selected named range',uiField(manager+' button','新建名称')));
  await present(row('TrialScope'),'new named range is present in the manager');
  await valueOf(uiField(manager+' input','名称'),'TrialScope');
  await valueOf(uiField(manager+' input','引用位置'),"'Schedule'!$C$3:$C$5");
  await valueOf(uiField(manager+' select','新名称作用域'),workbook);
  await changed('create the same name in the worksheet scope',()=>hit('create local shadowing name',uiField(manager+' button','新建名称')));
  const localTrial = row('TrialScope')+'[data-scope='+JSON.stringify(workbook)+']';
  await present(localTrial,'the workbook and worksheet scopes both contain TrialScope');
  await closeNames();
  await select('H5');
  await formulas();
  const draft='.worksheet-formula-editing .worksheet-formula-input';
  const revision=(await status()).revision;
  await mouseClick(draft);
  await call('Input.insertText',{text:'=SUM('});
  await mouseClick(uiField(ribbon+' button','使用名称'));
  const scoped=label=>'[role^=menuitem][aria-label="'+label+'"]';
  await present(scoped('TrialScope · 工作簿'),'both names are accessible');
  await mouseClick(scoped('TrialScope · 工作表 Schedule'));
  assert.equal(await evaluate(ui(draft)+'.value'),'=SUM(TrialScope');
  await shot('L062-name');
  await mouseClick('.worksheet-formula button[aria-label="取消输入"]');
  await present('.worksheet-formula button[aria-label="取消输入"]:disabled','the original entry cancels before name navigation');
  assert.equal((await status()).revision,revision);
  passed('XLSX-L-062');
  await pressEnter('.worksheet-formula > input:first-child','TrialScope');
  await shownSelection('C3:C5');
  await chooseDefinition('TrialScope · 工作簿','B3:B5');
  await chooseDefinition('TrialScope · 工作表 Schedule','C3:C5');
  await history('撤销');
  await formulas();
  await names();
  await absent(localTrial,'undo removes only the local definition');
  await present(row('TrialScope')+'[data-scope=""]','the workbook definition stays');
  await closeNames();
  await history('重做');
  await formulas();
  await names();
  await present(localTrial,'redo restores the local definition');
  const referenceField = uiField(localTrial+' input','引用位置 · TrialScope');
  await valueOf(referenceField,"'Schedule'!$C$4:$C$5");
  await changed('update only the local reference',()=>hit('save the scoped reference',uiField(localTrial+' button','更新引用')+':not(:disabled)'));
  await closeNames();
  await chooseDefinition('TrialScope · 工作表 Schedule','C4:C5');
  await history('撤销');
  await chooseDefinition('TrialScope · 工作表 Schedule','C3:C5');
  await history('重做');
  await chooseDefinition('TrialScope · 工作表 Schedule','C4:C5');
  await formulas();
  await names();
  const renamedTrial=row('RenamedTrial')+'[data-scope='+JSON.stringify(workbook)+']';
  const typeName=async(field,text)=>{
    await evaluate('(()=>{const input='+ui(field)+';input.focus();input.select()})()');
    await call('Input.insertText',{text});
    await until(()=>evaluate(ui(field)+'.value==='+JSON.stringify(text)), 'rename input reads the typed spelling');
  };
  await typeName(uiField(localTrial+' input','名称 · TrialScope'),'RenamedTrial');
  await changed('rename a local shadow without modifying its global spelling',()=>hit('confirm rename',
    uiField(localTrial+' button','重命名 · TrialScope')+':not(:disabled)'));
  await present(renamedTrial,'renamed local definition is visible');
  await absent(localTrial,'old local spelling removed');
  await present(row('TrialScope')+'[data-scope=""]','global TrialScope is unchanged');
  await shot('C062-rename-local');
  await typeName(uiField(renamedTrial+' input','名称 · RenamedTrial'),'TrialScope');
  await changed('rename back with Enter',async()=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  });
  await present(localTrial,'local spelling restored');
  await valueOf(uiField(row('MoveScope')+' select','作用域 · MoveScope'),workbook);
  await changed('move an existing name to one worksheet',()=>hit('change scope of authored name',uiField(row('MoveScope')+' button','更改作用域')));
  await present(row('MoveScope')+'[data-scope='+JSON.stringify(workbook)+']','name manager reflects the native local scope');
  await changed('remove obsolete range name',()=>hit('remove retired defined name',uiField(row('RetiredScope')+' button','删除名称')));
  await absent(row('RetiredScope'),'deleted defined name no longer listed');
  await shot('xlsx-98-native-name-manager');
  await closeNames();
  await gridValue('Schedule','E3','12');
  await gridValue('Schedule','F3','14');
  await gridValue('Schedule','G3','#NAME?');
  await gridValue('Review','E3','60');
  await gridValue('Review','F3','#NAME?');
  await gridValue('Review','G3','#NAME?');
  await selectFormulaName('H12','=SUM(Tria','工作簿');
  await gridValue('Review','H12','60');
  await history('撤销');
  await gridValue('Review','H12','');
  await history('重做');
  await gridValue('Review','H12','60');
  await selectFormulaName('I12',"=SUM('Schedule'!Tria",'工作表 Schedule');
  await gridValue('Review','I12','12');
  await history('撤销');
  await gridValue('Review','I12','');
  await history('重做');
  await gridValue('Review','I12','12');
  await gridValue('Schedule','E3','12');
  await selectFormulaName('H12','=SUM(Tria','工作表 Schedule');
  await gridValue('Schedule','H12','12');
  await history('撤销');
  await gridValue('Schedule','H12','');
  await history('重做');
  await gridValue('Schedule','H12','12');
  await saveDocument();
  const after=readFileSync(path), native=open(path,after);
  const find=name=>native.ast().workbook.definedNames.find(item=>item.name===name);
  assert.equal(native.ast().workbook.definedNames.find(item=>item.name==='TrialScope' && item.scope.kind==='workbook').scope.kind,'workbook');
  const localDefinition = native.ast().workbook.definedNames.find(item=>item.name==='TrialScope' && item.scope.kind!=='workbook');
  assert.deepEqual([localDefinition.scope.sheetId,localDefinition.formula],[workbook,"'Schedule'!$C$4:$C$5"]);
  assert.equal(find('MoveScope').scope.sheetId,workbook);
  assert.equal(find('RetiredScope'),undefined);
  assert.equal(namedCell(native,workbook,'B6').formula.text,'SUM(B3:B5)');
  assert.equal(namedCell(native,workbook,'C6').formula.text,'SUM(C3:C5)');
  assert.equal(namedCell(native,workbook,'E3').content.value,12);
  assert.equal(namedCell(native,workbook,'D7').content.value,915);
  assert.equal(namedCell(native,'workbook:sheet:2','F3').content.code,'#NAME?');
  assert.equal(namedCell(native,'workbook:sheet:2','H12').content.value,60);
  assert.equal(namedCell(native,'workbook:sheet:2','I12').formula.text,"SUM('Schedule'!TrialScope)");
  assert.equal(namedCell(native,workbook,'H12').content.value,12);
  assert.match(strFromU8(unzipSync(after)['xl/workbook.xml']),
    /name="MoveScope" comment="Preserve the authored source comment" localSheetId="0"/u);
  native.close();
  await reopenSavedOffice(fixture,grid);
  await gridValue('Schedule','B6','60');
  await gridValue('Schedule','C6','14');
  await gridValue('Schedule','E3','12');
  await gridValue('Review','F3','#NAME?');
  await gridValue('Review','G3','#NAME?');
  await gridValue('Review','H12','60');
  await gridValue('Review','I12','12');
  await gridValue('Schedule','H12','12');
  await mode();
  await formulas();
  await names();
  await present(row('MoveScope')+'[data-scope='+JSON.stringify(workbook)+']','name scope remains after independent desktop reopen');
  await present(row('TrialScope'),'global name remains after independent desktop reopen');
  await present(localTrial,'the distinct local definition remains after independent desktop reopen');
  await absent(row('RetiredScope'),'removed name remains absent after reopening');
  await shot('xlsx-98-native-names-reopened');
  await closeNames();
  await chooseDefinition('TrialScope · 工作簿','B3:B5');
  await chooseDefinition('TrialScope · 工作表 Schedule','C4:C5');
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-98-native-names-and-autosum-reopened.xlsx'));
  passed('XLSX-E153','XLSX-E154','XLSX-E155','XLSX-E156');
  console.log('XLSX-027 XLSX-028: direct named range, explicit workbook and worksheet scopes, undo/redo and disk reopening verified.');
}
