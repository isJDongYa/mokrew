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
  project,pressEnter,hit,ui,valueOf,resize,shot,passed,savedChecklistSamples}) {
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path=join(project,fixture);
  const mode=()=>hit('edit native formula worksheet','.document-mode[aria-label="编辑"]');
  const formulas=()=>hit('open native Formula ribbon',uiField(ribbon+' [role=tab]','公式'));
  const names=()=>hit('open accessible name manager',uiField(ribbon+' button','名称管理器'));
  const select=async ref=>{
    await pressEnter('.worksheet-formula > input:first-child',ref);
    await until(()=>evaluate(ui('.worksheet-formula > input:first-child')+'?.value==='+JSON.stringify(ref)),'actual spreadsheet range '+ref);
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

  await resize(1740,990);
  await openOffice(fixture,grid);
  await gridValue('Schedule','A1','Dock totals');
  await mode();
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
  await valueOf(uiField(row('MoveScope')+' select','作用域 · MoveScope'),workbook);
  await changed('move an existing name to one worksheet',()=>hit('change scope of authored name',uiField(row('MoveScope')+' button','更改作用域')));
  await present(row('MoveScope')+'[data-scope='+JSON.stringify(workbook)+']','name manager reflects the native local scope');
  await changed('remove obsolete range name',()=>hit('remove retired defined name',uiField(row('RetiredScope')+' button','删除名称')));
  await absent(row('RetiredScope'),'deleted defined name no longer listed');
  await shot('xlsx-98-native-name-manager');
  await closeNames();
  await gridValue('Schedule','E3','60');
  await gridValue('Schedule','F3','14');
  await gridValue('Schedule','G3','#NAME?');
  await gridValue('Review','E3','60');
  await gridValue('Review','F3','#NAME?');
  await gridValue('Review','G3','#NAME?');
  await saveDocument();
  const after=readFileSync(path), native=open(path,after);
  const find=name=>native.ast().workbook.definedNames.find(item=>item.name===name);
  assert.equal(find('TrialScope').scope.kind,'workbook');
  assert.equal(find('MoveScope').scope.sheetId,workbook);
  assert.equal(find('RetiredScope'),undefined);
  assert.equal(namedCell(native,workbook,'B6').formula.text,'SUM(B3:B5)');
  assert.equal(namedCell(native,workbook,'C6').formula.text,'SUM(C3:C5)');
  assert.equal(namedCell(native,workbook,'D7').content.value,915);
  assert.equal(namedCell(native,'workbook:sheet:2','F3').content.code,'#NAME?');
  assert.match(strFromU8(unzipSync(after)['xl/workbook.xml']),
    /name="MoveScope" comment="Preserve the authored source comment" localSheetId="0"/u);
  native.close();
  await reopenSavedOffice(fixture,grid);
  await gridValue('Schedule','B6','60');
  await gridValue('Schedule','C6','14');
  await gridValue('Review','F3','#NAME?');
  await gridValue('Review','G3','#NAME?');
  await mode();
  await formulas();
  await names();
  await present(row('MoveScope')+'[data-scope='+JSON.stringify(workbook)+']','name scope remains after independent desktop reopen');
  await present(row('TrialScope'),'global name remains after independent desktop reopen');
  await absent(row('RetiredScope'),'removed name remains absent after reopening');
  await shot('xlsx-98-native-names-reopened');
  await closeNames();
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-98-native-names-and-autosum-reopened.xlsx'));
  passed('XLSX-E153','XLSX-E154','XLSX-E155','XLSX-E156');
}
