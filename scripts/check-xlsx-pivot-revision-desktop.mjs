import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { sharedPivotFixture, sharedPivotFixtureParts } from './xlsx-pivot-revision-cases.mjs';

const file=sharedPivotFixture;
const grid='.worksheet-grid';
const port='Port summary';
const shift='Shift summary';
const source='Source data';
const popup='.sheet-pivot-fields[role=dialog]';
const name='.worksheet-formula-editing > input:first-child';
const formula='.worksheet-formula-editing > input:last-child';
export const xlsxPivotRevisionFixtures=[file];

export async function checkXlsxPivotRevision(context){
  const {openOffice,reopenSavedOffice,hit,until,gridValue,ui,evaluate,shot,saveDocument,project,
    savedChecklistSamples,passed,resize,toggleMax,pressEnter,valueOf,tree}=context;
  const filePath=join(project,file);
  const sourceBytes=readFileSync(filePath);
  const before=unzipSync(sourceBytes);
  const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const original=createXlsxDocumentSession(filePath,sourceBytes);
  const parts=sharedPivotFixtureParts(original.ast());
  original.close();
  const contains=(selector,text)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(text)+')'),'show '+text);
  const enabled=(selector,value)=>until(()=>evaluate(ui(selector)+'?.value === '+JSON.stringify(value)),'field selection '+value);
  const select=async address=>{
    await until(()=>evaluate('Boolean('+ui(name)+' && '+ui(formula+':not([readonly]):not(:disabled)')+')'),'enable worksheet selection controls');
    await pressEnter(name,address);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === '+JSON.stringify(address)),'select '+address);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  };
  const edit=()=>hit('show workbook editing tools','.document-mode[aria-label="编辑"]');
  async function layout(){
    await select('A3');
    await hit('show Insert ribbon commands','[role=tab][aria-label="插入"]');
    await hit('open active native PivotTable field panel','button[aria-label="透视字段布局"]:not(:disabled)');
    await contains(popup+' [role=status]','6 条缓存记录 · 2 份共享报表');
  }
  async function drag(index,axis){
    const field=ui(popup+' [data-pivot-field='+JSON.stringify(String(index))+']');
    const drop=ui(popup+' [data-pivot-axis='+JSON.stringify(axis)+']');
    await until(()=>evaluate('Boolean('+field+' && '+drop+')'),'find drag field and axis');
    await evaluate(`(() => {
      const transfer = new DataTransfer();
      ${field}.dispatchEvent(new DragEvent('dragstart',{dataTransfer:transfer,bubbles:true,cancelable:true}));
      if (!transfer.types.includes('text/x-mokrew-pivot-field')) throw new Error('The pivot field is not draggable');
      ${drop}.dispatchEvent(new DragEvent('dragover',{dataTransfer:transfer,bubbles:true,cancelable:true}));
      ${drop}.dispatchEvent(new DragEvent('drop',{dataTransfer:transfer,bubbles:true,cancelable:true}));
    })()`);
    await enabled(popup+' [data-pivot-axis='+JSON.stringify(axis)+'] select',String(index));
  }
  async function apply(caption){
    await hit(caption,popup+' button[aria-label='+JSON.stringify(caption)+']:not(:disabled)');
    await until(async()=>{
      if(!await evaluate('Boolean('+ui(popup)+')'))return true;
      const message=await evaluate(ui(popup+' [role=status]')+'?.textContent');
      assert.ok(message?.includes('份共享报表'),message);
      return false;
    },'the native pivot command commits');
  }

  await resize(1536,960);
  await openOffice(file,grid);
  await gridValue(port,'A1','SHARED PIVOT — PORT SUMMARY');
  await gridValue(port,'B6','210');
  await gridValue(shift,'B6','210');
  await gridValue(port,'A4','North');
  await edit();
  await layout();
  await drag(1,'row');
  await drag(2,'column');
  await valueOf(popup+' select[aria-label="值汇总方式"]','average');
  await enabled(popup+' select[aria-label="值汇总方式"]','average');
  await shot('checklist-xlsx-117-drag-row-and-column-fields');
  await apply('应用透视字段');
  for(const [cell,value] of [['A3','Average of Amount'],['A4','Zone'],['B4','Dawn'],['C4','Dusk'],['A5','Gate 1'],['D7','35']])
    await gridValue(port,cell,value);
  await shot('checklist-xlsx-117-authored-pivot-axes-repainted');
  await gridValue(source,'D2','10');
  await select('D2');
  await pressEnter(formula,'70');
  await gridValue(source,'D2','70');
  await gridValue(port,'D7','35');
  await gridValue(shift,'B6','210');
  await gridValue(port,'A3','Average of Amount');
  await layout();
  await apply('刷新共享缓存');
  await gridValue(port,'B5','70');
  await gridValue(port,'D5','50');
  await gridValue(port,'D7','45');
  await shot('checklist-xlsx-117-first-shared-report-refreshed');
  await gridValue(shift,'B4','110');
  await gridValue(shift,'B6','270');
  await shot('checklist-xlsx-117-second-shared-report-refreshed');
  await saveDocument();

  const saved=unzipSync(readFileSync(filePath));
  const text=part=>Buffer.from(saved[part]).toString();
  for(const part of ['[Content_Types].xml','xl/styles.xml',...Object.keys(before).filter(name=>name.endsWith('.rels'))])
    assert.deepEqual(saved[part],before[part],part);
  assert.match(text(parts.port),/cacheId="1"[\s\S]*<field x="1"\/>[\s\S]*<field x="2"\/>[\s\S]*subtotal="average"/u);
  assert.match(text(parts.shift),/cacheId="1"[\s\S]*subtotal="sum"/u);
  assert.match(text(parts.records),/count="6"/u);
  await reopenSavedOffice(file,grid);
  await gridValue(port,'D7','45');
  await gridValue(shift,'B6','270');
  await gridValue(port,'A12','Retain this unrelated report note');
  await edit();
  await layout();
  await enabled(popup+' [data-pivot-axis="row"] select','1');
  await enabled(popup+' [data-pivot-axis="column"] select','2');
  await enabled(popup+' select[aria-label="值汇总方式"]','average');
  await shot('checklist-xlsx-117-native-pivot-refresh-saved-reopened');
  await hit('close the reopened field panel',popup+' button[aria-label="关闭"]');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'xlsx-117-desktop-shared-pivot-reopened.xlsx'));
  }
  await toggleMax(false);
  passed('XLSX-E210','XLSX-E211','XLSX-E212','XLSX-E214','XLSX-E521');
}
