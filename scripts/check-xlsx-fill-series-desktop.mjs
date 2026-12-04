import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const fixture = 'xlsx-57-retention-fill-series.xlsx';
export const xlsxFillSeriesFixtures = [fixture];
const grid = '.worksheet-grid:not([hidden])';
const cell = ref => grid+' td[data-cell='+JSON.stringify(ref)+']';
const handle = grid+' .worksheet-fill-handle:not([hidden])';
const name = '.worksheet-formula-editing > input:first-child';
const tool = caption => '.document-ribbon button[aria-label='+JSON.stringify(caption)+']';
const form = '.form-popover';
const selector = title => form+' [aria-label='+JSON.stringify(title)+']';
const sheetTab = title => '.worksheet-tab[aria-label='+JSON.stringify(title)+']';

export async function checkXlsxFillSeries({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,project,
  savedChecklistSamples,host,call,pressEnter,valueOf,ui,passed}) {
  const wait = (selector,caption) => until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const shown = (ref,value) => until(()=>evaluate(ui(cell(ref))+'?.textContent.trim() === '+JSON.stringify(String(value))),ref+' renders '+value);
  const frame = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  async function select(ref) {
    await pressEnter(name,ref);
    await wait(cell(ref.split(':').at(-1))+'.worksheet-active-cell','active selection '+ref);
    await frame();
  }
  const point = selector => evaluate(`(() => {
    const item=${ui(selector)};
    const rect=item.getBoundingClientRect();
    const x=(rect.left+rect.right)/2, y=(rect.top+rect.bottom)/2;
    if(!item.contains(document.elementFromPoint(x,y))) throw new Error('Fill pointer target obscured: '+${JSON.stringify(selector)});
    return {x,y};
  })()`);
  async function drag(from,to) {
    await select(from);
    await wait(handle,'actual fill handle appears at the selection edge');
    const a=await point(handle), b=await point(cell(to));
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...a});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
    for(let i=1;i<=4;i++) await call('Input.dispatchMouseEvent',{type:'mouseMoved',button:'left',buttons:1,
      x:a.x+(b.x-a.x)*i/4,y:a.y+(b.y-a.y)*i/4});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',clickCount:1});
  }
  async function series(range,mode,step,{unit='day',visibleOnly=false}={}) {
    await select(range);
    await hit('show native fill series controls',tool('填充序列'));
    await wait(form,'the fill form is available');
    await valueOf(selector('序列类型'),mode);
    await valueOf(selector('步长或倍率'),String(step));
    await valueOf(selector('日期单位'),unit);
    await valueOf(selector('填充范围'),visibleOnly?'visible':'all');
    await hit('apply native series',form+' button[type=submit]');
  }
  const read = async sheet => {
    const data=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet,
      rowStart:1,columnStart:1,rowCount:8,columnCount:7});
    return Object.fromEntries(data.content.rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  };
  const first='workbook:sheet:1', second='workbook:sheet:2';

  await resize(1710,1000);
  await openOffice(fixture,grid);
  await hit('edit the native series workbook','.document-mode[aria-label="编辑"]');
  await wait(name,'editing mode is ready');
  await drag('B2','B5');
  await shown('B3',18);
  await shown('B5',18);
  assert.equal((await read(first)).B4.textKind,'number');
  passed('XLSX-E069');

  await series('C2:C5','linear',3);
  await shown('C3',5);
  await shown('C4',8);
  await shown('C5',11);
  passed('XLSX-E070');
  await series('D2:D5','growth',2);
  await shown('D3',6);
  await shown('D4',12);
  await shown('D5',24);
  passed('XLSX-E071');
  await series('E2:E5','date',1,{unit:'month'});
  await shown('E3','2026/02/28');
  await shown('E4','2026/03/31');
  await shown('E5','2026/04/30');
  assert.equal((await read(first)).E4.style.numberFormat,'yyyy/mm/dd');
  passed('XLSX-E072');

  await drag('F2','F5');
  await shown('F3',36);
  await shown('F5',36);
  assert.deepEqual(['F2','F3','F4','F5'].map((ref,index)=>'B'+(index+2)+'*2'),Object.values(
    Object.fromEntries(Object.entries(await read(first)).filter(([ref])=>/^F[2-5]$/u.test(ref)))).map(cell=>cell.formula));
  await shot('xlsx-57-formula-and-calendar-series');
  passed('XLSX-E073');

  await hit('switch to the worksheet with a real filter',sheetTab('Visible service only'));
  await shown('A5','Return');
  assert.equal(await evaluate('!'+ui(cell('B4'))),true);
  await series('B2:B6','linear',5,{visibleOnly:true});
  await shown('B3',10);
  await shown('B5',15);
  await shown('B6',20);
  assert.equal(Number((await read(second)).B4.rawValue),777);
  await shot('xlsx-57-visible-only-filled-series');
  passed('XLSX-E074');

  await saveDocument();
  const path=join(project,fixture);
  const files=unzipSync(readFileSync(path));
  assert.match(Buffer.from(files['xl/worksheets/sheet1.xml']).toString(),/<(?:\w+:)?f>B5\*2<\/(?:\w+:)?f>/u);
  assert.match(Buffer.from(files['xl/worksheets/sheet2.xml']).toString(),/<(?:\w+:)?row[^>]*r="4"[^>]*hidden="1"/u);
  await reopenSavedOffice(fixture,grid);
  await hit('show persisted fill formula sheet',sheetTab('Calibration series'));
  await shown('B5',18);
  await shown('C5',11);
  await shown('D5',24);
  await shown('E5','2026/04/30');
  await shown('F5',36);
  await hit('show persisted filtered series sheet',sheetTab('Visible service only'));
  await shown('B6',20);
  assert.equal(Number((await read(second)).B4.rawValue),777);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx57-fill-series-reopened.xlsx'));
  await shot('xlsx-57-fill-series-reopened');
}
