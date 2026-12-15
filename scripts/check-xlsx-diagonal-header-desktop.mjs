// Run with node_modules/.bin/electron scripts/check-xlsx-diagonal-header-desktop.mjs
import {app,BrowserWindow} from 'electron';
import {buildSync} from 'esbuild';
import assert from 'node:assert/strict';
import {mkdtempSync,readFileSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const profile=mkdtempSync(join(tmpdir(),'mokrew-diagonal-header-'));
app.setPath('userData',profile);
app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const main=async()=>{
  await app.whenReady();
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(runtime,'session.js')).href);
  const file='xlsx-04-tables-validation-review.xlsx';
  const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  let doc=open(file,readFileSync(join(fixtures,file)));
  const sheets=()=>doc.readWorkbookView({view:'workbench'}).workbook.sheets.map(({name,id,usedCell})=>({name,id,usedCell}));
  const sheet=sheets().find(s=>s.name==='Review').id;
  const window=new BrowserWindow({show:false,width:750,height:600,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  const run=expression=>window.webContents.executeJavaScript(expression);
  const script=buildSync({stdin:{resolveDir:process.cwd(),contents:`
    import {sheetDiagonalHeader} from './packages/growth.web/src/ui/sheet-diagonal-header.ts';
    import {Popups} from './packages/growth.web/src/ui/dom.ts';
    import {applySheetCell} from './packages/growth.web/src/ui/sheet-cell.ts';
    import {sheetAxes} from '@mokrew/document/sheet-layout';
    const app={popups:new Popups(document.querySelector('#overlays')),
      act:fn=>{Promise.resolve(fn()).catch(error=>window.failure=String(error))}};
    const read=request=>new Promise(done=>{window.request=request;window.deliver=value=>{window.request=null;done(value)}});
    const entry=sheetDiagonalHeader({app,label:pair=>pair[0]},()=>window.selection,read,async commands=>{window.commands=commands});
    window.choose=(sheet,range,writable)=>{
      window.selection={sheet,cell:range.split(':')[0],range,writable};
      window.request=window.failure=window.commands=null;
      app.popups.menu(document.querySelector('button'),[entry]);
      document.querySelector('button[aria-label="插入斜线表头"]').click();
    };
    window.panel=()=>document.querySelector('dialog[open]');
    window.labels=()=>[...panel().querySelectorAll('input')].map(c=>c.value);
    window.setTitles=(a,b)=>{
      const [row,col]=panel().querySelectorAll("input");
      row.value=a;col.value=b;
      col.dispatchEvent(new Event('input',{bubbles:true}));
    };
    window.confirmTitles=()=>panel().querySelector('button[type=submit]').click();
    window.cancel=()=>panel().querySelector('button[type=button]').click();
    window.render=(model,layout,scale,zoom)=>{
      const axes=sheetAxes(layout),width=axes.columns.size(8)*scale,height=axes.rows.size(12)*scale;
      const td=document.getElementById('cell');
      td.style.width=width+'px';td.style.height=height+'px';
      td.style.zoom=String(zoom);
      applySheetCell(td,model,{width,height},scale);
      const area=td.querySelector('.worksheet-cell-content').getBoundingClientRect();
      const parts=[...td.querySelectorAll('[data-diagonal-label]')].map(span=>{
        const b=span.getBoundingClientRect();
        return {name:span.dataset.diagonalLabel,text:span.textContent,
          left:(b.left-area.left)/area.width,top:(b.top-area.top)/area.height,
          right:(b.right-area.left)/area.width,bottom:(b.bottom-area.top)/area.height};
      });
      const line=td.querySelector('.worksheet-cell-diagonal line');
      return {width,height,parts,line:line&&['x1','y1','x2','y2'].map(id=>Number(line.getAttribute(id)))};
    };
  `},bundle:true,platform:'browser',write:false,format:'iife'}).outputFiles[0].text;
  await window.loadURL('data:text/html;charset=utf-8,'+encodeURIComponent(
    '<!doctype html><html lang="zh"><body><button>边框</button><table style="border-spacing:0"><tr><td id="cell" style="position:relative;padding:0"></td></tr></table><div id="overlays"></div></body></html>'));
  for(const name of ['workbench','panels'])await window.webContents.insertCSS(readFileSync('packages/growth.web/assets/'+name+'.css','utf8'));
  await run(script);
  const respond=async()=>{
    let request;
    while((request=await run('window.request')))await run('deliver('+JSON.stringify(doc.readWorkbookView(request))+')');
    assert.equal(await run('window.failure'),null);
  };
  const choose=async(range='H12')=>{
    await run('choose(...'+JSON.stringify([sheet,range,true])+')');
    await respond();
    assert.ok(await run('!!panel()'));
    assert.ok(await run('panel().clientWidth>=panel().scrollWidth'));
    assert.ok(await run('!/(VIP|会员|开通)/i.test(panel().textContent)'));
  };
  const finish=async(a,b)=>{
    await run('setTitles(...'+JSON.stringify([a,b])+')');
    assert.deepEqual(await run('[...panel().querySelectorAll("[data-diagonal-label]")].map(x=>x.textContent)'),[a,b]);
    await run('confirmTitles()');
    await respond();
    const commands=await run('window.commands');
    assert.ok(commands?.length,await run('panel()?.querySelector("[role=alert]")?.textContent'));
    const revision=doc.state().revision;
    doc.apply({kind:'document.batch',commands});
    assert.equal(doc.state().revision,revision+1);
    assert.equal(await run('!!panel()'),false);
  };
  const model=()=>doc.readWorkbookView({view:'grid',sheet,rowStart:12,rowCount:1,columnStart:8,columnCount:1}).rows[0]?.cells[0];
  const layout=()=>doc.readWorkbookView({view:'workbench'}).workbook.sheets[0].layout;
  const render=async(a,b,scale=1,zoom=1)=>{
    const cell=model();
    assert.ok(cell.style.diagonalBorder.down&&!cell.style.diagonalBorder.up);
    assert.deepEqual(cell.richText.runs.slice(1).map(run=>run.text),[a,'\n',b]);
    const result=await run('render(...'+JSON.stringify([cell,layout(),scale,zoom])+')');
    const [row,col]=result.parts;
    assert.deepEqual(result.line,[0,0,result.width,result.height]);
    assert.equal(row.text,a);assert.equal(row.name,'row');
    assert.equal(col.text,b);assert.equal(col.name,'column');
    assert.ok(row.left>row.bottom&&col.right<col.top,JSON.stringify(result));
    assert.ok(row.top>=0&&row.right<=1&&col.left>=0&&col.bottom<=1,JSON.stringify(result));
    return result;
  };
  const reopen=()=>{
    const compiled=doc.compile({mode:'full'}).bytes;
    doc.close();doc=open(file,compiled);
  };
  try{
    for(const [range,writable,error] of [['H12:H13',true,/一个单元格/],['H12',false,/不可编辑/]]){
      await run('choose(...'+JSON.stringify([sheet,range,writable])+')');
      assert.match(await run('window.failure'),error);
      assert.equal(await run('window.request'),null);
    }
    const initial=layout();
    await choose('B4');
    assert.ok(await run('panel().textContent.includes("替换 B4")'));
    await run('cancel()');
    assert.equal(await run('window.commands'),null);
    await choose();
    assert.deepEqual(await run('labels()'),['','']);
    await run('confirmTitles()');
    assert.ok(await run('panel().querySelector("[role=alert]").textContent.includes("请输入")'));
    await finish('ROW','COL');
    const first=await render('ROW','COL');
    assert.ok(first.height>=36);
    doc.undo();
    assert.equal(model()?.value,undefined);
    assert.deepEqual(layout(),initial);
    doc.redo();
    reopen();
    await render('ROW','COL',.75);
    await render('ROW','COL',1,1.6);
    const column=width=>doc.apply({kind:'sheet.setColumnProperties',sheetId:sheet,min:8,max:8,width});
    column(23);
    const wide=await render('ROW','COL');
    assert.ok(wide.width>first.width);
    column(5);
    const narrow=await render('ROW','COL',1,.8);
    assert.ok(narrow.width<first.width);
    reopen();
    await choose();
    assert.deepEqual(await run('labels()'),['ROW','COL']);
    await finish('专业','姓名');
    const updated=await render('专业','姓名');
    assert.equal(updated.width,narrow.width);
    doc.undo();
    await render('ROW','COL');
    doc.redo();
    reopen();
    await render('专业','姓名',1.25);
    await choose();
    assert.deepEqual(await run('labels()'),['专业','姓名']);
    await run('setTitles("a","b");window.selection.cell="H13";confirmTitles()');
    assert.ok(await run('panel().querySelector("[role=alert]").textContent.includes("选区已更改")'));
    assert.equal(await run('window.commands'),null);
    await run('cancel()');
    console.log('V-028 pass: H12 native diagonal, four text runs, second edit, cancellation, invalid selection, undo/redo, reopen, zoom and print scaling. Widths: '+[first.width,wide.width,narrow.width].join(', '));
  }finally{
    doc.close();window.destroy();
  }
};
const timeout=setTimeout(()=>{console.error('Timed out waiting for Electron');app.exit(1)},30000);
void main().then(()=>0,error=>{console.error(error);return 1}).then(status=>{
  clearTimeout(timeout);
  try { rmSync(profile,{force:true,recursive:true,maxRetries:5,retryDelay:100}); }
  catch (error) { console.error(error); status=1; }
  app.exit(status);
});
