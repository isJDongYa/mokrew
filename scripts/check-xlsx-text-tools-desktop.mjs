// Run using node_modules/.bin/electron scripts/check-xlsx-text-tools-desktop.mjs
import { app, BrowserWindow } from 'electron';
import { buildSync } from 'esbuild';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
const profile=mkdtempSync(join(tmpdir(),'mokrew-text-'));
app.setPath('userData',profile);
app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
async function test() {
  await app.whenReady();
  const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(join(runtime,'session.js')).href);
  const sheet='workbook:sheet:1', name='local.xlsx', opts={preview:false};
  const window=new BrowserWindow({show:false,width:430,height:620,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  const run=expression=>window.webContents.executeJavaScript(expression);
  const script=buildSync({stdin:{resolveDir:process.cwd(),contents:`
    import {rangeOperations} from './packages/growth.web/src/ui/sheet-range-tools.ts';
    import {Popups} from './packages/growth.web/src/ui/dom.ts';
    const app={popups:new Popups(document.body),act:fn=>{window.job=Promise.resolve(fn());}};
    const tools={app,label:pair=>pair[0],dispatch:async command=>{window.command=command}};
    const ops=rangeOperations(tools,async ({range})=>window.input[range],[],()=>window.selection);
    window.choose=async (title,data,fields)=>{
      window.input=data;
      window.selection={range:Object.keys(data)[0],cell:'A1',sheet:'workbook:sheet:1'};
      window.command=null;
      app.popups.menu(document.querySelector('button'),ops.textMenus);
      const pick=name=>[...document.querySelectorAll('[role=menuitem]')].find(n=>n.ariaLabel===name).click();
      pick(ops.textMenus.find(group=>group.children.some(a=>a.label===title)).label);
      pick(title);
      await window.job;
      const panel=document.querySelector('.sheet-text-dialog');
      if(!panel)throw Error(title);
      for(const [key,val] of Object.entries(fields)){
        const c=panel.querySelector('[aria-label="'+key+'"]');
        c.value=val;c.dispatchEvent(new Event('change',{bubbles:true}));
      }
      await new Promise(done=>setTimeout(done,30));
      const status=panel.querySelector('[role=status]').innerText;
      return {status,disabled:panel.querySelector('[type=submit]').disabled,
        width:panel.scrollWidth-panel.clientWidth,preview:panel.querySelector('table').innerText};
    };
    window.submit=async cancel=>{
      document.querySelector('.sheet-text-dialog button[type='+(cancel?'button':'submit')+']').click();
      await window.job;
      return window.command;
    };
  `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
  await window.loadURL('data:text/html;charset=utf-8,'+encodeURIComponent('<!doctype html><html lang="zh-CN"><body><button>文本处理</button></body></html>'));
  for (const file of ['workbench','panels']) await window.webContents.insertCSS(readFileSync('packages/growth.web/assets/'+file+'.css','utf8'));
  await run(script);
  const ref=i=>'A'+(i+1);
  const read=(doc,cell='A1')=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
  const cases=[
    ['插入文本到开头','nORTHPIER','XYnORTHPIER',{'插入文本内容':'XY'}],
    ['插入文本到中间','港👩‍💻桥','港👩‍💻Q桥',{'计数方向':'right','插入文本内容':'Q'}],
    ['插入文本到结尾','样本','样本XY',{'插入文本内容':'XY'}],
    ['删除开头空格','  A B  ','A B  '],['删除所有空格','  A B  ','AB'],['删除末尾空格','  A B  ','  A B'],
    ['删除开头文本','nORTHPIER','ORTHPIER'],['删除中间文本','ABCDE','ABE',{'计数方向':'right','起始位置':'2','字符个数':'2'}],
    ['删除结尾文本','AB ','AB'],['清空 0 值',0,null],['清空非数字','001',null],
    ['全部大写','a1。','A1。'],['全部小写','A1。','a1。'],['单词首字母大写','tIDE bEACON','Tide Beacon'],
    ['句首字母大写','a b. tIDE','A b. Tide'],['大小写反转','aBc12','AbC12'],
    ['英文标点转中文标点','A,B.','A，B。'],['中文标点转英文标点','A，B。','A,B.'],
    ['四舍五入',-1.005,-1.01],['字符上下标','CO2','CO2'],['文本转公式','1+2',3],
    ['公式转文本','=2+3','2+3'],['仅保留数值','=2+3',5],['保留内容','AB12','12'],['去除内容','AB12','AB'],
    ['截取开头文本','港口','港'],['截取中间文本','ABC','B',{'起始位置':'2'}],['截取结尾文本','港口','口'],
  ];
  for (const [title,value,expected,fields={}] of cases) {
    const doc=blank(name,opts);
    const data=value==='=2+3'?{value:5,formula:{kind:'normal',text:'2+3'}}:{value};
    for(const address of ['A1','A2'])doc.apply({kind:'sheet.setCell',sheet,cell:address,...data});
    doc.apply({kind:'sheet.setCell',sheet,cell:'B1',value:'unchanged'});
    const before=read(doc);
    const request={view:'foreign-clipboard',sheet,range:'A1:A3',includeFormulaKind:true};
    const dataMap={[request.range]:doc.readWorkbookView(request)};
    const view=await run('choose('+[title,dataMap,fields].map(v=>JSON.stringify(v)).join(',')+')');
    assert.ok(view.width<=1,title+' overflow '+view.width);
    assert.ok(!view.disabled,title+' '+view.status);
    const command=await run('submit(false)');
    assert.equal(command.kind,'document.batch',title);
    doc.apply(command);
    const verify=book=>{
      for(const position of ['A1','A2']) {
        const c=read(book,position);
        assert.equal(c.value,expected,title+' '+position);
        if(title==='四舍五入')assert.equal(book.readWorkbookView(request).content.cells[0].style.numberFormat,'0.00');
        if(title==='字符上下标')assert.equal(book.ast().sharedStrings[0].runs.at(-1).properties.verticalAlignment,'subscript');
        if(title==='文本转公式')assert.equal(c.formula.text,'1+2');
        if(value==='=2+3')assert.ok(!c.formula);
      }
      assert.equal(read(book,'A3').value,null);
      assert.equal(read(book,'B1').value,'unchanged');
    };
    verify(doc);
    doc.undo();
    assert.deepEqual([read(doc).value,read(doc).formula],[before.value,before.formula]);
    doc.redo();
    const later=open(name,doc.compile({mode:'full'}).bytes,opts);verify(later);later.close();
    console.log('OK',title);
    doc.close();
  }
  const doc=blank(name,opts);
  doc.apply({kind:'sheet.setRange',sheet,startCell:'A1',values:[['bad('],['123'],[0],['A2'],[null]]});
  const snapshot=range=>doc.readWorkbookView({view:'foreign-clipboard',sheet,range});
  const data={'A1:A5':snapshot('A1:A5'),'D1:D5':snapshot('D1:D5')};
  const choose=(title,fields)=>run('choose('+[title,data,fields].map(v=>JSON.stringify(v)).join(',')+')');
  const invalid=await choose('文本转公式',{});
  assert.ok(invalid.disabled&&invalid.status.includes('A1'));
  assert.equal(await run('submit(true)'),null);
  const preview=await choose('插入文本到中间',{'插入文本内容':'XY','第几个字符':'10'});
  assert.ok(preview.disabled&&preview.preview.includes('越界'));
  assert.equal(await run('submit(true)'),null);
  const keep=await choose('保留内容',{'存放位置':'target','目标起始单元格':'D1'});
  assert.ok(!keep.disabled);
  doc.apply(await run('submit(false)'));
  assert.equal(read(doc,'D4').value,'2');
  assert.equal(read(doc,'A4').value,'A2');
  doc.undo();
  const zero=await choose('清空 0 值',{});
  assert.equal(zero.disabled,false);
  doc.apply(await run('submit(false)'));
  assert.equal(read(doc,'A2').value,'123');
  assert.equal(read(doc,'A3').value,null);
  doc.close();
  window.destroy();
  console.log('Verified',cases.length,'commands, validation, cancellation, destination and mixed values');
}
const timeout=setTimeout(()=>app.exit(1),60000);
void test().then(()=>0,error=>{console.error(error);return 1;}).then(status=>{
  clearTimeout(timeout);
  try { rmSync(profile,{force:true,recursive:true,maxRetries:5,retryDelay:100}); }
  catch (error) { console.error(error); status=1; }
  app.exit(status);
});
