// Run with node_modules/.bin/electron scripts/check-xlsx-content-split-desktop.mjs <fixture directory>.
import { sheetDialogStyles } from './xlsx-dialog-styles.mjs';
import {app,BrowserWindow} from 'electron';
import {buildSync} from 'esbuild';
import assert from 'node:assert/strict';
import {copyFileSync,mkdtempSync,mkdirSync,readFileSync,readdirSync,realpathSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-content-split-')));
app.setPath('userData',root);
app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const main=async()=>{
  await app.whenReady();
  const {RunningTree}=await import(pathToFileURL(join(tree,'tree/dist/startup.js')).href);
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const runtime=new RunningTree(join(root,'state'));
  const file='xlsx-04-tables-validation-review.xlsx';
  const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const project=join(root,'content'),directory=join(project,'outputs'),path=join(project,file);
  const sheet='workbook:sheet:1';
  mkdirSync(directory,{recursive:true});
  copyFileSync(join(fixtures,file),path);
  const source=readFileSync(path);
  const window=new BrowserWindow({show:false,width:860,height:735,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  const run=expression=>window.webContents.executeJavaScript(expression);
  try{
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:project,name:'V009'});
    const api=(action,args)=>runtime.dispatch(action,{workspace,homeWorkspace:workspace,...args});
    const {id}=await api('document.open',{path});
    const initial=await api('document.mode',{id,edit:true});
    const scope={workspace,id};
    const bundle=buildSync({stdin:{resolveDir:process.cwd(),contents:`
      import {documentFiles} from './packages/growth.web/src/ui/document-files.ts';
      import {openSheetWorkbookSplit} from './packages/growth.document.xlsx/src/ui/sheet-workbook-split.ts';
      import {Popups} from './packages/growth.web/src/ui/dom.ts';
      const app={popups:new Popups(document.querySelector('#overlays')),language:'zh',tr:k=>k,alert:message=>window.notice=message,
        act:fn=>{Promise.resolve(fn()).catch(e=>window.failure=String(e))},
        api:(action,params)=>new Promise((resolve,reject)=>{
          if(window.request)throw new Error('Concurrent request');
          window.request={action,params};
          window.deliver=(value,error)=>{window.request=null;if(error)reject(new Error(error));else resolve(value)};
        })};
      app.documentFiles=documentFiles(app);
      window.openPanel=(scope,sheet)=>{
        window.request=window.failure=window.notice=null;
        openSheetWorkbookSplit(app,document.querySelector('button'),{sheet,range:'B5',cell:'B5'},scope,
          async()=> (await app.api('document.status',scope)).revision,
          commands=>app.api('document.command',{...scope,command:{kind:'document.batch',commands}}));
      };
      window.panel=()=>document.querySelector('.sheet-workbook-split');
      window.control=label=>[...panel().querySelectorAll('[aria-label]')].find(el=>el.getAttribute('aria-label')===label);
      window.change=(label,text)=>{
        const el=control(label);el.value=text;
        for(const type of ['input','change'])el.dispatchEvent(new Event(type,{bubbles:true}));
      };
      window.statusLine=()=>panel().querySelector('output').textContent;
      window.pick=path=>{
        const field=document.querySelector('.path-picker-toolbar input');
        field.value=path;
        field.form.requestSubmit();
      };
    `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
    await window.loadURL('data:text/html;charset=utf-8,'+encodeURIComponent('<!doctype html><html lang="zh"><body><button>分拆工作表</button><div id="overlays"></div></body></html>'));
    await window.webContents.insertCSS(await sheetDialogStyles(true));
    await run(bundle);
    const pump=async expr=>{
      await run(expr);
      let request;
      while((request=await run('window.request'))){
        let value,error;
        try{
          value=await api(request.action,request.params);
          if(request.action==='tool.invoke'&&value.detailResource)value=JSON.parse(runtime.resources.bytes(value.detailResource).toString());
        }catch(e){error=String(e)}
        await run('deliver(...'+JSON.stringify([value,error])+')');
      }
      assert.equal(await run('window.failure'),null);
    };
    const start=async()=>{
      await pump('openPanel(...'+JSON.stringify([scope,sheet])+')');
      assert.equal(await run('control("源范围").value'),'A3:F21');
      assert.equal(await run('control("拆分的依据").options[1].text'),'Station (B)');
      assert.equal(await run('control("复制首行标题").checked'),true);
      assert.equal(await run('control("保存到").value'),'sheets');
      await run('change("拆分的依据","2")');
    };
    const names=['North Pier','Outer Bay','Tide Beacon'];
    const preview=async()=>{
      await pump('control("预览分拆").click()');
      assert.equal(await run('panel().querySelector("output").dataset.splitGroups'),'3',await run('statusLine()'));
      assert.deepEqual(await run('[...panel().querySelectorAll("li")].map(li=>li.dataset.splitSheet)'),names);
      assert.equal(await run('panel().querySelectorAll("tr").length'),9);
      assert.ok(await run('panel().clientWidth>=panel().scrollWidth'));
      assert.ok(await run('!/(VIP|会员|开通)/i.test(panel().textContent)'));
    };
    const verify=(book,index,only=false)=>{
      const {workbook}=book.readWorkbookView({view:'workbench'});
      if(only)assert.equal(workbook.sheets.length,1);
      const result=workbook.sheets.find(s=>s.name===names[index]);
      assert.ok(result);
      assert.equal(result.merges[0].reference,'A1:F1');
      assert.equal(result.layout.rows.find(r=>r.row===1).height,32);
      assert.equal(result.layout.rows.find(r=>r.row===3).height,23);
      assert.equal(result.layout.columns[0].width,17);
      const grid=book.readWorkbookView({view:'grid',sheet:result.id,columnStart:1,rowStart:1,rowCount:11,columnCount:6});
      const values=row=>grid.rows.find(entry=>entry.index===row)?.cells;
      assert.equal(values(1)[0].value,'Reading review and validation');
      assert.deepEqual(values(3).map(c=>c.value),['Record','Station','Reading','Status','Severity','Remarks']);
      assert.equal(values(3)[1].style.backgroundColor.toUpperCase(),'#17685F');
      for(let n=0;n<6;n++){
        assert.equal(values(4+n)[0].value,'RV-'+(index+n*3+1));
        assert.equal(values(4+n)[1].value,names[index]);
      }
      assert.equal(values(10),undefined);
      if(index===0){
        const c=values(8)[2];
        assert.equal((c.conditionalFormatting?.style?.backgroundColor??c.style.backgroundColor).toUpperCase(),'#F9D4BC');
      }
    };
    await start();
    await run('change("保存到","files")');
    await preview();
    await pump('control("选择目录").click()');
    await pump('document.querySelector(".path-picker-footer button").click()');
    assert.equal(await run('control("保存文件夹").value'),'');
    assert.deepEqual(readdirSync(directory),[]);
    await pump('control("选择目录").click()');
    await pump('pick('+JSON.stringify(directory)+')');
    await pump('document.querySelector(".path-picker-accept").click()');
    assert.equal(await run('control("保存文件夹").value'),directory);
    await pump('control("开始拆分").click()');
    assert.match(await run('statusLine()'),/拆分完毕 3\/3/);
    assert.deepEqual(readdirSync(directory).sort(),names.map(n=>n+'.xlsx'));
    const files=names.map(name=>readFileSync(join(directory,name+'.xlsx')));
    for(let i=0;i<files.length;i++){
      const book=open(names[i]+'.xlsx',files[i]);
      try{verify(book,i,true)}finally{book.close()}
    }
    assert.equal((await api('document.status',{id})).revision,initial.revision);
    assert.deepEqual(readFileSync(path),source);
    await preview();
    await pump('control("开始拆分").click()');
    assert.match(await run('statusLine()'),/已存在/);
    for(let i=0;i<files.length;i++)assert.deepEqual(readFileSync(join(directory,names[i]+'.xlsx')),files[i]);
    await run('control("close").click()');
    await start();
    await preview();
    await pump('control("创建工作表").click()');
    assert.equal(await run('window.notice'),'拆分完毕 3/3',await run('panel()&&statusLine()'));
    const state=await api('document.status',{id});
    assert.equal(state.cursor,initial.cursor+1);
    await api('document.save',{id});
    const book=open(file,readFileSync(path));
    try{
      for(let i=0;i<3;i++)verify(book,i);
      const again=book.readWorkbookView({view:'selection-split',sheet,range:'A3:F21',keyColumn:2});
      assert.deepEqual(again.groups.map(g=>g.name),names.map(name=>name+' (2)'));
    }finally{book.close()}
    console.log('V-009 pass: auto A3:F21, Station groups, three native sheets, three independent files, preserved titles, row order, formats, cancellation and conflicts.');
  }finally{
    window.destroy();
    await runtime.close();
  }
};
const timeout=setTimeout(()=>{console.error('Timed out waiting for content split');app.exit(1)},90000);
void main().then(()=>0,error=>{console.error(error);return 1}).then(status=>{
  clearTimeout(timeout);
  try{rmSync(root,{recursive:true,force:true,maxRetries:5,retryDelay:100})}catch(e){console.error(e);status=1}
  app.exit(status);
});
