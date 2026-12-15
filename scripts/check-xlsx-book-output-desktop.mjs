// Run with node_modules/.bin/electron scripts/check-xlsx-book-output-desktop.mjs.
import {app,BrowserWindow} from 'electron';
import {buildSync} from 'esbuild';
import assert from 'node:assert/strict';
import {writeFileSync,mkdtempSync,mkdirSync,readFileSync,readdirSync,realpathSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-book-output-')));
app.setPath('userData',root);
app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const main=async()=>{
  await app.whenReady();
  const {RunningTree}=await import(pathToFileURL(join(tree,'tree/dist/startup.js')).href);
  const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(join(tree,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const runtime=new RunningTree(join(root,'state'));
  const file='Source.xlsx';
  const project=join(root,'content'),directory=join(project,'outputs'),path=join(project,file);
  const sheet='workbook:sheet:1';
  mkdirSync(directory,{recursive:true});
  const origin=blank(file,{preview:false});
  origin.apply({kind:'workbook.renameSheet',sheetId:sheet,name:'Cases'});
  origin.apply({kind:'workbook.addSheet',name:'Zinc'});
  for(const tab of origin.ast().workbook.sheets){
    origin.apply({kind:'sheet.setRange',sheet:tab.id,startCell:'A1',values:[['Key','Score'],[1,2],[2,3],[3,4],[4,5]]});
    origin.apply({kind:'sheet.setCell',sheet:tab.id,cell:'C15',value:14,formula:{kind:'normal',text:'SUM(B2:B5)'}});
  }
  writeFileSync(path,origin.serialize());origin.close();
  const source=readFileSync(path);
  const second=join(project,'Second.xlsx');writeFileSync(second,source);
  const window=new BrowserWindow({show:false,width:860,height:735,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  const run=expression=>window.webContents.executeJavaScript(expression);
  try{
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:project,name:'V010–015'});
    const api=(action,args)=>runtime.dispatch(action,{workspace,homeWorkspace:workspace,...args});
    const {id}=await api('document.open',{path,editor:process.argv.includes('--editor')});
    const initial=await api('document.mode',{id,edit:true});
    const scope={workspace,id};
    const bundle=buildSync({stdin:{resolveDir:process.cwd(),contents:`
      import {workbookTools} from './packages/growth.web/src/ui/sheet-local-data.ts';
      import {Popups} from './packages/growth.web/src/ui/dom.ts';
      const app={popups:new Popups(document.querySelector('#overlays')),language:'zh',tr:k=>k,alert:message=>window.notice=message,
        act:fn=>{Promise.resolve(fn()).catch(e=>window.failure=String(e))},
        api:(action,params)=>new Promise((resolve,reject)=>{
          if(window.request)throw new Error('Concurrent request');
          window.request={action,params};
          window.deliver=(value,error)=>{window.request=null;if(error)reject(new Error(error));else resolve(value)};
        })};
      window.openPanel=(scope,sheets,source,index)=>{
        window.request=window.failure=window.notice=null;
        const actions=workbookTools({app,label:c=>c[0]}, {scope,current:()=>source},sheets,()=>({sheet:sheets[0].id}),false);
        actions.outputs(document.querySelector('button'))[index].run();
      };
      window.panel=()=>document.querySelector('.sheet-local-dialog');
      window.control=label=>[...panel().querySelectorAll('[aria-label]')].find(el=>el.getAttribute('aria-label')===label);
      window.statusLine=()=>panel().querySelector('[role=status]').textContent;
      window.pick=path=>{
        const field=document.querySelector('.path-picker-toolbar input');
        field.value=path;
        field.form.requestSubmit();
      };
    `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
    await window.loadURL('data:text/html;charset=utf-8,'+encodeURIComponent('<!doctype html><html lang="zh"><body><button>分拆工作表</button><div id="overlays"></div></body></html>'));
    for(const name of ['workbench','panels','path-picker'])await window.webContents.insertCSS(readFileSync('packages/growth.web/assets/'+name+'.css','utf8'));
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

    const snapshot=await api('document.preview',{id,view:'workbench'});
    const sheets=snapshot.content.workbook.sheets;
    assert.equal(sheets.length,2);
    for(const [index,outputs] of [
      [0,['Source-Cases.xlsx','Source-Zinc.xlsx']],
      [1,['合并结果.xlsx']],[2,['合并结果.xlsx']],[3,['合并结果.xlsx']],[4,['Cases.xlsx','Zinc.xlsx']],[5,['Cases.xlsx','Zinc.xlsx']],[6,['Source(1).xlsx']],
    ]){
      const folder=join(directory,'mode'+index);mkdirSync(folder);
      await pump('openPanel(...'+JSON.stringify([scope,sheets,{id,revision:initial.revision,name:file,shared:initial.shared},index])+')');
      assert.equal(await run('!!panel()'),true);
      if(index<5)await pump('control("Source.xlsx").click()');
      if(index===6){
        assert.equal(await run('control("开始合并").disabled'),true);
        await pump('control("添加文件").click()');
        await pump('pick('+JSON.stringify(project)+')');
        await pump('[...document.querySelectorAll(".path-picker-row")].find(e=>e.dataset.path==='+JSON.stringify(second)+').click()');
        await pump('document.querySelector(".path-picker-accept").click()');
        assert.match(await run('statusLine()'),/4 页/);
      }
      await pump('control("预览结果").click()');
      await pump('control("选择目录").click()');
      await pump('pick('+JSON.stringify(folder)+')');
      await pump('document.querySelector(".path-picker-accept").click()');
      assert.equal(await run('control("保存文件夹").value'),folder);
      await pump(index<5?'control("导出副本").click()':index===5?'control("开始拆分").click()':'control("开始合并").click()');
      assert.match(await run('statusLine()'),/已导出/,String(index)+' · '+await run('statusLine()'));
      assert.deepEqual(readdirSync(folder).sort(),outputs);
      for(const file of outputs){
        const book=open(file,readFileSync(join(folder,file)));
        try{
          const tabs=[...book.ast().worksheets.values()];
          if(index===6)assert.deepEqual(tabs.map(s=>s.name),['Cases','Zinc','Cases (2)','Zinc (2)']);
          if([0,3,4,5,6].includes(index)){
            for(const tab of index===3?tabs.slice(1):tabs){
              assert.equal(tab.cells.find(c=>c.reference==='C15')?.formula?.text,'SUM(B2:B5)');
            }
          }else{
            assert.equal(tabs[0].hyperlinks.length,2);
            assert.equal(tabs[1].cells.find(c=>c.reference==='D15')?.content.value,14);
            assert.equal(tabs[1].cells.find(c=>c.reference==='D15')?.formula,undefined);
          }
        }finally{book.close()}
      }
      await run('control("取消").click()');
      assert.deepEqual(readFileSync(path),source);
      assert.deepEqual(readFileSync(second),source);
      assert.equal((await api('document.status',{id})).revision,initial.revision);
      console.log('Verified output mode',index,outputs);
    }
  }finally{
    window.destroy();
    await runtime.close();
  }
};
const timeout=setTimeout(()=>{console.error('Timed out waiting for book export');app.exit(1)},90000);
void main().then(()=>0,error=>{console.error(error);return 1}).then(status=>{
  clearTimeout(timeout);
  try{rmSync(root,{recursive:true,force:true,maxRetries:5,retryDelay:100})}catch(e){console.error(e);status=1}
  app.exit(status);
});
