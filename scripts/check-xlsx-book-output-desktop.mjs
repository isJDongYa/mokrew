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
  for(const name of ['Zinc','Alpha'])origin.apply({kind:'workbook.addSheet',name});
  for(const tab of origin.ast().workbook.sheets){
    origin.apply({kind:'sheet.setRange',sheet:tab.id,startCell:'A1',values:[['Key','Score'],[1,90],[2,80],[3,70],[4,70]]});
    origin.apply({kind:'sheet.setCell',sheet:tab.id,cell:'C15',value:310,formula:{kind:'normal',text:'SUM(B2:B5)'}});
  }
  writeFileSync(path,origin.serialize());
  const second=join(project,'Second.xlsx');
  origin.apply({kind:'sheet.setRange',sheet,startCell:'B2',values:[[36],[40],[50],[40]]});
  writeFileSync(second,origin.serialize());
  origin.close();
  const source=readFileSync(path);
  const other=readFileSync(second);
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
    const {themeCss}=await import(pathToFileURL(join(tree,'workbench/dist/theme/theme.js')).href);
    await window.webContents.insertCSS(themeCss());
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

    const shot=async name=>{
      const out=process.env.MOKREW_BOOK_OUTPUT_EVIDENCE;
      if(!out)return;
      mkdirSync(out,{recursive:true});
      await run('Promise.all(document.getAnimations().map(a=>a.finished)).then(()=>true)');
      await run('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
      await new Promise(r=>setTimeout(r,120));
      const rect=await run('(()=>{const r=panel().getBoundingClientRect();return {x:Math.floor(r.left),y:Math.floor(r.top),width:Math.ceil(r.width),height:Math.ceil(r.height)}})()');
      const image=await window.webContents.capturePage(rect);
      assert.ok(image.toPNG().length>9000,name+' screenshot is empty');
      writeFileSync(join(out,name+'.png'),image.toPNG());
    };
    const selectFolder=async folder=>{
      await pump('control("选择目录").click()');
      await pump('pick('+JSON.stringify(folder)+')');
      await pump('document.querySelector(".path-picker-accept").click()');
      assert.equal(await run('control("保存文件夹").value'),folder);
    };
    const snapshot=await api('document.preview',{id,view:'workbench'});
    const sheets=snapshot.content.workbook.sheets;
    assert.equal(sheets.length,3);
    for(const [index,outputs] of [
      [0,['Source-Alpha.xlsx','Source-Cases.xlsx','Source-Zinc.xlsx']],
      [1,['合并结果.xlsx']],[2,['合并结果.xlsx']],[3,['合并结果.xlsx']],[4,['Alpha.xlsx','Cases.xlsx','Zinc.xlsx']],[5,['Alpha.xlsx','Cases.xlsx','Zinc.xlsx']],[6,['Source(1).xlsx']],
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
        assert.match(await run('statusLine()'),/6 张工作表/);
      }
      await pump('control("预览结果").click()');
      await selectFolder(folder);
      if(index>=5){
        assert.doesNotMatch(await run('panel().innerText'),/固定页数|从第几页|到第几页|会员|VIP/u);
        assert.ok(await run('panel().scrollWidth<=panel().clientWidth+1'));
        if(index===6)assert.match(await run('panel().innerText'),/Cases \(2\)/u);
        await shot('V'+(index===5?'099':'100')+'-preview');
      }
      await pump(index<5?'control("导出副本").click()':index===5?'control("开始拆分").click()':'control("开始合并").click()');
      assert.match(await run('statusLine()'),/已导出/,String(index)+' · '+await run('statusLine()'));
      assert.deepEqual(readdirSync(folder).sort(),outputs);
      for(const file of outputs){
        const book=open(file,readFileSync(join(folder,file)));
        try{
          const tabs=[...book.ast().worksheets.values()];
          if(index===6)assert.deepEqual(tabs.map(s=>s.name),['Cases','Zinc','Alpha','Cases (2)','Zinc (2)','Alpha (2)']);
          if([0,3,4,5,6].includes(index)){
            for(const tab of index===3?tabs.slice(1):tabs){
              const formula=tab.cells.find(c=>c.reference==='C15');
              assert.equal(formula?.formula?.text,'SUM(B2:B5)');
              assert.equal(formula.content.value,tab.name==='Cases (2)'?166:310);
            }
          }else{
            assert.equal(tabs[0].hyperlinks.length,3);
            assert.equal(tabs[1].cells.find(c=>c.reference==='D15')?.content.value,310);
            assert.equal(tabs[1].cells.find(c=>c.reference==='D15')?.formula,undefined);
          }
        }finally{book.close()}
      }
      await run('control("取消").click()');
      assert.deepEqual(readFileSync(path),source);
      assert.deepEqual(readFileSync(second),other);
      assert.equal((await api('document.status',{id})).revision,initial.revision);
      console.log('Verified output mode',index,outputs);
    }
    const runSplit=async (sourcePath,folder)=>{
      const shared=process.argv.includes('--editor');
      const opened=await api('document.open',{path:sourcePath,editor:shared});
      const preview=await api('document.preview',{id:opened.id,view:'workbench'});
      const data=[{workspace,id:opened.id},preview.content.workbook.sheets,
        {id:opened.id,name:opened.name,shared:opened.shared,revision:opened.revision},5];
      await pump('openPanel(...'+JSON.stringify(data)+')');
      await pump('control("预览结果").click()');
      await selectFolder(folder);
      return opened;
    };
    const tall=blank('Tall.xlsx',{preview:false});
    const tallPath=join(project,'Tall.xlsx');
    tall.apply({kind:'workbook.renameSheet',sheetId:sheet,name:'North'});
    tall.apply({kind:'sheet.setRange',sheet,startCell:'A1',values:Array.from({length:93},(_,i)=>[i+1,i+2])});
    tall.apply({kind:'sheet.setRangeStyle',sheetId:sheet,range:'B2',style:{numberFormat:'0.0000'}});
    tall.apply({kind:'sheet.setCell',sheet,cell:'C15',value:null,formula:{kind:'normal',text:'SUM(B2:B5)'}});
    tall.apply({kind:'sheet.setCell',sheet,cell:'C93',value:null,formula:{kind:'normal',text:"'North'!B93+1"}});
    tall.apply({kind:'sheet.addShape',sheetId:sheet,name:'Lower marker',geometry:'rect',text:'End',
      anchor:{kind:'oneCell',from:{row:72,column:3},width:112,height:36}});
    const pages=tall.readWorkbookView({view:'print',sheet,page:1}).count;
    assert.ok(pages>1);
    const tallBytes=tall.serialize();
    writeFileSync(tallPath,tallBytes);
    const folder=join(directory,'across-pages');mkdirSync(folder);
    await runSplit(tallPath,folder);
    assert.match(await run('panel().innerText'),/North!A1:C93/u);
    assert.deepEqual(readdirSync(folder),[]);
    await shot('V099-whole');
    await pump('control("取消").click()');
    assert.deepEqual(readdirSync(folder),[]);
    const opened=await runSplit(tallPath,folder);
    await pump('control("开始拆分").click()');
    assert.match(await run('statusLine()'),/已导出 1 \/ 1/u);
    assert.deepEqual(readdirSync(folder),['North.xlsx']);
    const copyPath=join(folder,'North.xlsx'),saved=readFileSync(copyPath);
    const out=open('North.xlsx',saved);
    try{
      const [tab]=out.ast().worksheets.values();
      assert.equal(out.ast().worksheets.size,1);
      assert.equal(tab.name,'North');
      const cells=Object.fromEntries(tab.cells.map(c=>[c.reference,c]));
      assert.equal(cells.C15.formula.text,'SUM(B2:B5)');
      assert.equal(cells.C15.content.value,18);
      assert.equal(cells.C93.formula.text,"'North'!B93+1");
      assert.equal(cells.C93.content.value,95);
      assert.equal(tab.drawings[0].name,'Lower marker');
      assert.equal(tab.drawings[0].anchor.from.row,72);
      assert.equal(out.readWorkbookView({view:'foreign-clipboard',sheet:tab.id,range:'B2'}).content.cells[0].style.numberFormat,'0.0000');
    }finally{out.close()}
    console.log('93 rows across',pages,'print pages => one worksheet, C15=18, C93=95, format and shape retained');
    await pump('control("预览结果").click()');
    assert.equal(await run('control("开始拆分").disabled'),true);
    assert.match(await run('statusLine()'),/文件已存在.*North\.xlsx/u);
    await shot('V099-conflict');
    await pump('control("取消").click()');
    assert.deepEqual(readFileSync(copyPath),saved);
    assert.deepEqual(readFileSync(tallPath),tallBytes);
    assert.equal((await api('document.status',{id:opened.id})).revision,opened.revision);
    const blocked=join(project,'Blocked.xlsx'),blockedFolder=join(directory,'blocked');
    tall.apply({kind:'workbook.addSheet',name:'Summary'});
    tall.apply({kind:'sheet.setCell',sheet:'workbook:sheet:2',cell:'A1',value:null,formula:{kind:'normal',text:"'North'!B93+1"}});
    const blockedBytes=tall.serialize();tall.close();
    writeFileSync(blocked,blockedBytes);mkdirSync(blockedFolder);
    await runSplit(blocked,blockedFolder);
    await pump('control("开始拆分").click()');
    assert.match(await run('statusLine()'),/0 \/ 2.*Summary.*跨表依赖.*同一文件/u);
    assert.doesNotMatch(await run('statusLine()'),/Error:/u);
    assert.deepEqual(readdirSync(blockedFolder),[]);
    await shot('V099-refused');
    await pump('control("取消").click()');
    await runSplit(blocked,blockedFolder);
    await pump('control("每个文件的工作表数").value="2";control("每个文件的工作表数").dispatchEvent(new Event("input"))');
    assert.equal(await run('control("开始拆分").disabled'),true);
    await pump('control("预览结果").click()');
    await pump('control("开始拆分").click()');
    assert.match(await run('statusLine()'),/已导出 1 \/ 1/u);
    const group=open('North.xlsx',readFileSync(join(blockedFolder,'North.xlsx')));
    try{
      assert.deepEqual(group.ast().workbook.sheets.map(s=>s.name),['North','Summary']);
      const first=[...group.ast().worksheets.values()][1].cells[0];
      assert.equal(first.formula.text,"'North'!B93+1");
      assert.equal(first.content.value,95);
    }finally{group.close()}
    assert.deepEqual(readFileSync(blocked),blockedBytes);
    console.log('V099 cancel, duplicate, rejected second dependency (zero outputs), regrouped sheets and cross-reference OK');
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
