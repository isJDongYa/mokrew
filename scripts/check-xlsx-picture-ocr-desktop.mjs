// Run with node_modules/.bin/electron scripts/check-xlsx-picture-ocr-desktop.mjs <fixture directory>.
import {app,BrowserWindow,nativeImage} from 'electron';
import {buildSync} from 'esbuild';
import assert from 'node:assert/strict';
import {writeFileSync,copyFileSync,mkdtempSync,mkdirSync,readFileSync,realpathSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-picture-ocr-')));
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

  const window=new BrowserWindow({show:false,width:1080,height:880,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  const run=expression=>window.webContents.executeJavaScript(expression).catch(async error=>{
    const hint=await window.webContents.executeJavaScript('window.failure??document.querySelector("dialog[open]")?.textContent');
    throw new Error(expression.slice(0,72)+' failed. '+hint,{cause:error});
  });
  window.webContents.on('console-message',details=>{if(details.level==='error')console.error(details.message)});
  try{
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:project,name:'V093'});
    const api=(action,args)=>runtime.dispatch(action,{workspace,homeWorkspace:workspace,...args});
    const {id}=await api('document.open',{path});
    const initial=await api('document.mode',{id,edit:true});
    const scope={workspace,id};
    const bundle=buildSync({stdin:{resolveDir:process.cwd(),contents:`
      import {sheetPictureOcr} from './packages/growth.web/src/ui/sheet-picture-ocr.ts';
      import {OfficeTools} from './packages/growth.web/src/ui/office-ribbon.ts';
      import {Popups} from './packages/growth.web/src/ui/dom.ts';
      Object.defineProperty(navigator,'clipboard',{value:{writeText:async value=>window.copied=value}});
      const app={popups:new Popups(document.querySelector('#overlays')),language:'zh',tr:k=>k,localRuntime:true,
        act:fn=>{Promise.resolve(fn()).catch(e=>window.failure=String(e))},
        api:(action,params,signal,keepalive,local)=>new Promise((resolve,reject)=>{
          if(window.request)throw new Error('Concurrent request');
          window.request={action,params,local};
          window.deliver=(value,error)=>{window.request=null;if(error)reject(new Error(error));else resolve(value)};
        })};
      window.setup=(scope,sheet)=>{
        const tools=new OfficeTools(app,command=>app.api('document.command',{...scope,command}));
        const view={tools,localData:{scope,current:()=>({id:scope.id,name:'Review.xlsx'})}};
        const read=async fields=>(await app.api('document.preview',{...scope,...fields})).content;
        const batch=commands=>tools.dispatch({kind:'document.batch',commands});
        const selected=()=>({sheet,cell:'H12',range:'H12',writable:true});
        window.choose=label=>{
          window.request=window.failure=null;
          app.popups.menu(document.querySelector('button'),sheetPictureOcr(view,selected,read,batch));
          const action=[...document.querySelectorAll('[role=menuitem]')].find(el=>el.getAttribute('aria-label')===label);
          action.click();
        };
      };
      window.dialog=()=>document.querySelector('.sheet-picture-ocr[open]');
      window.control=name=>[...dialog().querySelectorAll('[aria-label]')].find(el=>el.getAttribute('aria-label')===name);
      window.fill=(name,value)=>{const el=control(name);el.value=value;el.dispatchEvent(new Event('input',{bubbles:true}))};
      window.load=ids=>{
        const files=new DataTransfer();
        for(const id of ids){
          const bitmap=document.createElement('canvas');bitmap.width=690;bitmap.height=235;
          const ctx=bitmap.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,690,235);
          ctx.fillStyle='#142036';ctx.font='32px Arial';
          const samples={
            table:[['Key','Batch','Score'],['Zinc','A','3'],['River','B','8']],
            names:[['姓名','编号'],['张三','0012']],
            text:[['First line'],['Second line']],second:[['Page Two'],['Final line']],
          };
          samples[id].forEach((row,r)=>row.forEach((v,c)=>ctx.fillText(v,25+c*225,55+r*64)));
          files.items.add(new File([Uint8Array.from(atob(bitmap.toDataURL().split(',')[1]),c=>c.charCodeAt(0))],id+'.png',{type:'image/png'}));
        }
        const input=control('添加本机图片');input.files=files.files;input.dispatchEvent(new Event('change'));
        control('开始本机识别').click();
      };
    `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
    const html=join(root,'test.html');
    writeFileSync(html,'<!doctype html><html lang="zh"><body><button>图片</button><div id="overlays"></div></body></html>');
    await window.loadFile(html);
    for(const name of ['workbench','panels','path-picker'])await window.webContents.insertCSS(readFileSync('packages/growth.web/assets/'+name+'.css','utf8'));
    await run(bundle);
    await run('setup(...'+JSON.stringify([scope,sheet])+')');
    let scans=0;
    const pump=async expr=>{
      await run(expr);
      for(let i=0;i<500;i++){
        const request=await run('window.request');
        if(!request){
          if(await run('!dialog()||!control("开始本机识别").disabled'))break;
          await new Promise(done=>setTimeout(done,10));continue;
        }
        const {action,params}=request;
        if(params.view==='screenshot-ocr'){
          assert.equal(request.local,true);
          const {width,height}=nativeImage.createFromBuffer(Buffer.from(params.pngBase64,'base64')).getSize();
          assert.ok(width===690&&height===235||width===210&&height%64===0);
          scans++;
        }else assert.ok(!JSON.stringify(params).includes('iVBORw0K'),'Source PNG leaked beyond recognition');
        let value,error;
        try{value=await api(action,params)}catch(e){error=String(e)}
        await run('deliver(...'+JSON.stringify([value,error])+')');
      }
      assert.equal(await run('window.failure'),null);
    };
    const choose=async(label,files)=>{
      await run('choose('+JSON.stringify(label)+')');
      assert.ok(await run('!!dialog()'));
      assert.ok(await run('!/(VIP|会员|开通)/i.test(dialog().textContent)'));
      await pump('load('+JSON.stringify(files)+')');
      assert.ok(await run('dialog().scrollWidth<=dialog().clientWidth'));
      assert.equal(await run('control("添加本机图片").files.length'),0);
    };
    const submit=async label=>{
      await pump('control('+JSON.stringify(label)+').click()');
      assert.equal(await run('!!dialog()'),false,await run('dialog()?.querySelector("output").textContent'));
    };
    if(process.platform!=='darwin'){console.log('Skipped. Local Vision requires macOS.');return}
    await choose('图片提取文字',['text']);
    assert.match(await run('control("校对文字")?.value'),/First line/i);
    await run('fill("校对文字","Checked");fill("插入位置","G24");control("复制文字").click()');
    assert.equal(await run('window.copied'),'Checked');
    assert.equal((await api('document.status',{id})).revision,initial.revision);
    await submit('确认插入');
    await choose('图片转为表格',['table']);
    assert.equal(await run('dialog().querySelectorAll("table tr").length'),3);
    assert.deepEqual(await run('[...dialog().querySelectorAll("table tr")].map(row=>[...row.querySelectorAll("input")].map(c=>c.value))'),
      [['Key','Batch','Score'],['Zinc','A','3'],['River','B','8']]);
    await run('fill("A1","Key + Batch");fill("B1","");fill("合并区域","A1:B1");control("合并").click()');
    assert.equal(await run('dialog().querySelector("td").colSpan'),2);
    await run('fill("A2","0012");fill("新工作表名","OCR")');
    await submit('写入新工作表');
    await api('document.save',{id});
    const book=open(file,readFileSync(path));
    try{
      const read=(cell,sheetId=sheet)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell.value;
      assert.equal(read('G24'),'Checked');
      const result=book.readWorkbookView({view:'workbench'}).workbook.sheets.find(s=>s.name==='OCR');
      assert.equal(result.merges[0].reference,'A1:B1');
      assert.equal(read('A2',result.id),'0012');
      assert.equal(read('C2',result.id),3);
      assert.equal(read('C3',result.id),8);
      assert.equal(read('B3',result.id),'B');
      assert.equal(result.drawings.length,0);
    }finally{book.close()}
    console.log('Local OCR and table import, clipboard isolation, merge and typed values checked. Scans',scans);
  }finally{window.destroy();await runtime.close()}
};
const timeout=setTimeout(()=>{console.error('Timed out waiting for local OCR validation');app.exit(1)},90000);
void main().then(()=>0,error=>{console.error(error);return 1}).then(status=>{
  clearTimeout(timeout);
  rmSync(root,{recursive:true,force:true});
  app.exit(status);
});
