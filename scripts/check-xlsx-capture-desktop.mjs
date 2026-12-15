// Run with node_modules/.bin/electron scripts/check-xlsx-capture-desktop.mjs <fixture directory>.
import {app,BrowserWindow,nativeImage} from 'electron';
import {buildSync} from 'esbuild';
import assert from 'node:assert/strict';
import {writeFileSync,copyFileSync,mkdtempSync,mkdirSync,readFileSync,realpathSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-capture-')));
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
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:project,name:'V074'});
    const api=(action,args)=>runtime.dispatch(action,{workspace,homeWorkspace:workspace,...args});
    const {id}=await api('document.open',{path});
    const initial=await api('document.mode',{id,edit:true});
    const scope={workspace,id};
    const bundle=buildSync({stdin:{resolveDir:process.cwd(),contents:`
      import {captureTool} from './packages/growth.web/src/ui/sheet-desktop.ts';
      import {sheetCaptureTools} from './packages/growth.web/src/ui/sheet-capture-tools.ts';
      import {OfficeTools} from './packages/growth.web/src/ui/office-ribbon.ts';
      import {Popups} from './packages/growth.web/src/ui/dom.ts';
      const app={popups:new Popups(document.querySelector('#overlays')),language:'zh',tr:k=>k,localRuntime:true,
        act:fn=>{Promise.resolve(fn()).catch(e=>window.failure=String(e))},
        api:(action,params,signal,keepalive,local)=>new Promise((resolve,reject)=>{
          if(window.request)throw new Error('Concurrent request');
          window.request={action,params,local};
          window.deliver=(value,error)=>{window.request=null;if(error)reject(new Error(error));else resolve(value)};
        })};
      const src=document.createElement('canvas');
      src.width=820;src.height=460;
      const ctx=src.getContext('2d');
      ctx.fillStyle='#fff';ctx.fillRect(0,0,src.width,src.height);
      ctx.fillStyle='#15263f';ctx.font='bold 28px Arial';
      ctx.fillText('OUTSIDE',640,55);
      ctx.font='30px Arial';
      [['Key','Label'],['K4','Four'],['K2','Two'],['K1','One'],['K3','Three']].forEach(([a,b],i)=>{
        ctx.fillText(a,100,94+56*i);ctx.fillText(b,350,94+56*i);
      });
      // The hidden test window has no preload. Its only capture source is the synthetic canvas.
      window.captures=[];
      window.mokrew={sheetCapture:async(hide,settings)=>{
        window.captures.push({hide,settings});return {status:'ok',image:src.toDataURL()};
      }};
      window.setup=(scope,sheet,revision)=>{
        const tools=new OfficeTools(app,command=>app.api('document.command',{...scope,command}));
        const view={tools,localData:{scope,current:()=>({id:scope.id,revision,name:'Review.xlsx'})}};
        const read=async fields=>(await app.api('document.preview',{...scope,...fields})).content;
        const batch=commands=>tools.dispatch({kind:'document.batch',commands});
        const selected=()=>window.selection;
        window.choose=(label,cell='H12',local=true)=>{
          window.request=window.failure=null;
          window.selection={sheet,cell,range:cell,writable:true};
          app.localRuntime=local;
          const button=captureTool(view,selected,false,sheetCaptureTools(view,selected,read,batch));
          document.querySelector('#tools').replaceChildren(button);button.click();
          const action=[...document.querySelectorAll('[role^=menuitem]')].find(el=>el.getAttribute('aria-label')===label);
          if(!action)throw Error('Missing menu '+label);
          if(action.disabled){app.popups.closeAll();return false}
          action.click();return true;
        };
      };
      window.dialog=()=>document.querySelector('dialog[open]');
      window.control=name=>[...dialog().querySelectorAll('[aria-label]')].find(el=>el.getAttribute('aria-label')===name);
      window.crop=()=>document.querySelector('.sheet-capture-crop');
      window.preview=()=>document.querySelector('.sheet-capture-preview');
      window.selectTable=()=>{
        const el=control('转换类型');el.value='table';el.dispatchEvent(new Event('change'));
        return [...dialog().querySelectorAll('table tr')].map(r=>[...r.querySelectorAll('input')].map(c=>c.value));
      };
    `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
    const html=join(root,'test.html');
    writeFileSync(html,'<!doctype html><html lang="zh"><body><div id="tools"></div><div id="overlays"></div></body></html>');
    await window.loadFile(html);
    for(const name of ['workbench','panels'])await window.webContents.insertCSS(readFileSync('packages/growth.web/assets/'+name+'.css','utf8'));
    await run(bundle);
    await run('setup(...'+JSON.stringify([scope,sheet,initial.revision])+')');
    const debuggerApi=window.webContents.debugger;
    debuggerApi.attach('1.3');
    const send=(method,params)=>debuggerApi.sendCommand(method,params);
    const wait=async expression=>{
      for(let i=0;i<70;i++){
        if(await run(expression))return;
        await new Promise(r=>setTimeout(r,15));
      }
      throw Error('Timed out on '+expression+' '+await run('window.failure || dialog()?.textContent'));
    };
    let inserted=0,recognitions=0;
    const pump=async expr=>{
      await run(expr);
      let request;
      while((request=await run('window.request'))){
        let value,error;
        if(request.params.view==='screenshot-ocr'){
          assert.equal(request.local,true);
          const png=nativeImage.createFromBuffer(Buffer.from(request.params.pngBase64,'base64'));
          assert.deepEqual(png.getSize(),{width:480,height:280});
          recognitions++;
        }else if(request.action==='document.command')inserted++;
        try{value=await api(request.action,request.params)}catch(e){error=String(e)}
        await run('deliver(...'+JSON.stringify([value,error])+')');
      }
      assert.equal(await run('window.failure'),null);
    };
    const choose=async(label,cell='H12')=>{
      assert.ok(await run('choose(...'+JSON.stringify([label,cell])+')'));
      await wait('!!dialog()');
      await run('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
      assert.ok(await run('dialog().clientWidth>=dialog().scrollWidth'));
      assert.ok(await run('!/(VIP|会员|开通)/i.test(dialog().textContent)'));
    };
    const drag=async(points)=>{
      const origin=await run('(()=>{const b=preview().getBoundingClientRect();return [Math.round(b.left),Math.round(b.top)]})()');
      for(const [index,[dx,dy]] of [...points,points.at(-1)].entries()){
        const end=index===points.length;
        await send('Input.dispatchMouseEvent',{type:end?'mouseReleased':index?'mouseMoved':'mousePressed',
          x:origin[0]+dx,y:origin[1]+dy,buttons:end?0:1,button:'left',clickCount:1});
        await run('new Promise(done=>requestAnimationFrame(()=>done(true)))');
      }
    };
    const escape=async()=>{
      for(const type of ['keyDown','keyUp'])await send('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
      await wait('!dialog()');
    };
    const round='圆角矩形区域截图',custom='自定义区域截图',ocr='截图取字';
    assert.equal(await run('choose("截图取字","H12",false)'),false);
    assert.equal(await run('window.captures.length'),0);
    await choose(round);
    assert.equal(await run('control("完成").disabled'),true);
    await drag([[50,60],[647,241]]);
    assert.deepEqual(await run('[crop().width,crop().height]'),[597,181]);
    await escape();
    assert.equal(inserted,0);
    await run('choose("截屏时隐藏当前窗口")');
    await choose(round);
    assert.equal(await run('window.captures.at(-1).hide'),true);
    await drag([[647,241],[50,60]]);
    assert.equal(await run('crop().getContext("2d").getImageData(0,0,1,1).data[3]'),0);
    assert.equal(inserted,0);
    await pump('control("完成").click()');
    await wait('!dialog()');
    const pathPoints=[[70,60],[520,60],[617,116],[535,233],[156,213]];
    await choose(custom,'J17');
    await drag(pathPoints);
    assert.equal(await run('control("完成").disabled'),true);
    await run('control("闭合轮廓").click()');
    assert.equal(await run('control("完成").disabled'),false,await run('dialog().textContent'));
    await escape();
    assert.equal(inserted,1);
    await choose(custom,'J17');
    await drag([...pathPoints,[70,60]]);
    assert.equal(await run('control("完成").disabled'),false,await run('dialog().textContent'));
    assert.deepEqual(await run('[crop().width,crop().height]'),[547,173]);
    await pump('control("完成").click()');
    await wait('!dialog()');
    assert.equal(inserted,2);
    const extract=async(cell)=>{
      await choose(ocr,cell);
      assert.equal(await run('control("提取文字").disabled'),true);
      await drag([[75,55],[555,335]]);
      await pump('control("提取文字").click()');
      const text=await run('control("校对文字")?.value');
      assert.ok(text,await run('dialog().textContent'));
      assert.ok(text.includes('Four')&&text.includes('Three')&&!text.includes('OUTSIDE'),text);
      return text;
    };
    if(process.platform==='darwin'){
      await extract('D26');
      await escape();
      assert.equal(inserted,2);
      await extract('D26');
      await run('control("校对文字").value="Key Label\\nK4 Four"');
      await pump('control("插入当前文档").click()');
      await wait('!dialog()');
      await extract('H28');
      const rows=await run('selectTable()');
      assert.deepEqual(rows.map(r=>r[1].toLowerCase()),['label','four','two','one','three']);
      assert.equal(rows[0].length,2);
      await run('control("I30").value="Two";control("H31").value="K1";control("I31").value="Corrected"');
      await pump('control("插入当前文档").click()');
      await wait('!dialog()');
      await extract('B4');
      await pump('control("插入当前文档").click()');
      assert.ok(await run('dialog().textContent.includes("目标已有数据")'));
      await escape();
      assert.equal(recognitions,4);
      assert.equal(inserted,4);
    }
    await api('document.save',{id});
    const book=open(file,readFileSync(path));
    try{
      const drawings=book.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings;
      assert.equal(drawings.length,2);
      for(const [index,[row,column,width,height]] of [[12,8,597,181],[17,10,547,173]].entries()){
        const drawing=drawings[index];
        assert.deepEqual(drawing.anchor.from,{row,column,rowOffset:0,columnOffset:0});
        const picture=nativeImage.createFromBuffer(book.readPreviewResource(drawing.resourceId).bytes);
        assert.deepEqual(picture.getSize(),{width,height});
        const pixels=picture.toBitmap();
        assert.equal(pixels[4*(width*height-1)+3],0);
        assert.equal(pixels[4*(Math.floor(height/2)*width+Math.floor(width/2))+3],255);
      }
      if(process.platform==='darwin'){
        const read=cell=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell.value;
        assert.equal(read('B4'),'North Pier');
        assert.equal(read('D26'),'Key Label\nK4 Four');
        assert.equal(read('H28'),'Key');
        assert.equal(read('I28'),'Label');
        assert.equal(read('H31'),'K1');
        assert.equal(read('I30'),'Two');
        assert.equal(read('I31'),'Corrected');
      }
    }finally{book.close()}
    console.log('V-074/075 passed with a synthetic screen, alpha, anchors, explicit commit, Esc, local guard, native reopen. Local Vision passes: '+recognitions);
  }finally{
    window.destroy();
    await runtime.close();
  }
};
const timeout=setTimeout(()=>{console.error('Timed out waiting for screenshot validation');app.exit(1)},90000);
void main().then(()=>0,error=>{console.error(error);return 1}).then(status=>{
  clearTimeout(timeout);
  rmSync(root,{recursive:true,force:true});
  app.exit(status);
});
