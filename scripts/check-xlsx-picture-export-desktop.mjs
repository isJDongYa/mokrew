import {app,BrowserWindow} from 'electron';
import assert from 'node:assert/strict';
import {mkdtempSync,rmSync,readFileSync,readdirSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {tmpdir} from 'node:os';
import {pathToFileURL} from 'node:url';
import {buildSync} from 'esbuild';
const root=mkdtempSync(join(tmpdir(),'mokrew-pic-export-'));
app.setPath('userData',root);app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
async function run(){
  await app.whenReady();
  const {checkPictureExport,savePictureFiles}=await import(pathToFileURL(join(tree,'growth.desktop/dist/sheet-picture-export.js')));
  const window=new BrowserWindow({show:false,width:370,height:650,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  try{
    const exec=v=>window.webContents.executeJavaScript(v);
    const script=buildSync({stdin:{resolveDir:process.cwd(),contents:`
      import {sheetPictureExport,encodeSheetPicture} from './dist/tree/node_modules/@mokrew/growth.web/dist/ui/sheet-picture-export.js';
      import {imageEffect} from './dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-picture-effects.js';
      const create=(w,h)=>{
        const c=document.createElement('canvas');c.width=w;c.height=h;
        const ctx=c.getContext('2d');
        ctx.fillStyle='#987654';ctx.fillRect(1,1,w-1,h-1);
        ctx.fillStyle='#568391';ctx.fillRect(6,1,w-6,h-1);
        return c;
      };
      const images=[create(30,16),create(120,64)].map((c,i)=>({name:'Image '+i,mime:'image/png',base64:c.toDataURL().split(',')[1]}));
      const tools={app:{act:fn=>window.job=fn()},label:a=>a[0]};
      window.mokrew={saveSheetPictures:async data=>{window.batch=data.map(i=>({name:i.name,bytes:Array.from(i.bytes)}));return window.report}};
      const select=()=>({sheet:'s'});
      window.requested=[];
      const read=async r=>{
        if(r.view==='sheet-picture-source'){
          window.requested.push(r.drawingId);
          if(!images[r.drawingId])throw Error('Unexpected source read');
          return images[r.drawingId];
        }
        return {items:[...images.map((img,i)=>({category:'picture',name:'image-'+i,media:'sample-'+i,mime:img.mime,id:i})),
          {category:'picture',name:'vector',media:'sample-2',mime:'image/svg+xml',id:2},
          {category:'cellImage',name:'protected',protected:'locked',media:'sample-3',mime:'image/png',id:3},
          {category:'picture',name:'wmf',media:'sample-4',mime:'image/x-wmf',id:4}]};
      };
      const menu=sheetPictureExport(tools,select,read);
      window.pick=async i=>{menu.menus[i].run();await window.job};
      window.d=()=>document.querySelector('dialog[open]');
      window.set=(label,value)=>{
        const item=d().querySelector('[aria-label="'+label+'"]');
        item.value=value;item.dispatchEvent(new Event('input',{bubbles:true}));
      };
      window.send=async()=>{window.batch=null;d().querySelector('.primary-button').click();
        for(let i=0;i<200&&!window.batch;i++)await new Promise(r=>setTimeout(r,10));return window.batch};
      window.encode=async fmt=>Array.from(await encodeSheetPicture(images[0],fmt));
      window.effect=kind=>{
        const c=create(120,64),ctx=c.getContext('2d');
        const old=c.toDataURL();
        imageEffect(ctx,kind);
        return [c.width,c.height,c.toDataURL()!==old,ctx.getImageData(0,0,1,1).data[3]];
      };
    `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
    await window.loadURL('data:text/html;charset=utf-8,<body></body>');
    for(const file of ['panels','workbench'])await window.webContents.insertCSS(readFileSync('packages/growth.web/assets/'+file+'.css','utf8'));
    await exec(script);
    const directory=join(root,'exports');mkdirSync(directory);
    const queue=async()=>{
      const pending=await exec('send()');
      return checkPictureExport(pending.map(i=>({...i,bytes:Uint8Array.from(i.bytes)})));
    };
    await exec('pick(0)');
    assert.ok(await exec('d().scrollWidth<=d().clientWidth'));
    assert.deepEqual(await exec('requested.slice()'),[0,1]);
    assert.equal(await exec('d().querySelector("summary").textContent'),'已跳过 3');
    assert.match(await exec('d().querySelector("details").textContent'),/vector.*svg.*protected.*wmf/u);
    const originals=await queue();
    assert.deepEqual(originals.map(i=>i.name),['图片 1.png','图片 2.png']);
    assert.deepEqual((await savePictureFiles(directory,originals)).saved,originals.map(i=>i.name));
    for(const f of originals)assert.deepEqual(readFileSync(join(directory,f.name)),Buffer.from(f.bytes));
    assert.deepEqual((await savePictureFiles(directory,originals)).conflicts,originals.map(i=>i.name));
    for(const name of ['../other.png','a\\b.png','x.exe','.file.png','Other.jpg'])
      assert.throws(()=>checkPictureExport([{name,bytes:originals[0].bytes}]));
    await exec('d().close();pick(1)');
    assert.deepEqual(await exec('Array.from(d().querySelector("select").options,item=>item.value)'),['original','png','jpg','bmp']);
    for(const [suffix,signature] of [['ico','00000100'],['xbm','23646566696e6520'],['xpm','2f2a2058504d202a2f'],['pdf','255044462d']]){
      assert.throws(()=>checkPictureExport([{name:'image.'+suffix,bytes:Buffer.from(signature,'hex')}]),/格式/);
      await assert.rejects(exec('encode('+JSON.stringify(suffix)+')'));
    }
    const audit=[];
    for(const format of ['original','png','jpg','bmp']){
      const suffix=format==='original'?'png':format;
      const folder=join(process.env.MOKREW_CHECKLIST_SAVED??root,format);mkdirSync(folder,{recursive:true});
      await exec('set("导出格式",'+JSON.stringify(format)+')');
      const items=await queue();
      assert.deepEqual(items.map(f=>f.name),['图片 1.'+suffix,'图片 2.'+suffix]);
      assert.deepEqual((await savePictureFiles(folder,items)).saved,items.map(i=>i.name));
      assert.deepEqual((await savePictureFiles(folder,items)).conflicts,items.map(i=>i.name));
      for(const [i,item] of items.entries()){
        const bytes=readFileSync(join(folder,item.name));
        assert.deepEqual(bytes,Buffer.from(item.bytes));
        if(format==='original')assert.deepEqual(bytes,Buffer.from(originals[i].bytes));
        if(format==='bmp')assert.equal(bytes.readUInt32LE(2),bytes.length);
        const data=await exec('(async()=>{const blob=new Blob([Uint8Array.from('+JSON.stringify([...bytes])+')]);const bitmap=await createImageBitmap(blob);const c=document.createElement("canvas");c.width=bitmap.width;c.height=bitmap.height;const ctx=c.getContext("2d");ctx.drawImage(bitmap,0,0);return {width:c.width,height:c.height,alpha:ctx.getImageData(0,0,1,1).data[3]}})()');
        assert.deepEqual([data.width,data.height],i?[120,64]:[30,16]);
        assert.equal(data.alpha,['bmp','jpg'].includes(format)?255:0);
        audit.push({format,name:item.name,header:bytes.subarray(0,8).toString('hex'),...data});
      }
    }
    console.log('Original and re-encoded files',JSON.stringify(audit));
    await exec('d().close();pick(2)');
    await exec('set("名称前缀"," QAZ")');
    assert.equal(await exec('d().querySelector(".primary-button").disabled'),true);
    await exec('set("名称前缀","QAZ");set("序列间隔","0")');
    assert.equal(await exec('d().querySelector(".primary-button").disabled'),true);
    await exec('set("序列间隔","1")');
    const names=await queue();
    assert.deepEqual((await savePictureFiles(directory,names)).saved,['QAZ1.png','QAZ2.png']);
    await exec('d().querySelector("[aria-label=取消]").click()');
    assert.equal(readdirSync(directory).length,4);
    for(const key of ['gray','bright','warm']){
      const [width,height,changed,alpha]=await exec('effect('+JSON.stringify(key)+')');
      assert.deepEqual([width,height],[120,64]);
      assert.equal(changed,true,key);
      assert.equal(alpha,0);
    }
    console.log('Worksheet exports preserve file types, dimensions and alpha. Duplicate files and retired formats rejected.');
  }finally{window.destroy()}
}
const timer=setTimeout(()=>app.exit(1),60000);
run().then(()=>0,e=>{console.error(e);return 1}).then(status=>{
  clearTimeout(timer);
  try{rmSync(root,{force:true,recursive:true,maxRetries:5,retryDelay:100})}catch(e){console.error(e);status=1}
  app.exit(status);
});
