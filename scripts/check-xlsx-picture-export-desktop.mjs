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
      import {sheetPictureExport,encodeSheetPicture} from './packages/growth.web/src/ui/sheet-picture-export.ts';
      import {imageEffect} from './packages/growth.web/src/ui/sheet-picture-effects.ts';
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
    for(const format of ['png','jpg','ico','bmp','xbm','xpm']){
      const bytes=Buffer.from(await exec('encode('+JSON.stringify(format)+')'));
      checkPictureExport([{name:'test.'+format,bytes}]);
      if(format==='ico'){
        assert.equal(bytes.readUInt16LE(4),10);
        assert.deepEqual(Array.from({length:10},(_,i)=>bytes[6+i*16]||256),[16,24,32,48,64,72,80,96,128,256]);
        for(let i=0;i<10;i++){
          const offset=bytes.readUInt32LE(18+i*16);
          assert.equal(bytes.readUInt32BE(offset),0x89504e47);
          assert.equal(bytes.readUInt32BE(offset+16),bytes[6+i*16]||256);
        }
      }
      if(format==='bmp')assert.equal(bytes.readUInt32LE(2),bytes.length);
      if(format==='xbm')assert.ok(bytes.toString().includes('image_width 30'));
      if(format==='xpm')assert.ok(bytes.toString().includes('___ c None'));
    }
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
    for(const key of ['document','gray','sharpen','smooth','bright','warm','double','quad']){
      const k=key==='double'?2:key==='quad'?4:1;
      const [width,height,changed,alpha]=await exec('effect('+JSON.stringify(key)+')');
      assert.deepEqual([width,height],[120*k,64*k]);
      if(key!=='smooth')assert.equal(changed,true,key);
      assert.equal(alpha,0);
    }
    console.log('V081–083: two files, six formats, ten ICO sizes, duplicate path and sequence checks. Eight local filters verified.');
  }finally{window.destroy()}
}
const timer=setTimeout(()=>app.exit(1),60000);
run().then(()=>0,e=>{console.error(e);return 1}).then(status=>{
  clearTimeout(timer);
  try{rmSync(root,{force:true,recursive:true,maxRetries:5,retryDelay:100})}catch(e){console.error(e);status=1}
  app.exit(status);
});
