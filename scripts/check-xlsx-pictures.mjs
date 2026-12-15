import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync,mkdtempSync,writeFileSync,rmSync} from 'node:fs';
import {crc32,deflateSync} from 'node:zlib';
import {tmpdir} from 'node:os';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {spawn} from 'node:child_process';
import {build} from 'esbuild';
import {unzipSync} from 'fflate';
import {createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const source=readFileSync(join(fixtures,'xlsx-97-native-worksheet-images.xlsx'));
const file='pictures.xlsx',sheetId='workbook:sheet:1',options={preview:false};
const fresh=()=>open(file,source,options);
const queue=s=>s.readWorkbookView({view:'sheet-removable-objects',sheetId,ranges:['A1:XFD1048576'],floatingOnly:true});
const raw=(s,drawingId,expected)=>s.readWorkbookView({view:'sheet-picture-source',sheetId,drawingId,expected});
const batch=(s,commands)=>s.apply({kind:'document.batch',commands});
const drawings=s=>s.ast().worksheets.get(sheetId).drawings;
const initial=fresh();
const {items}=queue(initial);initial.close();
const [a,b,c]=items;
function reopened(s,verify){
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const saved=open(file,bytes,options);try{verify(saved,unzipSync(bytes))}finally{saved.close()}
  }
}
test('Picture projection is pinned to worksheet objects and refuses arbitrary parts, non-pictures and stale versions',()=>{
  const s=fresh(),{expected}=queue(s);
  assert.deepEqual(items.map(i=>i.category),['picture','picture','shape']);
  assert.equal(raw(s,a.id).base64,raw(s,b.id).base64);
  assert.equal(raw(s,a.id).mime,'image/png');
  for(const id of [c.id,'xl/workbook.xml','xl/media/station-reference-floating.png'])assert.throws(()=>raw(s,id));
  assert.equal(raw(s,sheetId+':cell:B2').mime,'image/png');
  s.apply({kind:'sheet.setDrawingRotation',sheetId,drawingId:a.id,rotation:90});
  assert.throws(()=>raw(s,a.id,expected),{code:'XLSX_STALE_REVISION'});
  s.close();
});
test('Replacing shared picture media leaves other anchors, alternative text, title and untouched cell images intact',()=>{
  const s=fresh(),before=drawings(s),other=raw(s,b.id),first=raw(s,a.id);
  const replace=(drawingId,name)=>({kind:'sheet.replaceDrawingImage',sheetId,drawingId,mimeType:'image/png',
    dataBase64:readFileSync(join(fixtures,name)).toString('base64')});
  const one=replace(a.id,'xlsx-97-new-floating.png'),two=replace(b.id,'xlsx-97-replacement.png');
  s.apply(one);
  reopened(s,(book,parts)=>{
    assert.equal(raw(book,a.id).base64,one.dataBase64);assert.deepEqual(raw(book,b.id),other);
    assert.deepEqual(drawings(book).slice(1),before.slice(1));assert.ok(parts[a.media]);
  });
  s.apply(two);
  reopened(s,(book,parts)=>{
    assert.equal(raw(book,b.id).base64,two.dataBase64);assert.equal(parts[a.media],undefined);
    assert.ok(parts['xl/media/station-reference-cell.png']);
    assert.deepEqual(drawings(book).map(i=>[i.id,i.title,i.alt,i.anchor]),before.map(i=>[i.id,i.title,i.alt,i.anchor]));
  });
  s.undo();s.undo();assert.deepEqual(raw(s,a.id),first);s.close();
});

// A second, differently proportioned source for group budgets and crop bounds.
function testPng(){
  function chunk(tag,data){
    const bytes=Buffer.alloc(12+data.length);
    bytes.writeUInt32BE(data.length);bytes.write(tag,4);data.copy(bytes,8);
    bytes.writeUInt32BE(crc32(bytes.subarray(4,-4)),bytes.length-4);
    return bytes;
  }
  const width=90,height=80,header=Buffer.alloc(13);
  header.writeUInt32BE(width);header.writeUInt32BE(height,4);header[8]=8;header[9]=2;
  const line=Buffer.alloc(1+width*3);
  line.fill(85,1,145);line.fill(148,145);
  return Buffer.concat([Buffer.from([137,80,78,71,13,10,26,10]),chunk('IHDR',header),
    chunk('IDAT',deflateSync(Buffer.concat(Array(height).fill(line)))),chunk('IEND',Buffer.alloc(0))]);
}
if(process.env.XLSX_TEST_CHROME)test('V077–080, V084–091 and V113–118 browser previews, batch commands, save/reopen and undo',async()=>{
  const s=fresh();
  const payload={snapshot:queue(s),images:[a,b].map(item=>raw(s,item.id)),sheetId};
  s.apply({kind:'sheet.setDrawingRotation',sheetId,drawingId:a.id,rotation:90});
  payload.rotated=queue(s);s.undo();
  s.apply({kind:'sheet.replaceDrawingImage',sheetId,drawingId:b.id,mimeType:'image/png',dataBase64:testPng().toString('base64')});
  payload.varied={snapshot:queue(s),images:[a,b].map(item=>raw(s,item.id))};
  const mixed=s.compile({mode:'full'}).bytes;
  s.close();
  const browser=await runBrowser(payload);
  assert.equal(browser.length,23);
  const turned=browser.pop(),rotated=fresh();
  rotated.apply({kind:'sheet.setDrawingRotation',sheetId,drawingId:a.id,rotation:90});
  batch(rotated,turned.commands);
  reopened(rotated,saved=>{
    assert.equal(drawings(saved)[0].rotation,180);
    assert.equal(raw(saved,b.id).base64,payload.images[1].base64);
  });
  rotated.undo();assert.equal(drawings(rotated)[0].rotation,90);rotated.close();
  for(const [index,{commands,images}] of browser.entries()){
    const varied=[3,6].includes(index);
    const session=varied?open(file,mixed,options):fresh();
    if(index>=12){
      session.apply({kind:'sheet.setDrawingCrop',sheetId,drawingId:a.id,crop:{left:.1,top:.1,right:.1,bottom:.1}});
      assert.equal(commands.length,1);assert.equal(commands[0].drawingId,a.id);
    }
    const before=drawings(session),selected=commands.filter(cmd=>cmd.drawingId===a.id);
    if(commands.length){
      batch(session,commands);
      reopened(session,(saved,parts)=>{
        const after=drawings(saved);
        assert.deepEqual(after[2],before[2]);
        assert.deepEqual(after.map(x=>x.anchor),before.map(x=>x.anchor));
        assert.ok(parts['xl/media/station-reference-cell.png']);
        if(index>=12){
          assert.deepEqual(after[0].crop,before[0].crop);assert.deepEqual(after[1],before[1]);
          assert.equal(raw(saved,b.id).base64,payload.images[1].base64);assert.ok(parts[a.media]);
        }
        if(index===0)assert.deepEqual(after.slice(0,2).map(i=>i.rotation),[270,270]);
        if(index===8){assert.equal(after[0].rotation,90);assert.deepEqual(after[1],before[1])}
        if(index===6){
          assert.ok(after[0].crop);assert.notDeepEqual(after[0].crop,after[1].crop);
          assert.equal(raw(saved,a.id).base64,payload.images[0].base64);
          assert.equal(raw(saved,b.id).base64,payload.varied.images[1].base64);
        }
        for(const cmd of selected)if(cmd.kind==='sheet.replaceDrawingImage'){
          const image=raw(saved,a.id);assert.equal(image.base64,cmd.dataBase64);assert.equal(image.base64,images[0].base64);
        }
        if(!commands.some(cmd=>cmd.drawingId===b.id))assert.deepEqual(raw(saved,b.id),(varied?payload.varied:payload).images[1]);
      });
      session.undo();assert.deepEqual(drawings(session),before);assert.equal(raw(session,a.id).base64,payload.images[0].base64);
      if(index>=12)reopened(session,saved=>{
        assert.deepEqual(drawings(saved),before);assert.equal(raw(saved,a.id).base64,payload.images[0].base64);
      });
    }else assert.ok([1,4].includes(index),'expected an actual edit for '+index);
    session.close();
  }
});
async function runBrowser(payload){
  const base='./dist/tree/node_modules/@mokrew/growth.web/dist/ui/';
  const bundle=await build({stdin:{contents:"export * from '"+base+"sheet-picture-tools.js';export * from '"+base+"sheet-picture-effects.js';export * from '"+base+"sheet-picture-export.js'",resolveDir:process.cwd()},
    globalName:'tools',format:'iife',platform:'browser',bundle:true,write:false});
  const css=['workbench','panels'].map(k=>readFileSync('packages/growth.web/assets/'+k+'.css','utf8')).join('\n');
  const folder=mkdtempSync(join(tmpdir(),'xlsx-picture-dialog-'));
  try{
    const page=join(folder,'picture.html');
    writeFileSync(page,'<!doctype html><meta charset="utf-8"><style>'+css+'</style><body><script>'+
      bundle.outputFiles[0].text+'</script><script>('+run.toString()+')('+JSON.stringify(payload)+')</script></body>');
    const chrome=spawn(process.env.XLSX_TEST_CHROME,[
      '--headless=new','--disable-extensions','--disable-background-networking','--disable-sync','--no-first-run',
      '--no-default-browser-check','--user-data-dir='+join(folder,'profile'),'--window-size=1240,860',
      '--remote-debugging-pipe','about:blank',
    ],{stdio:['ignore','ignore','ignore','pipe','pipe']});
    const done=new Promise(resolve=>chrome.once('exit',resolve));
    let id=0,buffer='';
    const pending=new Map();
    chrome.stdio[4].setEncoding('utf8');
    chrome.stdio[4].on('data',chunk=>{
      buffer+=chunk;
      for(let i;(i=buffer.indexOf('\0'))>=0;){
        const result=JSON.parse(buffer.slice(0,i));
        buffer=buffer.slice(i+1);
        pending.get(result.id)?.(result);
        pending.delete(result.id);
      }
    });
    const send=(method,params,sessionId)=>new Promise((resolve,reject)=>{
      const next=++id,timer=setTimeout(()=>reject(Error('Chrome did not answer '+method)),12000);
      pending.set(next,msg=>{clearTimeout(timer);if(msg.error)reject(Error(msg.error.message));else resolve(msg.result)});
      chrome.stdio[3].write(JSON.stringify({id:next,method,params,sessionId})+'\0');
    });
    try{
      const {targetId}=await send('Target.createTarget',{url:'about:blank'});
      const {sessionId}=await send('Target.attachToTarget',{targetId,flatten:true});
      await send('Page.navigate',{url:pathToFileURL(page).href},sessionId);
      for(let i=0;i<450;i++){
        await new Promise(resolve=>setTimeout(resolve,90));
        const result=await send('Runtime.evaluate',{expression:'document.body?.innerText',returnByValue:true},sessionId);
        const data=result.result.value??'';
        if(data.startsWith('PICTURES_ERROR'))throw Error(data);
        if(data.startsWith('PICTURES_OK '))return JSON.parse(Buffer.from(data.slice(12),'base64').toString('utf8'));
        if(i===449)throw Error(data.slice(-400));
      }
    }finally{
      if(chrome.exitCode===null)chrome.kill();
      await done;
    }
  }finally{rmSync(folder,{force:true,recursive:true,maxRetries:2})}
}

async function run({snapshot,images,sheetId,varied,rotated}){
  let index=0;
  try{
    const wait=ms=>new Promise(r=>setTimeout(r,ms));
    const check=(ok,why)=>{if(!ok)throw Error(why)};
    const d=()=>document.querySelector('dialog[open]'),control=k=>d().querySelector('[aria-label="'+k+'"]');
    const update=(k,v)=>{const input=control(k);input.value=String(v);input.dispatchEvent(new Event('input',{bubbles:true}))};
    const file=picture=>Uint8Array.from(atob(picture.base64),x=>x.charCodeAt(0));
    const pixels=async picture=>{
      const bitmap=await createImageBitmap(new Blob([file(picture)],{type:picture.mime}));
      const canvas=document.createElement('canvas');canvas.width=bitmap.width;canvas.height=bitmap.height;
      const ctx=canvas.getContext('2d');ctx.drawImage(bitmap,0,0);bitmap.close();
      return {width:canvas.width,height:canvas.height,bytes:file(picture).length,values:ctx.getImageData(0,0,canvas.width,canvas.height).data};
    };
    const original=await pixels(images[0]),result=[];
    const read=async request=>{
      const data=[3,6].includes(index)?varied:{snapshot,images};
      return request.view==='sheet-picture-source'?data.images.find(i=>i.id===request.drawingId):data.snapshot;
    };
    const tool={app:{act:fn=>fn(),language:'zh-CN',tr:key=>key==='confirm'?'确认':'取消'},label:([name])=>name};
    let outputs,written;
    const effects=tools.sheetPictureEffects(tool);
    const queue=tools.sheetPictureTools(tool,()=>({sheet:sheetId,range:index>=12?'G5':'D5'}),read,async c=>{written=c},
      effects,async images=>{outputs=images},images[0].id);
    const draw=(x,y,u=x,v=y)=>{
      const canvas=d().querySelector('canvas'),rect=canvas.getBoundingClientRect();
      canvas.setPointerCapture=()=>{};
      for(const [type,px,py] of [['pointerdown',x,y],['pointermove',u,v],['pointerup',u,v]])
        canvas.dispatchEvent(new PointerEvent(type,{pointerId:1,
          clientX:rect.left+rect.width*px,clientY:rect.top+rect.height*py,bubbles:true}));
    };
    const canvasValues=()=>d().querySelector('canvas').getContext('2d').getImageData(0,0,120,64).data;
    await queue[13].run();await wait(160);
    update('效果预设',2);await wait(160);
    const gray=canvasValues();
    check(gray[0]===gray[1]&&gray[1]===gray[2],'grayscale');
    control('查看原图').click();check(canvasValues().every((x,i)=>x===original.values[i]),'compare source');
    control('查看结果').click();await wait(50);check(canvasValues()[0]===gray[0],'compare effect');
    control('取消').click();check(!written,'cancel effect');
    await queue[21].run();await wait(150);
    draw(.5,.25,.5,.75);await wait(170);control('取消').click();check(!written,'cancel repair');
    for(index=0;index<queue.length;index++){
      outputs=written=undefined;
      await queue[index].run();await wait(130);
      check(d().scrollWidth<=d().clientWidth,'horizontal overflow');
      if(index===0)update('旋转方向',-90);
      if([1,2,3,4].includes(index)){
        const boxes=[...d().querySelectorAll('input[type=checkbox][aria-label^="选择 "]')];
        check(boxes.length===2&&boxes[0].checked&&!boxes[1].checked,'selected drawing only');
        if(index!==1){
          control('全选').click();
          check(boxes.every(box=>box.checked),'expand to both pictures');
        }
      }
      if(index===1){control('仅选区').click();update('分辨率',150)}
      if(index===2){
        update('目标体积',.01);await wait(130);check(control('应用到所选图片').disabled&&d().innerText.includes('最小编码'),'impossible target');
        update('目标体积',.12);
      }
      if(index===3){
        update('压缩方式','each');update('压缩方式','total');update('目标体积',.05);await wait(130);
        check(control('应用到所选图片').disabled&&d().innerText.includes('超过总量目标'),'impossible total');
        update('目标体积',.3);
      }
      if(index===4)update('分辨率',72);
      if(index===5){update('宽度 (px)',60);check(control('高度 (px)').value==='32','ratio')}
      if(index===6){update('宽度 (px)',76);update('高度 (px)',40)}
      if(index===7){update('校正角度 (°)',7);update('宽度 (px)',80);update('高度 (px)',50);control('仅选区').click()}
      if(index===9){draw(.5,.5);control('同步蒙版到所选图片').click()}
      if(index>=12)check(d().querySelectorAll('input[type=radio]').length===1,'single selection');
      if(index===20){
        update('选区工具','sample');draw(.8,.4);await wait(150);
        const right=(32*120+92)*4;
        check(canvasValues()[right+3]===0&&canvasValues()[3]===255,'transparent sampled background');
        update('背景','solid');update('背景颜色','#123456');await wait(160);
        check(canvasValues()[right]===18&&canvasValues()[right+3]===255,'solid background');
        update('背景','image');
        const transfer=new DataTransfer();
        transfer.items.add(new File([file(varied.images[1])],'background.png',{type:'image/png'}));
        const input=control('选择背景图片');input.files=transfer.files;input.dispatchEvent(new Event('change'));await wait(180);
        check(canvasValues()[right]===148,'custom background');
        update('背景','transparent');update('选区工具','eraser');draw(.8,.5);
      }
      if(index===21){
        check(control('画笔大小 (px)').value==='20','brush size');
        update('选区工具','rectangle');draw(.45,.25,.55,.75);await wait(160);
        check(canvasValues().some((v,i)=>v!==original.values[i]),'rectangle repair');
        control('撤销上一笔').click();await wait(160);
        check(canvasValues().every((v,i)=>v===original.values[i]),'undo repair preview');
        update('选区工具','brush');draw(.5,.15,.5,.85);await wait(160);
        update('选区工具','eraser');update('画笔大小 (px)',10);draw(.5,.5);
      }
      if(index===10){update('文字','AB');update('字号 (px)',36);update('颜色','#000000');update('位置',4)}
      if(index===11){
        const transfer=new DataTransfer();
        transfer.items.add(new File([file(images[0])],'mark.png',{type:'image/png'}));
        const input=control('添加水印图片');input.files=transfer.files;input.dispatchEvent(new Event('change'));
        update('大小 (%)',25);update('透明度 (%)',25);update('位置',4);
      }
      await wait(240);
      check(!written,'unexpected writes during preview');
      check(!control('导出处理结果').disabled,'export disabled '+d().innerText);
      control('导出处理结果').click();await wait(15);
      check(outputs?.length===(index>=12||[1,7,8].includes(index)?1:2),'wrong selection '+outputs?.length);
      check(!written,'export mutated document');
      const p=await pixels(outputs[0]);
      if(index===0||index===8){
        check(p.width===64&&p.height===120,'rotation');
        const start=index===0?119:0;
        for(let i=0;i<3;i++)check(p.values[i]===original.values[4*start+i],'rotation direction');
      }
      if(index===2)check(outputs.every(q=>file(q).length<.12*1024),'per picture target');
      if(index===3)check(p.bytes+file(outputs[1]).length<.3*1024&&d().innerText.includes('目标差额'),'total target');
      if(index===5)check(p.width===60&&p.height===32,'resize');
      if(index===6){
        const q=await pixels(outputs[1]),before=await pixels(varied.images[1]);
        check(before.width===90&&before.height===80&&p.width===76&&p.height===40&&q.width===76&&q.height===40,'crop');
      }
      if(index===7)check(p.width===80&&p.height===50,'correction');
      if(index===9)check(p.values[(32*120+60)*4+3]===0&&p.values[3]===255,'transparent mask');
      if(index>=10)check(p.values.some((x,i)=>x!==original.values[i]),'unchanged pixels');
      if(index>=12&&index<20){
        const n=index===18?2:index===19?4:1;
        check(p.width===n*120&&p.height===n*64,'effect size');
        check(p.values.every((v,i)=>i%4!==3||v===255),'opaque alpha');
      }
      if(index===20)check(p.values[(32*120+92)*4+3]===255&&p.values[(12*120+92)*4+3]===0,'cutout and eraser');
      if(index===21){
        const edge=(16*120+59)*4,untouched=(32*120+59)*4;
        check(p.values[edge]!==original.values[edge]&&p.values[untouched]===original.values[untouched],'repair and eraser');
        check(p.values[0]===original.values[0]&&p.values[3]===255,'repair boundary');
      }
      if(index===11)check(p.values[0]===original.values[0],'watermark moved to corner');
      const commit=control('应用到所选图片');
      if(commit.disabled)control('取消').click();else commit.click();
      await wait(15);check(!d(),'non-closing dialog');
      result.push({commands:written??[],images:outputs});
    }
    const selection=()=>({sheet:sheetId,range:'D5'});
    const save=tools.sheetPictureExport(tool,selection,read);
    const activeRead=async r=>r.view==='sheet-removable-objects'?rotated:read(r);
    const turn=tools.sheetPictureTools(tool,selection,activeRead,async c=>{written=c},effects,save.open);
    written=undefined;await turn[8].run();await wait(220);
    check(d().querySelector('canvas').width===120,'cumulative rotation dimensions');
    const preview=canvasValues();
    check(preview[0]===original.values[119*4],'cumulative rotation orientation');
    control('导出处理结果').click();await wait(100);
    const modals=document.querySelectorAll('dialog[open]');
    check(modals.length===2&&modals[1].innerText.includes('120 × 64'),'export modal');
    modals[1].querySelector('[aria-label="取消"]').click();await wait(30);
    check(!written&&d(),'cancel export without closing editor');
    control('应用到所选图片').click();await wait(30);
    check(written?.length===1&&written[0].rotation===180,'cumulative command');
    result.push({commands:written});
    document.body.innerText='PICTURES_OK '+btoa(unescape(encodeURIComponent(JSON.stringify(result))));
  }catch(error){document.body.innerText='PICTURES_ERROR '+index+' '+error.stack}
}
