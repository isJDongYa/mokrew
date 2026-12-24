/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
// Independent headless rasterizer for native-command controls. It never opens
// a Mokrew page, loads a PPTX output, or imports any UI painting component.
const {app,BrowserWindow}=require('electron');
const {readFileSync,writeFileSync}=require('node:fs');
const {join}=require('node:path');
const dir=app.getPath('userData');
app.whenReady().then(async()=>{
  const view=new BrowserWindow({show:false,webPreferences:{sandbox:true,contextIsolation:true,nodeIntegration:false}});
  view.webContents.session.webRequest.onBeforeRequest({urls:['http://*/*','https://*/*','file://*/*']},(_details,done)=>done({cancel:true}));
  await view.loadURL('about:blank');
  const data=JSON.parse(readFileSync(join(dir,'request.json'),'utf8'));
  async function paint({svg,path,width,height}){
    const canvas=document.createElement('canvas');canvas.width=width;canvas.height=height;
    const ctx=canvas.getContext('2d');
    if(svg){
      const image=new Image();
      image.src='data:image/svg+xml;base64,'+svg;await image.decode();
      if(image.width*2!==width||image.height*2!==height)throw Error('unexpected intrinsic SVG viewport');
      ctx.drawImage(image,0,0,width,height);
    }else{
      ctx.fillStyle='#D54D28';
      ctx.fill(new Path2D(path));
    }
    return canvas.toDataURL('image/png').split(',')[1];
  }
  const png=await view.webContents.executeJavaScript('('+paint.toString()+')('+JSON.stringify(data)+')');
  writeFileSync(join(dir,'png'),Buffer.from(png,'base64'),{flag:'wx'});
  view.destroy();app.quit();
}).catch(error=>{console.error(error);app.exit(1)});
