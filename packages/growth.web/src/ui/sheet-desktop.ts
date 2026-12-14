import {button,element} from './dom.js';
import {localPanel} from './sheet-local-panels.js';
import type {OfficeView,SheetSelection} from './office-workbench.js';

export function windowTools(view:OfficeView){
  const {tools}=view;
  const invoke=window.mokrew?.sheetWindow;
  const act=(mode:string)=>tools.app.act(async()=>{await invoke?.(mode)});
  const disabled=!view.openSheetWindow||!invoke;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  return [
    tools.action(['新建窗口','New window'],'app-window',()=>tools.app.act(view.openSheetWindow!),{disabled}),
    tools.menu(['重排窗口','Arrange windows'],'panels-top-left',[
      ...[['vertical','垂直平铺','Tile vertically'],['horizontal','水平平铺','Tile horizontally'],['cascade','层叠','Cascade']].map(
        ([mode,zh,en])=>({label:t(zh!,en!),run:()=>act(mode!),disabled}))]),
    tools.action(['并排查看','View side by side'],'columns-2',()=>act('pair'),{disabled}),
    tools.action(['同步滚动','Synchronous scrolling'],'arrow-down-up',anchor=>tools.app.act(async()=>{
      const result=await invoke?.('sync');anchor.setAttribute('aria-pressed',String(!!result?.[0]?.linked));
    }),{disabled}),
    tools.action(['重设窗口位置','Reset window position'],'move',()=>act('reset'),{disabled}),
    ...(tools.app.sheetWindow?[tools.action(['关闭窗口','Close window'],'x',()=>window.close())]:[]),
    tools.action(['切换窗口','Switch window'],'panels-top-left',anchor=>tools.app.act(async()=>{
      const windows=await invoke?.('list');
      if(!windows?.length)return;
      tools.app.popups.menu(anchor,windows.map(w=>({label:w.title,checked:w.focused,
        run:()=>tools.app.act(async()=>{await invoke?.('focus',w.id)})})));
    }),{disabled}),
  ];
}

export function captureTool(view:OfficeView,selected:()=>SheetSelection|undefined,locked:boolean){
  const {tools}=view;
  const capture=window.mokrew?.sheetCapture;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const pref='mokrew:sheet:capture-hide';
  const hidden=localStorage.getItem(pref)==='1';
  let control:HTMLButtonElement;
  async function start(mode:string){
    const selection=selected();
    if(!capture||!selection)return;
    const info=await capture(localStorage.getItem(pref)==='1',false);
    if(!info.image){
      const p=localPanel(tools,control,t('屏幕录制权限','Screen recording permission'),t('系统设置','System settings'),async()=>{
        await capture!(false,true);p.close();
      });
      p.body.append(element('p','',t('需在系统隐私与安全性设置中允许屏幕录制，授权后请重试。','Allow screen recording in Privacy & Security, then retry.')));
      p.open();return;
    }
    const image=new Image();
    image.src=info.image;await image.decode();
    const canvas=element('canvas','sheet-capture-preview');
    const ratio=Math.min(1,860/image.width,500/image.height);
    canvas.width=Math.round(image.width*ratio);canvas.height=Math.round(image.height*ratio);
    const ctx=canvas.getContext('2d')!;
    let rect={x:0,y:0,w:canvas.width,h:canvas.height};
    const path=(c:CanvasRenderingContext2D,x:number,y:number,w:number,h:number)=>{
      c.beginPath();
      if(mode==='ellipse')c.ellipse(x+w/2,y+h/2,w/2,h/2,0,0,2*Math.PI);
      else c.rect(x,y,w,h);
    };
    function paint(){
      ctx.drawImage(image,0,0,canvas.width,canvas.height);
      ctx.fillStyle='#0007';ctx.fillRect(0,0,canvas.width,canvas.height);
      ctx.save();path(ctx,rect.x,rect.y,rect.w,rect.h);ctx.clip();ctx.drawImage(image,0,0,canvas.width,canvas.height);ctx.restore();
    }
    const point=(e:PointerEvent)=>{
      const b=canvas.getBoundingClientRect();
      return {x:Math.max(0,Math.min(canvas.width,(e.clientX-b.x)*canvas.width/b.width)),
        y:Math.max(0,Math.min(canvas.height,(e.clientY-b.y)*canvas.height/b.height))};
    };
    if(mode!=='screen')canvas.onpointerdown=e=>{
      const from=point(e);canvas.setPointerCapture(e.pointerId);
      canvas.onpointermove=m=>{
        if(!canvas.hasPointerCapture(m.pointerId))return;
        const next=point(m);
        rect={x:Math.min(from.x,next.x),y:Math.min(from.y,next.y),w:Math.abs(next.x-from.x),h:Math.abs(next.y-from.y)};paint();
      };
    };
    const p=localPanel(tools,control,t('截屏预览','Screen capture'),t('插入','Insert'),async()=>{
      if(rect.w<2||rect.h<2||selected()?.sheet!==selection!.sheet)throw Error(t('请重新选择截屏区域','Choose a screen area again'));
      const crop=element('canvas');crop.width=Math.round(rect.w/ratio);crop.height=Math.round(rect.h/ratio);
      const c=crop.getContext('2d')!;path(c,0,0,crop.width,crop.height);c.clip();
      c.drawImage(image,-rect.x/ratio,-rect.y/ratio);
      const width=Math.min(800,crop.width);
      await tools.dispatch({kind:'sheet.addImage',sheetId:selection!.sheet,name:t('截屏','Screen capture'),mimeType:'image/png',
        dataBase64:crop.toDataURL().split(',')[1],anchor:{kind:'oneCell',from:{row:selection!.row,column:selection!.column,rowOffset:0,columnOffset:0},
          width,height:Math.max(1,Math.round(width*crop.height/crop.width))}});
      p.close();
    });
    p.panel.style.width='min(900px,90vw)';canvas.style.maxWidth='100%';canvas.style.cursor='crosshair';
    p.body.append(canvas);paint();p.open();
  }
  control=tools.menu(['截屏','Screen capture'],'camera',[
    ...[['rectangle','矩形截屏','Rectangle'],['ellipse','椭圆截屏','Ellipse'],['screen','全屏截屏','Full screen']].map(
      ([mode,zh,en])=>({label:t(zh!,en!),disabled:locked||!capture,run:()=>tools.app.act(()=>start(mode!))})),
    {label:t('截屏时隐藏当前窗口','Hide window during capture'),checked:hidden,run:()=>localStorage.setItem(pref,localStorage.getItem(pref)==='1'?'0':'1')},
    {label:t('截屏工具设置','Screen capture settings'),disabled:!capture,run:()=>tools.app.act(async()=>{await capture?.(false,true)})},
  ]);
  return control;
}
