import { sheetAddress, sheetColumn, sheetLimits } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from './dom.js';
import { object, records, type Caption, type Fields } from './office-ribbon.js';
import type { OfficeView, SheetSelection } from './office-workbench.js';
import { recognizeSheetImage, type SheetOcrResult } from './sheet-local-ocr.js';

type Selected=()=>SheetSelection|undefined;
type Read=(fields:Fields)=>Promise<Fields>;
type Batch=(commands:Fields[])=>Promise<void>;
type Point={x:number;y:number};
const names={
  rectangle:['矩形区域截图','Rectangle'],ellipse:['椭圆区域截图','Ellipse'],screen:['屏幕截图','Full screen'],
  round:['圆角矩形区域截图','Rounded rectangle'],custom:['自定义区域截图','Custom region'],ocr:['截图取字','Capture text'],
} satisfies Record<string,Caption>;
type Mode=keyof typeof names;

export function sheetCaptureTools(view:OfficeView,selected:Selected,read:Read,batch:Batch):MenuAction[]{
  return (['round','custom','ocr'] as const).map(mode=>sheetCaptureAction(view,selected,mode,read,batch));
}

export function sheetCaptureAction(view:OfficeView,selected:Selected,mode:Mode,read?:Read,batch?:Batch):MenuAction{
  const {tools}=view;
  return {label:tools.label(names[mode]),disabled:!window.mokrew?.sheetCapture||!tools.app.localRuntime,
    run:()=>tools.app.act(()=>startCapture(view,selected,mode,read,batch))};
}

async function startCapture(view:OfficeView,selected:Selected,mode:Mode,read?:Read,batch?:Batch){
  const {tools}=view;
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const capture=window.mokrew?.sheetCapture;
  const target=selected();
  const position=target&&sheetAddress(target.cell);
  if(!target||!position||target.writable===false)throw new Error(label('请选择可编辑的目标格。','Select a writable cell.'));
  if(!capture||!tools.app.localRuntime)throw new Error(label('截屏需要本机连接。','Capture requires a local connection.'));
  const {sheet,cell}=target;
  const source=view.localData.current();
  const revision=source?.revision;
  const verify=()=>{
    const current=selected(),doc=view.localData.current();
    if(!tools.app.localRuntime||!source||doc?.id!==source.id||doc.revision!==revision||
      current?.sheet!==sheet||current.cell!==cell||current.writable===false)
      throw new Error(label('目标已更改，请重新选择。','The target changed. Select it again.'));
  };
  const info=await capture(localStorage.getItem('mokrew:sheet:capture-hide')==='1',false);
  const dialog=element('dialog','sheet-settings sheet-local-dialog');
  dialog.setAttribute('aria-label',tools.label(names[mode]));
  const cancel=button(label('取消','Cancel'),()=>dialog.close());
  const actions=element('div','sheet-settings-actions');
  dialog.onclose=()=>dialog.remove();
  if(!info.image){
    actions.append(cancel,button(label('系统设置','System settings'),()=>tools.app.act(async()=>{await capture(false,true);dialog.close()})));
    dialog.append(element('strong','',label('屏幕录制权限','Screen recording permission')),
      element('p','',label('请在系统隐私与安全性设置中允许屏幕录制。','Allow screen recording in Privacy & Security.')),actions);
    document.body.append(dialog);dialog.showModal();
    return;
  }
  const image=new Image();
  image.src=info.image;
  await image.decode();
  verify();
  const lifetime=new AbortController();
  const custom=mode==='custom',ocr=mode==='ocr';
  const w=image.naturalWidth,h=image.naturalHeight;
  const scale=Math.min(1,1140/w,Math.max(160,innerHeight-300)/h);
  const canvas=element('canvas','sheet-capture-preview');
  canvas.setAttribute('aria-label',label('截屏区域','Capture area'));
  canvas.width=Math.max(1,Math.round(w*scale));
  canvas.height=Math.max(1,Math.round(h*scale));
  canvas.style.cssText='max-width:100%;height:auto;justify-self:center;touch-action:none;cursor:crosshair';
  const context=canvas.getContext('2d')!;
  const crop=element('canvas','sheet-capture-crop');
  crop.style.cssText='max-width:min(210px,36vw);max-height:80px;background:repeating-conic-gradient(#ccc 0 25%,#fff 0 50%) 0 0/14px 14px';
  const cropContext=crop.getContext('2d')!;
  const summary=element('div');
  summary.style.cssText='min-height:82px;display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap';
  const dimensions=element('output');
  const hint=element('div','muted',custom?label('拖出轮廓，回到起点或点击闭合轮廓。','Draw a path and return to the start or select Close path.'):
    ocr?label('框选后点击提取文字。仅在本机识别选区。','Select an area. Only the selected image is recognized locally.'):
    mode==='screen'?label('确认后插入整个屏幕。','Confirm to insert the full screen.'):label('拖动框选，按 Esc 取消。','Drag to select. Press Esc to cancel.'));
  const status=element('div','sheet-setup-error');
  status.setAttribute('role','alert');
  const title=element('strong','',tools.label(names[mode])+' · '+cell);
  const complete=button(ocr?label('提取文字','Recognize text'):label('完成','Done'),()=>void confirm(),undefined,'primary-button');
  const reset=button(label('重新选择','Reselect'),()=>{points=[];closed=false;paint()});
  const closePath=button(label('闭合轮廓','Close path'),()=>{closed=true;paint()});
  if(mode!=='screen')actions.append(reset);
  if(custom)actions.append(closePath);
  actions.append(cancel,complete);
  summary.append(dimensions,crop);
  dialog.style.inlineSize='min('+Math.max(550,canvas.width+42)+'px,96vw)';
  dialog.append(title,hint,canvas,summary,status,actions);
  let points:Point[]=mode==='screen'?[{x:0,y:0},{x:w,y:h}]:[];
  let closed=mode==='screen',busy=false,writing=false;
  const point=(event:PointerEvent)=>{
    const box=canvas.getBoundingClientRect();
    return {x:Math.round(Math.max(0,Math.min(w,(event.clientX-box.left)*w/box.width))),
      y:Math.round(Math.max(0,Math.min(h,(event.clientY-box.top)*h/box.height)))};
  };
  const bounds=()=>{
    let left=w,right=0,top=h,bottom=0;
    for(const {x,y} of points){
      left=Math.min(left,x);right=Math.max(right,x);top=Math.min(top,y);bottom=Math.max(bottom,y);
    }
    return {left,top,width:right-left,height:bottom-top};
  };
  function paint(){
    status.textContent='';
    const {left,top,width,height}=bounds();
    const path=new Path2D();
    if(custom&&points.length){
      path.moveTo(points[0]!.x,points[0]!.y);
      for(const {x,y} of points)path.lineTo(x,y);
      if(closed)path.closePath();
    }else if(points.length>1){
      if(mode==='ellipse')path.ellipse(left+width/2,top+height/2,width/2,height/2,0,0,2*Math.PI);
      else if(mode==='round')path.roundRect(left,top,width,height,Math.min(width,height)*.18);
      else path.rect(left,top,width,height);
    }
    context.save();
    context.scale(canvas.width/w,canvas.height/h);
    context.drawImage(image,0,0);
    context.fillStyle='#0007';context.fillRect(0,0,w,h);
    context.save();context.clip(path);context.drawImage(image,0,0);context.restore();
    context.strokeStyle='#7195ff';context.lineWidth=2/scale;context.stroke(path);
    if(custom&&points.length&&!closed){
      context.beginPath();context.arc(points[0]!.x,points[0]!.y,6/scale,0,Math.PI*2);
      context.fillStyle='#7195ff';context.fill();
    }
    context.restore();
    dimensions.textContent=points.length>1?width+' × '+height+' px':'';
    const start=points[0],next=points[1];
    const valid=width>=2&&height>=2&&(!custom||!!start&&!!next&&points.some(p=>
      Math.abs((next.x-start.x)*(p.y-start.y)-(next.y-start.y)*(p.x-start.x))>1));
    closePath.disabled=closed||!valid;
    complete.disabled=crop.hidden=!closed||!valid;
    reset.disabled=!points.length;
    if(!crop.hidden){
      crop.width=width;crop.height=height;
      cropContext.save();cropContext.translate(-left,-top);cropContext.clip(path);
      cropContext.drawImage(image,left,top,width,height,left,top,width,height);
      cropContext.restore();
    }
  }
  let pointer:number|undefined;
  if(mode!=='screen')canvas.onpointerdown=event=>{
    if(busy||pointer!==undefined||event.button!==0)return;
    pointer=event.pointerId;
    canvas.setPointerCapture(pointer);
    if(closed||!custom)points=[];
    closed=false;points.push(point(event));paint();
  };
  const update=(event:PointerEvent,end:boolean)=>{
    if(event.pointerId!==pointer||busy)return;
    const next=point(event),last=points.at(-1)!;
    if(!custom)points[1]=next;
    else if(next.x!==last.x||next.y!==last.y)points.push(next);
    if(end){
      pointer=undefined;
      const first=points[0]!;
      closed=!custom||points.length>=3&&Math.hypot(next.x-first.x,next.y-first.y)*scale<=8;
    }
    paint();
  };
  canvas.onpointermove=event=>update(event,false);
  canvas.onpointerup=event=>update(event,true);
  canvas.onpointercancel=()=>{pointer=undefined;points=[];closed=false;paint()};
  const fail=(error:unknown)=>{
    busy=writing=cancel.disabled=false;
    if(!dialog.open)return;
    if(complete.isConnected)paint();
    status.textContent=error instanceof Error?error.message:String(error);
  };
  const write=async(command:Fields)=>{
    verify();
    if(!dialog.open)return;
    writing=cancel.disabled=true;
    if(batch)await batch([command]);else await tools.dispatch(command);
    dialog.close();
  };
  async function confirm(){
    if(busy||complete.disabled)return;
    busy=complete.disabled=reset.disabled=true;
    try{
      verify();
      const png=crop.toDataURL('image/png').split(',')[1]!;
      if(ocr){
        status.textContent=label('正在本机识别…','Recognizing locally…');
        const result=await recognizeSheetImage(view,png,lifetime.signal);
        if(lifetime.signal.aborted||!dialog.open)return;
        if(!result.lines.length)throw new Error(label('未识别到文字，请重新框选。','No text found. Select another area.'));
        verify();
        busy=false;status.textContent='';
        review(result);
      }else{
        const width=Math.min(crop.width,800),height=Math.max(1,Math.round(crop.height*width/crop.width));
        await write({kind:'sheet.addImage',sheetId:sheet,name:label('截屏','Screen capture'),mimeType:'image/png',
          dataBase64:png,anchor:{kind:'oneCell',from:{...position,rowOffset:0,columnOffset:0},width,height}});
      }
    }catch(error){fail(error)}
  }
  function review(result:SheetOcrResult){
    const text=element('textarea');
    text.setAttribute('aria-label',label('校对文字','Review text'));
    text.value=result.text;
    text.rows=8;
    const grid=element('table','sheet-range-preview');
    const scroll=element('div');
    scroll.style.cssText='overflow:auto;max-height:35vh';
    grid.style.minWidth=result.table[0]!.length*100+'px';
    scroll.append(grid);
    const fields=result.table.map((values,i)=>{
      const row=grid.insertRow();
      return values.map((v,j)=>{
        const box=input(sheetColumn(position!.column+j)+(position!.row+i),v);
        box.style.width='100%';row.insertCell().append(box);
        return box;
      });
    });
    const mode=element('select');
    mode.setAttribute('aria-label',label('转换类型','Convert to'));
    mode.append(new Option(label('纯文字','Text'),'text'),new Option(label('表格','Table'),'table'));
    const target=element('div','muted');
    const replace=input(label('允许覆盖已有内容','Replace existing content'),'','checkbox');
    const option=element('label','office-flatten-option');
    option.append(replace,element('span','',replace.placeholder));option.hidden=true;option.style.display='none';
    const insert=button(label('插入当前文档','Insert into workbook'),()=>void insertData(),undefined,'primary-button');
    function redraw(){
      const table=mode.value==='table';
      scroll.hidden=!table;text.hidden=table;
      target.textContent=label('写入区域','Target')+' · '+cell+(table?':'+fields.at(-1)!.at(-1)!.placeholder:'');
      replace.checked=false;option.hidden=true;option.style.display='none';
      status.textContent='';
    }
    async function insertData(){
      if(busy||!read)return;
      busy=insert.disabled=true;
      try{
        verify();
        const values=mode.value==='table'?fields.map(row=>row.map(box=>box.value)):[[text.value]];
        const columns=values[0]!.length;
        if(values.some(row=>row.some(v=>v.length>32767))||!values.some(row=>row.some(Boolean)))
          throw new Error(label('请校对识别内容和单元格文字长度。','Check text and cell lengths.'));
        if(position!.column+columns-1>sheetLimits.columns||position!.row+values.length-1>sheetLimits.rows||columns*values.length>500)
          throw new Error(label('目标区域超出范围，请缩小选区。','The destination exceeds the supported range.'));
        const range=cell+':'+sheetColumn(position!.column+columns-1)+(position!.row+values.length-1);
        const data=await read({view:'foreign-clipboard',sheet,range,includeFormulaKind:true});
        const cells=records(object(data.content).cells);
        if(cells.length!==columns*values.length)throw new Error(label('无法核对目标区域。','The target cannot be checked.'));
        if(!replace.checked&&cells.some(c=>object(c.content).kind!=='blank'||c.formula||c.formulaKind)){
          option.hidden=false;option.style.display='flex';
          throw new Error(label('目标已有数据，请确认是否覆盖。','Confirm replacement of existing data.'));
        }
        await write({kind:'sheet.setRange',sheet,startCell:cell,values});
      }catch(error){insert.disabled=false;fail(error)}
    }
    mode.onchange=redraw;redraw();
    const row=element('div','sheet-settings-actions');
    row.append(cancel,insert);
    dialog.replaceChildren(title,summary,field(mode.getAttribute('aria-label')!,mode),target,text,scroll,option,status,row);
  }
  dialog.oncancel=event=>{if(writing)event.preventDefault()};
  dialog.onclose=()=>{
    lifetime.abort();
    image.removeAttribute('src');
    crop.width=canvas.width=0;
    dialog.remove();
  };
  document.body.append(dialog);dialog.showModal();paint();
}
