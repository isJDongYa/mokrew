import {button,element,field,input,type MenuAction} from './dom.js';
import {selectField} from './sheet-local-panels.js';
import {records,type Fields,type OfficeTools} from './office-ribbon.js';
import type {SheetSelection} from './office-workbench.js';

export type SheetPicture={name:string;mime:string;base64:string};
type Format='png'|'jpg'|'bmp'|'ico'|'xbm'|'xpm';
const extensions:Record<string,string>={'image/png':'png','image/jpeg':'jpg','image/gif':'gif','image/webp':'webp','image/bmp':'bmp','image/x-icon':'ico'};
const decode=(source:string)=>Uint8Array.from(atob(source),c=>c.charCodeAt(0));
function imageBytes(canvas:HTMLCanvasElement,mime='image/png'){
  const url=canvas.toDataURL(mime,0.95);
  if(!url.startsWith('data:'+mime+';'))throw Error('Cannot encode image');
  return decode(url.split(',')[1]!);
}
function icon(source:CanvasImageSource,w:number,h:number){
  const sizes=[16,24,32,48,64,72,80,96,128,256];
  const frames=sizes.map(n=>{
    const c=element('canvas');c.width=c.height=n;
    const k=n/Math.max(w,h);
    c.getContext('2d')!.drawImage(source,(n-w*k)/2,(n-h*k)/2,w*k,h*k);
    return imageBytes(c);
  });
  let offset=6+frames.length*16;
  const bytes=new Uint8Array(offset+frames.reduce((sum,b)=>sum+b.length,0)),d=new DataView(bytes.buffer);
  d.setUint16(2,1,true);d.setUint16(4,frames.length,true);
  frames.forEach((frame,i)=>{
    const p=6+i*16;bytes[p]=bytes[p+1]=sizes[i]!%256;
    d.setUint16(p+4,1,true);d.setUint16(p+6,32,true);
    d.setUint32(p+8,frame.length,true);d.setUint32(p+12,offset,true);
    bytes.set(frame,offset);offset+=frame.length;
  });
  return bytes;
}
function bitmap(data:Uint8ClampedArray,w:number,h:number){
  const stride=Math.ceil(w*3/4)*4,bytes=new Uint8Array(54+stride*h);
  const d=new DataView(bytes.buffer);
  bytes.set([66,77]);
  for(const [pos,value] of [[2,bytes.length],[10,54],[14,40],[18,w],[22,h],[34,stride*h]] as const)d.setUint32(pos,value,true);
  d.setUint16(26,1,true);d.setUint16(28,24,true);
  for(let y=0;y<h;y++)for(let x=0;x<w;x++){
    const shift=(y*w+x)*4,out=54+(h-1-y)*stride+x*3;
    bytes[out]=data[shift+2]!;bytes[out+1]=data[shift+1]!;bytes[out+2]=data[shift]!;
  }
  return bytes;
}
function textBitmap(type:'xbm'|'xpm',pixels:Uint8ClampedArray,w:number,h:number){
  if(w*h>4_000_000)throw Error('XBM / XPM · 4000000 px');
  const text=new TextEncoder();
  if(type==='xbm'){
    const bytes=new Uint8Array(h*Math.ceil(w/8));
    for(let y=0;y<h;y++)for(let x=0;x<w;x++){
      const p=(y*w+x)*4;
      if(pixels[p]!*.299+pixels[p+1]!*.587+pixels[p+2]!*.114<128){
        const idx=y*Math.ceil(w/8)+(x>>3);
        bytes[idx]=bytes[idx]!|(1<<(x%8));
      }
    }
    return text.encode('#define image_width '+w+'\n#define image_height '+h+'\nstatic unsigned char image_bits[] = {\n'+
      Array.from(bytes,(b,i)=>(i&&i%12===0?'\n':'')+'0x'+b.toString(16).padStart(2,'0')).join(', ')+'};\n');
  }
  // A portable 12-bit palette uses three hexadecimal characters per pixel.
  const colors=new Map<string,string>(),lines:string[]=[];
  for(let y=0;y<h;y++){
    let line='';
    for(let x=0;x<w;x++){
      const p=(y*w+x)*4;
      const key=pixels[p+3]!<128?'___':(pixels[p]!>>4).toString(16)+(pixels[p+1]!>>4).toString(16)+(pixels[p+2]!>>4).toString(16);
      if(!colors.has(key))colors.set(key,key==='___'?'None':'#'+key.split('').map(c=>c+c).join(''));
      line+=key;
    }
    lines.push(line);
  }
  return text.encode('/* XPM */\nstatic char *image[] = {\n'+[w+' '+h+' '+colors.size+' 3',...[...colors].map(([k,v])=>k+' c '+v),...lines]
    .map(s=>JSON.stringify(s)).join(',\n')+'};\n');
}

export async function encodeSheetPicture(source:SheetPicture,format:Format|'original'){
  const raw=decode(source.base64);
  if(format==='original')return raw;
  const img=await createImageBitmap(new Blob([raw],{type:source.mime}));
  const {width:w,height:h}=img;
  try{
    if(w*h>24_000_000)throw Error('Maximum image size 24 MP');
    if(format==='ico')return icon(img,w,h);
    const canvas=element('canvas');canvas.width=w;canvas.height=h;
    const ctx=canvas.getContext('2d')!;
    if(format==='jpg'||format==='bmp'||format==='xbm'){ctx.fillStyle='#fff';ctx.fillRect(0,0,w,h)}
    ctx.drawImage(img,0,0);
    if(format==='png'||format==='jpg')return imageBytes(canvas,format==='png'?'image/png':'image/jpeg');
    const data=ctx.getImageData(0,0,w,h).data;
    return format==='bmp'?bitmap(data,w,h):textBitmap(format,data,w,h);
  }finally{img.close()}
}

type Label=(zh:string,en:string)=>string;
export async function readSheetPictures(selected:()=>SheetSelection|undefined,read:(r:Fields)=>Promise<Fields>,t:Label,
  skipped:string[]=[]){
  const sheetId=selected()?.sheet;
  if(!sheetId)throw Error(t('请选择工作表','Select a worksheet'));
  const {items,expected}=await read({view:'sheet-removable-objects',sheetId,ranges:['A1:XFD1048576']});
  const sources=records(items).filter(i=>i.category==='picture'||i.category==='cellImage');
  if(!sources.length)throw Error(t('当前工作表没有图片','No images in this worksheet'));
  const images:SheetPicture[]=[];
  let total=0;
  for(const item of sources){
    const name=String(item.name||item.cell||item.id);
    // Filter from the pinned worksheet list. The source projection deliberately
    // rejects vectors, external links and protected objects. A stale read still
    // aborts the entire export so versions cannot be mixed.
    if(!item.media||item.protected||typeof item.mime!=='string'||!/^image\/(?:png|jpeg|gif|webp|bmp)$/iu.test(item.mime)){
      const reason=item.protected||!item.media?t('受保护或无本地资源','Protected or missing local data'):
        t('不支持该格式','Unsupported format')+' '+String(item.mime??'');
      skipped.push(name+' · '+reason);continue;
    }
    const source=await read({view:'sheet-picture-source',sheetId,drawingId:item.id,expected});
    if(typeof source.base64!=='string'||typeof source.mime!=='string')throw Error(t('图片不可用','Image unavailable')+' · '+item.name);
    if((total+=source.base64.length)>180_000_000||images.length>=500)throw Error(t('工作表图片过多，请分批处理。','Too many images. Process in smaller batches.'));
    images.push({name,base64:source.base64,mime:source.mime.toLowerCase()});
  }
  if(!images.length)throw Error(t('没有可导出的本地图片','No local images to export')+' · '+skipped.slice(0,3).join('；'));
  return images;
}
export function sheetPictureExport(tools:OfficeTools,selected:()=>SheetSelection|undefined,read:(r:Fields)=>Promise<Fields>){
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const captions=[t('批量导出图片','Export pictures'),t('批量导出并改格式','Export and convert'),t('批量导出并重命名','Export and rename')];
  const open=async(images:SheetPicture[],index=0,skipped:string[]=[])=>{
    const dialog=element('dialog','sheet-settings'),body=element('div','sheet-local-body'),
      list=element('div','sheet-local-body'),status=element('div','muted'),footer=element('div','sheet-settings-actions');
    dialog.style.inlineSize='min(510px,94vw)';dialog.setAttribute('aria-label',captions[index]!);
    list.style.maxHeight='35vh';list.style.overflow='auto';
    const format=selectField(t('导出格式','Format'),[['original',t('原格式','Original')],...['PNG','JPG','BMP','ICO','XBM','XPM'].map(v=>[v.toLowerCase(),v] as [string,string])],index===1?'png':'original');
    const prefix=input(t('名称前缀','File prefix'),t('图片 ','Picture ')),first=input(t('起始序号','Start'),'1','number'),step=input(t('序列间隔','Step'),'1','number');
    first.min='0';step.min='1';
    const original=input(t('保留原名','Keep names'),'','checkbox');
    const entries=images.map(image=>{
      const box=input(image.name,'','checkbox');box.checked=true;
      const preview=element('img');preview.alt='';preview.width=54;preview.height=42;
      preview.style.objectFit='contain';preview.style.backgroundColor='#eee';
      preview.src='data:'+image.mime+';base64,'+image.base64;
      const caption=element('span'),name=element('span');
      caption.style.overflowWrap=name.style.overflowWrap='anywhere';
      const item=element('label');item.style.display='grid';item.style.alignItems='center';
      item.style.gridTemplateColumns='auto 54px 1fr 1fr';item.style.gap='8px';
      item.append(box,preview,caption,name);list.append(item);
      preview.onload=()=>{caption.textContent=image.name+' · '+preview.naturalWidth+' × '+preview.naturalHeight};
      caption.textContent=image.name;return {box,image,name,preview};
    });
    const summary=element('div','muted');
    status.style.overflowWrap='anywhere';status.style.whiteSpace='pre-line';status.setAttribute('role','status');
    const cancel=button(t('取消','Cancel'),()=>dialog.close());
    const save=button(t('选择目录并导出','Choose folder and export'),async()=>{
      if(!window.mokrew?.saveSheetPictures){status.textContent=t('请在本机桌面版选择输出目录','Open the desktop app to select a destination');return}
      body.inert=save.disabled=cancel.disabled=true;
      try{
        const batch=[];
        for(const e of entries.filter(e=>e.box.checked)){
          batch.push({name:e.name.textContent!,bytes:await encodeSheetPicture(e.image,format.value as Format|'original')});
        }
        const result=await window.mokrew.saveSheetPictures(batch);
        if(!result)return;
        if(result.conflicts.length){status.textContent=t('文件已存在，请改名','Existing files. Rename first.')+' · '+result.conflicts.join(', ');return}
        status.textContent=[result.directory,...result.saved,result.error].filter(Boolean).join('\n');
        for(const e of entries)if(result.saved.includes(e.name.textContent!))e.box.checked=false;
        refresh();
      }catch(error){status.textContent=error instanceof Error?error.message:String(error)}
      finally{body.inert=cancel.disabled=false;refresh()}
    },undefined,'primary-button');
    function refresh(){
      let used=0;
      const names=new Set<string>(),ext=format.value;
      let conflict='';
      const flat=['jpg','xbm','bmp'].includes(ext);
      const keep=original.checked;
      prefix.disabled=first.disabled=step.disabled=keep;
      let invalid=!keep&&(!Number.isSafeInteger(first.valueAsNumber)||first.valueAsNumber<0||!Number.isSafeInteger(step.valueAsNumber)||step.valueAsNumber<1);
      for(const e of entries){
        e.preview.style.backgroundColor=flat?'white':'#eee';
        if(!e.box.checked){e.name.textContent='';continue}
        const n=first.valueAsNumber+step.valueAsNumber*used++;
        const suffix=ext==='original'?extensions[e.image.mime]:ext;
        const base=keep?e.image.name.replace(/\.(?:png|jpe?g|bmp|webp|gif|ico)$/iu,''):prefix.value+n;
        const name=base+'.'+(suffix??'?');
        const key=name.normalize('NFC').toLowerCase();
        e.name.textContent=name;
        if(!base.trim()||!suffix||names.has(key)||/^[.]|[\\/:?*"<>|\x00-\x1f]/u.test(name)||!keep&&!Number.isSafeInteger(n))invalid=true;
        if(names.has(key))conflict=name;
        if(name.trim()!==name||new TextEncoder().encode(name).length>240||/^(?:con|prn|nul|aux|lpt\d|com\d)\./iu.test(name))invalid=true;
        names.add(key);
      }
      const detail=flat?t('透明区铺白','White background'):ext==='ico'?t('10 种尺寸，透明补边','10 sizes, transparent padding'):
        ext==='xpm'?t('12 位色，透明阈值 50%','12-bit color, 50% alpha threshold'):t('保留透明度','Retain transparency');
      summary.style.overflowWrap='anywhere';
      summary.textContent=used+' / '+entries.length+' · '+(conflict?t('文件名重复','Duplicate file name')+' · '+conflict:
        invalid?t('请检查名称、格式和序号','Check names, format and sequence'):detail);
      save.disabled=!used||invalid;
    }
    footer.append(cancel,save);
    if(skipped.length){
      const notes=element('details','muted');
      notes.style.overflowWrap='anywhere';notes.style.maxHeight='14vh';notes.style.overflowY='auto';
      notes.append(element('summary','',t('已跳过','Skipped')+' '+skipped.length));
      for(const detail of skipped)notes.append(element('div','',detail));
      body.append(notes);
    }
    body.append(list,field(format.ariaLabel!,format),field(original.placeholder,original),field(prefix.placeholder,prefix),
      field(first.placeholder,first),field(step.placeholder,step),summary);
    body.oninput=()=>{status.textContent='';refresh()};body.onchange=refresh;
    dialog.append(element('h3','',captions[index]),body,status,footer);
    dialog.oncancel=e=>{if(cancel.disabled)e.preventDefault()};dialog.onclose=()=>dialog.remove();
    document.body.append(dialog);dialog.showModal();refresh();
    if(index===2)prefix.select();
  };
  const menus:MenuAction[]=captions.map((label,i)=>({label,run:()=>tools.app.act(async()=>{
    const skipped:string[]=[];
    await open(await readSheetPictures(selected,read,t,skipped),i,skipped);
  })}));
  return {menus,open};
}
