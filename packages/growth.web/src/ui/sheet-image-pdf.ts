import {button,element,field,input,type MenuAction} from './dom.js';
import {selectField} from './sheet-local-panels.js';
import {recognizeSheetImage,type SheetOcrLine} from './sheet-local-ocr.js';
import {readSheetPictures,type SheetPicture} from './sheet-picture-export.js';
import type {OfficeView,SheetSelection} from './office-workbench.js';
import type {Fields} from './office-ribbon.js';
import {getSheetPdfBytes,type PrintablePage} from './office-print.js';

type Entry=SheetPicture&{width:number;height:number;lines?:SheetOcrLine[]};
type Options={wide:boolean;margin:number;columns:number;fill:boolean;filter:string;mark:string;search:boolean};
type Label=(zh:string,en:string)=>string;
export function picturePages(images:Entry[],settings:Options):PrintablePage[]{
  const {margin,wide,columns}=settings;
  const width=wide?1123:794,height=wide?794:1123;
  const pages:PrintablePage[]=[];
  for(let first=0;first<images.length;first+=columns){
    const node=element('div');
    node.style.cssText='position:relative;overflow:hidden;background:white;width:'+width+'px;height:'+height+'px';
    const slot=(width-2*margin)/columns,h=height-2*margin;
    images.slice(first,first+columns).forEach((img,i)=>{
      const box=element('div');
      box.style.cssText='position:absolute;overflow:hidden;top:'+margin+'px;left:'+(margin+i*slot)+'px;width:'+slot+'px;height:'+h+'px';
      const scale=(settings.fill?Math.max:Math.min)(slot/img.width,h/img.height);
      const w=img.width*scale,drawH=img.height*scale,x=(slot-w)/2,y=(h-drawH)/2;
      const picture=element('img');
      picture.src='data:'+img.mime+';base64,'+img.base64;
      picture.style.cssText='position:absolute;max-width:none;max-height:none;left:'+x+'px;top:'+y+'px;width:'+w+'px;height:'+drawH+'px';
      picture.style.filter=settings.filter;
      box.append(picture);
      if(settings.search)for(const line of img.lines??[]){
        const [left,bottom,right,top]=line.rect;
        if(!line.text.trim()||right<=left||top<=bottom)continue;
        const z=element('span','',line.text),size=(top-bottom)*drawH;
        const a=x+left*w,b=y+(1-top)*drawH;
        if(a<0||b<0||x+right*w>slot||b+size>h)continue;
        const measure=element('canvas').getContext('2d')!;
        measure.font=size+'px sans-serif';
        z.style.cssText='position:absolute;white-space:pre;transform-origin:0 0;line-height:1;color:rgba(0,0,0,.01);font-family:sans-serif;left:'+a+'px;top:'+b+'px;font-size:'+size+'px';
        z.style.transform='scaleX('+((right-left)*w/Math.max(1,measure.measureText(line.text).width))+')';
        box.append(z);
      }
      node.append(box);
    });
    if(settings.mark){
      const mark=element('span','',settings.mark);
      mark.style.cssText='position:absolute;top:50%;left:50%;transform:translate(-50%,-50%) rotate(-28deg);font-size:46px;opacity:.28;color:#555;overflow-wrap:anywhere';
      node.append(mark);
    }
    pages.push({node,width,height});
  }
  return pages;
}

async function decoded(source:SheetPicture):Promise<Entry>{
  const img=element('img');
  img.src='data:'+source.mime+';base64,'+source.base64;
  await img.decode();
  return {...source,width:img.naturalWidth,height:img.naturalHeight};
}

export function picturePdf(view:OfficeView,selected:()=>SheetSelection|undefined,read:(r:Fields)=>Promise<Fields>):MenuAction{
  const {tools}=view,t:Label=(z,e)=>tools.label([z,e]),label=t('图片转 PDF','Pictures to PDF');
  return {label,run:()=>{
    const queue:Entry[]=[],controller=new AbortController();
    const dialog=element('dialog','sheet-settings'),body=element('div','sheet-local-body'),
      list=element('div','sheet-local-body'),pages=element('div'),status=element('div','muted'),foot=element('div','sheet-settings-actions');
    dialog.setAttribute('aria-label',label);dialog.style.inlineSize='min(600px,94vw)';
    list.style.maxHeight='18vh';list.style.overflow='auto';
    pages.style.cssText='display:flex;gap:12px;overflow:auto;max-width:100%;background:#e3e6e8;padding:6px';
    status.setAttribute('role','status');status.style.overflowWrap='anywhere';status.style.whiteSpace='pre-line';
    const options=element('div','sheet-local-body');
    options.style.gridTemplateColumns='repeat(auto-fit,minmax(min(190px,100%),1fr))';
    function option(label:string,values:[string,string][]){
      const control=selectField(label,values);
      options.append(field(label,control));return control;
    }
    const output=option(t('输出方式','Output'),[['one',t('合并导出','One file')],['split',t('逐页导出','One file per page')]]);
    const orientation=option(t('纸张方向','Paper'),[['portrait',t('A4 纵向','A4 portrait')],['wide',t('A4 横向','A4 landscape')]]);
    const margin=option(t('页面边距','Margins'),[['42',t('常规','Normal')],['76',t('宽','Wide')],['0',t('无边距','None')]]);
    const fit=option(t('图片缩放','Fit'),[['fit',t('完整显示','Contain')],['fill',t('裁切铺满','Crop to fill')]]);
    const count=option(t('每页排版','Per page'),[['1',t('一张','One')],['2',t('两张横排','Two across')],['3',t('三张横排','Three across')]]);
    const filter=option(t('滤镜','Filter'),[['none',t('原图','Original')],['grayscale(1)',t('灰度','Grayscale')],['contrast(1.3)',t('增强对比','Contrast')]]);
    const watermark=option(t('水印','Watermark'),[['none',t('无水印','None')],['custom',t('自定义','Custom')]]);
    const text=input(t('水印文字','Watermark text'));options.append(field(text.placeholder,text));
    const kind=option(t('输出类型','Content'),[['image',t('图片型 PDF','Images only')],['text',t('支持文字搜索复制','Searchable PDF')]]);
    const file=input(t('输出名称','Output name'),t('图片合并','Pictures'));options.append(field(file.placeholder,file));
    const cancel=button(t('取消','Cancel'),()=>dialog.close());
    const confirm=button(t('选择目录并导出','Choose folder and export'),()=>void save(),undefined,'primary-button');
    const say=(e:unknown)=>{status.textContent=e instanceof Error?e.message:String(e)};
    const names=()=>output.value==='one'?[file.value.trim()+'.pdf']:queue.filter((_,i)=>i%Number(count.value)===0)
      .map((img,i)=>(Number(count.value)===1?img.name.replace(/\.[^.]+$/u,''):file.value.trim()+'-'+(i+1))+'.pdf');
    const current=()=>picturePages(queue,{wide:orientation.value==='wide',margin:Number(margin.value),fill:fit.value==='fill',
      columns:Number(count.value),mark:watermark.value==='none'?'':text.value,filter:filter.value,search:kind.value==='text'});
    function preview(){
      list.replaceChildren();pages.replaceChildren();
      text.disabled=watermark.value==='none';
      file.disabled=output.value==='split'&&count.value==='1';
      queue.forEach((image,i)=>{
        const line=element('div'),name=element('span','',image.name+' · '+image.width+' × '+image.height);
        line.style.cssText='display:flex;align-items:center;flex-wrap:wrap';
        name.style.cssText='flex:1;overflow-wrap:anywhere';
        line.append(name);
        for(const dir of [-1,1]){
          const move=button(dir<0?t('上移','Up'):t('下移','Down'),()=>{queue.splice(i,1);queue.splice(i+dir,0,image);preview()});
          move.disabled=!queue[i+dir];line.append(move);
        }
        line.append(button(t('移除','Remove'),()=>{queue.splice(i,1);preview()}));list.append(line);
      });
      for(const p of current()){
        const box=element('div');const k=158/p.height;
        box.style.cssText='overflow:hidden;flex:0 0 '+p.width*k+'px;height:158px';
        p.node.style.transformOrigin='top left';p.node.style.transform='scale('+k+')';
        box.append(p.node);pages.append(box);
      }
      const targets=names(),invalid=targets.some(s=>/^[.]|[\\/:*?"<>|]/u.test(s))||
        new Set(targets.map(s=>s.normalize('NFC').toLowerCase())).size!==targets.length;
      const ready=kind.value==='image'||queue.every(p=>!!p.lines?.length);
      confirm.disabled=!ready||invalid||!queue.length||!text.disabled&&!text.value.trim();
      recognize.hidden=kind.value==='image';
      recognize.disabled=!queue.length;
      status.textContent=invalid?t('输出文件名重复或无效','Invalid or duplicate names'):
        !ready?t('先在本机识别并核对文字','Review locally recognized text before exporting'):
        queue.length?targets.join(' · '):t('请选择图片','Choose images');
      review.replaceChildren();
      if(kind.value==='text')for(const item of queue)for(const line of item.lines??[]){
        const edit=input(item.name,line.text);
        edit.onchange=()=>{line.text=edit.value;preview()};
        review.append(edit);
      }
    }
    async function add(images:SheetPicture[]){
      if(!dialog.open)return;
      if(queue.length+images.length>40||[...queue,...images].reduce((sum,i)=>sum+i.base64.length,0)>96*1024*1024)
        throw Error(t('每次最多 40 张、72 MiB','Choose up to 40 images and 72 MiB'));
      queue.push(...await Promise.all(images.map(decoded)));preview();
    }
    async function save(){
      if(!window.mokrew?.saveSheetPictures)return say(t('需要本机桌面版','Requires the desktop app'));
      body.inert=confirm.disabled=cancel.disabled=true;
      try{
        const work=current(),batch=[];
        for(const [i,name] of names().entries()){
          const bytes=await getSheetPdfBytes(name,output.value==='one'?work:[work[i]!],controller.signal);
          batch.push({name,bytes:new Uint8Array(bytes)});
        }
        const result=await window.mokrew.saveSheetPictures(batch);
        if(result)status.textContent=result.conflicts.length?t('文件已存在','Already exists')+' · '+result.conflicts.join(', '):
          [result.directory,...result.saved,result.error].filter(Boolean).join('\n');
      }catch(e){say(e)}
      finally{body.inert=confirm.disabled=cancel.disabled=false}
    }
    const choose=button(t('添加图片','Add images'),()=>view.files(['添加图片','Add images'],['png','jpg','jpeg','gif'],add));
    const local=button(t('从当前工作表添加','From current sheet'),()=>tools.app.act(async()=>add(await readSheetPictures(selected,read,t))));
    const recognize=button(t('本机识别文字','Recognize locally'),async()=>{
      body.inert=true;confirm.disabled=true;
      try{
        for(const img of queue){
          if(img.lines?.length)continue;
          const canvas=element('canvas'),pic=element('img');
          canvas.width=img.width;canvas.height=img.height;
          if(img.width*img.height>24000000)throw Error(t('图片过大','Image too large'));
          pic.src='data:'+img.mime+';base64,'+img.base64;await pic.decode();
          canvas.getContext('2d')!.drawImage(pic,0,0);
          img.lines=(await recognizeSheetImage(view,canvas.toDataURL().split(',')[1]!,controller.signal)).lines;
          if(!img.lines.length)throw Error(img.name+' · '+t('未识别到文字','No text detected'));
        }
        preview();
      }catch(e){say(e)}finally{body.inert=false}
    });
    const review=element('div','sheet-local-body');review.style.maxHeight='18vh';review.style.overflow='auto';
    options.oninput=preview;options.onchange=preview;
    body.append(choose,local,list,pages,options,recognize,review);foot.append(cancel,confirm);
    dialog.append(element('h3','',label),body,status,foot);
    dialog.onclose=()=>{controller.abort();dialog.remove()};dialog.oncancel=e=>{if(cancel.disabled)e.preventDefault()};
    document.body.append(dialog);dialog.showModal();preview();
  }};
}
