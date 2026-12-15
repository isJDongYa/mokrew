import { sheetAddress,sheetRange } from '@mokrew/document/sheet-layout';
import { button,element,field,input,type MenuAction } from './dom.js';
import { records,stringValue,type Fields,type OfficeTools } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';
import { decodePictureData,pictureBitmap } from './pptx-picture-batch.js';
import { maskBrush,type Stroke } from './sheet-picture-mask.js';
import { pictureBytes,processPicture,type Encoded,type ImageEffect,type PictureMode,
  type Result,type Settings,type Source } from './sheet-picture-processing.js';

type Read=(query:Fields)=>Promise<Fields>;
type Row={source:Source;box:HTMLInputElement;result?:Result;status:HTMLElement;strokes:Stroke[]};
const controls:readonly [PictureMode,string,string][]=[
  ['all','旋转所有图片','Rotate all pictures'],['quality','高质量压缩','High quality compression'],
  ['each','按单图体积压缩','Limit each picture'],['total','按所选图片总体积压缩','Limit total size'],
  ['compress','批量压缩体积','Compress pictures'],['resize','批量修改尺寸','Resize pictures'],
  ['crop','批量裁剪','Crop pictures'],['correct','批量矫正','Straighten pictures'],['rotate','批量旋转','Rotate pictures'],
  ['mask','批量抠图','Mask pictures'],['text','批量加文字','Add text'],['watermark','批量加水印','Add watermarks'],
];
const dimensions=(size:{width:number;height:number})=>size.width+' × '+size.height;
const dataURL=(file:Encoded)=>'data:'+file.mime+';base64,'+file.base64;
const message=(e:unknown)=>e instanceof Error?e.message:String(e);

export function sheetPictureTools(tools:OfficeTools,selected:()=>SheetSelection|undefined,read:Read,
  batch:(commands:Fields[])=>Promise<void>,effects:readonly ImageEffect[]=[],
  save?:(images:(Encoded&{name:string})[])=>Promise<void>,drawingId?:string):MenuAction[]{
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const actions=controls.map(([mode,zh,en])=>action(mode,t(zh,en)));
  return [...actions,...effects.map(effect=>action('effect',effect.label,effect)),
    action('cutout',t('单图抠图','Cut out picture')),action('repair',t('局部消除','Remove a region'))];
  function action(mode:PictureMode,label:string,effect?:ImageEffect):MenuAction{
    return {label,run:()=>tools.app.act(()=>open(mode,label,effect))};
  }
  async function open(initial:PictureMode,title:string,effect?:ImageEffect){
    const selection=selected();
    if(!selection)throw new Error(t('请选择工作表','Select a worksheet'));
    const sheetId=selection.sheet;
    const {items,expected}=await read({view:'sheet-removable-objects',sheetId,ranges:['A1:XFD1048576'],floatingOnly:true});
    const compression=['quality','compress','each','total'].includes(initial);
    const masking=initial==='mask'||initial==='cutout'||initial==='repair';
    const single=initial==='cutout'||initial==='repair'||initial==='effect';
    const pictures=records(items).filter(i=>i.category==='picture'&&!i.protected&&(!single||!drawingId||i.id===drawingId));
    if(!pictures.length||!expected)throw new Error(t('当前工作表没有可编辑的浮动图片','No editable floating pictures on this worksheet'));
    const ranges=(selection.ranges?.length?selection.ranges:[selection.range]).map(sheetRange);
    const inSelection=(cell:string)=>{
      const at=sheetAddress(cell);
      return at&&ranges.some(r=>r&&at.column>=r.start.column&&at.column<=r.end.column&&at.row>=r.start.row&&at.row<=r.end.row);
    };
    const dialog=element('dialog','sheet-settings');
    dialog.style.inlineSize='min(980px,96vw)';dialog.setAttribute('aria-label',title);
    const body=element('div','sheet-local-body'),queue=element('div'),controls=element('div','sheet-local-body');
    body.style.gridTemplateColumns='repeat(auto-fit,minmax(min(244px,100%),1fr))';
    body.style.alignItems='start';
    const pictureList=element('div');pictureList.style.maxBlockSize='47vh';pictureList.style.overflowY='auto';
    const center=element('div','sheet-local-body'),preview=element('canvas'),details=element('small','muted');
    preview.style.cssText='width:100%;max-height:46vh;object-fit:contain;touch-action:none;background:repeating-conic-gradient(#dde1e6 0 25%,#fff 0 50%) 0/16px 16px';
    const status=element('div','muted'),footer=element('div','sheet-settings-actions');
    status.setAttribute('role','status');status.style.overflowWrap='anywhere';details.style.overflowWrap='anywhere';
    const cancel=button(tools.app.tr('cancel'),()=>dialog.close());
    const apply=button(t('应用到所选图片','Apply to selected pictures'),()=>void submit(false),undefined,'primary-button');
    const output=button(t('导出处理结果','Export results'),()=>void submit(true));
    apply.disabled=output.disabled=true;
    footer.append(cancel);if(save)footer.append(output);footer.append(apply);
    center.append(preview,details);
    const selectedRows=()=>rows.filter(r=>r.box.checked);
    const rows:Row[]=[];
    let active:Row|undefined,busy=false,ticket=0,timer=0,ready=false;
    let watermark:ImageBitmap|undefined,loadTicket=0,original=false;
    const compare=button(t('查看原图','View original'),()=>{
      toggleOriginal(!original);if(active)void paint(active);
    });
    function toggleOriginal(show:boolean){
      original=show;
      compare.textContent=original?t('查看结果','View result'):t('查看原图','View original');
      compare.setAttribute('aria-label',compare.textContent);
    }
    if(single)center.append(compare);
    const all=button(t('全选','All'),()=>{for(const r of rows)r.box.checked=true;refresh()});
    const none=button(t('全不选','None'),()=>{for(const r of rows)r.box.checked=false;refresh()});
    const area=button(t('仅选区','Selection'),()=>{for(const r of rows)r.box.checked=!!inSelection(r.source.cell);refresh()});
    const buttons=element('div','sheet-settings-actions');buttons.append(all,none,area);
    if(!single)queue.append(buttons);
    queue.append(pictureList);
    body.append(queue,center,controls);dialog.append(element('h3','',title),body,status,footer);
    dialog.oncancel=event=>{if(busy)event.preventDefault()};
    dialog.onclose=()=>{
      if(dialog.open)return;
      ticket++;window.clearTimeout(timer);watermark?.close();for(const row of rows)row.source.bitmap.close();dialog.remove();
    };
    document.body.append(dialog);dialog.showModal();
    let pixels=0;
    const cached=new Map<string,Encoded>();
    for(const [i,item] of pictures.entries()){
      const id=stringValue(item.id),name=stringValue(item.name),cell=stringValue(item.cell);
      try{
        status.textContent=t('正在读取图片','Loading pictures')+' '+(i+1)+' / '+pictures.length;
        if(!item.media||!/^image\/(?:png|jpeg)$/iu.test(stringValue(item.mime)))
          throw new Error(t('仅支持静态 PNG 或 JPEG','Only static PNG or JPEG supported'));
        const path=stringValue(item.media);
        let encoded=cached.get(path);
        if(!encoded){
          const data=await read({view:'sheet-picture-source',sheetId,drawingId:id,expected});
          encoded={mime:stringValue(data.mime).toLowerCase(),base64:stringValue(data.base64)};cached.set(path,encoded);
        }
        const bitmap=await pictureBitmap(decodePictureData(encoded.base64),encoded.mime);
        if(!dialog.open){bitmap.close();return}
        if(pixels+bitmap.width*bitmap.height>64_000_000){bitmap.close();throw new Error(t('图片过多，请分批处理','Too many decoded pixels'))}
        pixels+=bitmap.width*bitmap.height;
        const source={...encoded,id,name,cell,bitmap,rotation:Number(item.rotation)||0};
        const line=element('div','sheet-local-body'),top=element('div','sheet-range-footer');
        line.style.cssText='padding-block:7px;border-bottom:1px solid var(--line)';
        const box=input(t('选择','Select')+' '+name,'',single?'radio':'checkbox');
        if(single)box.name='picture';
        box.checked=compression&&drawingId?id===drawingId:
          single?!!inSelection(cell)&&!selectedRows().length:initial!=='rotate'||!!inSelection(cell);
        const image=element('img');image.width=46;image.height=36;image.style.objectFit='contain';image.src=dataURL(source);
        const info=element('small','muted'),row:Row={source,box,status:info,strokes:[]};
        const select=button(cell+' · '+name,()=>{
          active=row;
          if(single&&!row.box.checked){row.box.checked=true;refresh()}
          else void paint(row);
        });
        select.style.cssText='flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap';
        top.style.alignItems='center';top.append(box,image,select);
        line.append(top,element('small','muted',dimensions(bitmap)+' · '+pictureBytes(source)+' B'),info);
        rows.push(row);pictureList.append(line);box.onchange=refresh;
      }catch(e){pictureList.append(element('p','muted',name+' · '+message(e)))}
    }
    if(!rows.length){status.textContent=t('没有可处理的静态 PNG 或 JPEG 图片','No supported static PNG or JPEG pictures');return}
    if(!selectedRows().length){
      if(compression&&drawingId){
        status.textContent=t('当前图片不可压缩，请选择其他图片','This picture cannot be compressed. Choose another picture.');
      }else if(single)rows[0]!.box.checked=true;
      else for(const r of rows)r.box.checked=true;
    }
    active=selectedRows()[0]??rows[0]!;
    const {width:w,height:h}=active.source.bitmap;
    const crop=initial==='crop'||initial==='correct';
    const turn=initial==='rotate'||initial==='all';
    const watermarkMode=initial==='text'||initial==='watermark';
    const inputs=new Map<string,HTMLInputElement|HTMLSelectElement>();
    const append=(id:string,name:string,c:HTMLInputElement|HTMLSelectElement)=>{
      c.setAttribute('aria-label',name);controls.append(field(name,c));inputs.set(id,c);
    };
    const number=(id:string,name:string,value:number,min:number,max:number,step=1)=>{
      const c=input(name,String(value),'number');c.min=String(min);c.max=String(max);c.step=String(step);append(id,name,c);return c;
    };
    const choose=(id:string,name:string,items:string[][],value:string)=>{
      const c=element('select');for(const [key,label] of items)c.append(new Option(label!,key!));
      c.value=value;append(id,name,c);return c;
    };
    const check=(id:string,name:string,value:boolean)=>{
      const c=input(name,'','checkbox'),label=element('label');c.checked=value;
      label.style.display='flex';label.style.gap='6px';label.append(c,element('span','',name));controls.append(label);inputs.set(id,c);
    };
    const get=(key:string)=>inputs.get(key)?.value??'';
    const checked=(key:string)=>(inputs.get(key) as HTMLInputElement|undefined)?.checked??false;
    const n=(key:string,other=0)=>inputs.has(key)?Number(get(key)):other;
    const show=(key:string,visible:boolean)=>{inputs.get(key)!.parentElement!.hidden=!visible};
    const imageInput=(name:string)=>{
      const file=input(name,'','file');file.accept='image/png,image/jpeg';append('image',name,file);
      file.onchange=async()=>{
        const id=++loadTicket,picked=file.files?.[0];watermark?.close();watermark=undefined;refresh();
        if(!picked)return;
        try{
          const bitmap=await pictureBitmap(new Uint8Array(await picked.arrayBuffer()),picked.type);
          if(!dialog.open||id!==loadTicket){bitmap.close();return}
          watermark=bitmap;refresh();
        }catch(e){if(id===loadTicket)status.textContent=message(e)}
      };
    };
    let byHeight=false;
    if(compression){
      choose('mode',t('压缩方式','Compression'),[['compress',t('普通压缩','Standard')],['quality',t('高品质压缩','High quality')],
        ['each',t('每张图片体积小于','Each smaller than')],['total',t('选中图片总体积小于','Total smaller than')]],initial);
      number('quality',t('质量 (%)','Quality (%)'),initial==='quality'?96:85,1,100);
      choose('dpi',t('分辨率','Resolution'),[['220','220 dpi'],['150','150 dpi'],['96','96 dpi'],['72','72 dpi']],'150');
      number('amount',t('目标体积','Target size'),1,.001,100000,.001);
      choose('unit',t('单位','Unit'),[['1024','KB'],['1048576','MB']],'1024');
    }else if(turn){
      choose('degrees',t('旋转方向','Rotation'),[['90',t('顺时针 90°','90° clockwise')],['-90',t('逆时针 90°','90° counterclockwise')],
        ['180','180°'],['0',t('不旋转','No rotation')]],'90');
      check('xflip',t('水平翻转','Flip horizontally'),false);check('yflip',t('垂直翻转','Flip vertically'),false);
    }else if(initial==='resize'||crop){
      if(!crop)choose('method',t('尺寸模式','Size mode'),[['pixels',t('指定尺寸','Pixels')],['ratio',t('等比缩放','Percentage')]],'pixels');
      number('width',t('宽度 (px)','Width (px)'),crop&&initial==='crop'?Math.max(1,Math.floor(.8*w)):w,1,8192);
      number('height',t('高度 (px)','Height (px)'),crop&&initial==='crop'?Math.max(1,Math.floor(.8*h)):h,1,8192);
      if(crop){
        number('x',t('水平位置 (%)','Horizontal (%)'),50,0,100);number('y',t('垂直位置 (%)','Vertical (%)'),50,0,100);
        if(initial==='correct')number('degrees',t('校正角度 (°)','Correction (°)'),0,-90,90,.1);
      }else{
        check('lock',t('锁定比例','Lock aspect ratio'),true);
        number('scale',t('缩放 (%)','Scale (%)'),100,1,1000);
      }
    }else if(masking){
      const heal=initial==='repair';
      choose('brushMode',t('选区工具','Selection tool'),[['brush',t('涂抹','Brush')],['eraser',t('橡皮','Eraser')],
        ['rectangle',t('框选','Rectangle')],['lasso',t('圈选','Lasso')],['sample',t('点选相近颜色','Connected color')]],'brush');
      number('brush',t('画笔大小 (px)','Brush size (px)'),20,1,4096);
      controls.append(element('small','muted',heal?t('在图上标记要修补的区域，松开后按周围颜色预览。','Mark a region to preview local repair.'):
        t('在预览图上涂抹以移除背景，棋盘格表示透明。','Paint on the preview to erase. The grid shows transparency.')),
        button(t('撤销上一笔','Undo stroke'),()=>{active?.strokes.pop();refresh()}),
        button(t('清除选区','Clear selection'),()=>{if(active)active.strokes=[];refresh()}));
      if(!single)controls.append(button(t('同步蒙版到所选图片','Copy mask to selection'),()=>{
        for(const r of selectedRows())r.strokes=structuredClone(active!.strokes);refresh();
      }));
      if(!heal){
        choose('background',t('背景','Background'),[['transparent',t('透明','Transparent')],['solid',t('纯色','Solid')],
          ['gradient',t('渐变','Gradient')],['image',t('自定义图片','Custom image')]],'transparent');
        const color=t('背景颜色','Background color'),end=t('渐变结束色','End color');
        append('color',color,input(color,'#ffffff','color'));append('end',end,input(end,'#3978dd','color'));
        imageInput(t('选择背景图片','Choose background'));
      }
      maskBrush(preview,()=>{
        if(!active||original||busy||!active.box.checked)return;
        const {width,height}=active.source.bitmap;
        ticket++;window.clearTimeout(timer);apply.disabled=output.disabled=true;
        return {tool:get('brushMode') as Stroke['tool'],size:n('brush')/Math.min(width,height)};
      },stroke=>{if(active&&stroke)active.strokes.push(stroke);refresh()});
    }else if(initial==='effect'){
      choose('preset',t('效果预设','Effect preset'),effects.map((e,i)=>[String(i),e.label]),String(effects.indexOf(effect!)));
    }else if(watermarkMode){
      if(initial==='text'){
        const text=t('文字','Text');append('text',text,input(text,''));
        choose('font',t('字体','Font'),[['sans-serif',t('无衬线','Sans-serif')],['serif',t('衬线','Serif')],['monospace',t('等宽','Monospace')],['Arial','Arial'],['PingFang SC','苹方']],'sans-serif');
        number('size',t('字号 (px)','Font size (px)'),36,1,1000);
        const color=t('颜色','Color');append('color',color,input(color,'#000000','color'));
      }else{
        imageInput(t('添加水印图片','Select watermark'));
        number('scale',t('大小 (%)','Size (%)'),100,1,1000);
      }
      number('degrees',t('方向 (°)','Direction (°)'),-20,-360,360);
      number('transparency',t('透明度 (%)','Transparency (%)'),0,0,100);
      const positions=t('左上,上中,右上,左中,居中,右中,左下,下中,右下','Top left,Top,Top right,Left,Center,Right,Bottom left,Bottom,Bottom right').split(',');
      choose('position',t('位置','Position'),[['tile',t('平铺','Tile')],...positions.map((p,i)=>[String(i),p]),['custom',t('自定义','Custom')]],'tile');
      number('x',t('水平位置 (%)','Horizontal (%)'),50,0,100);number('y',t('垂直位置 (%)','Vertical (%)'),50,0,100);
    }
    controls.oninput=event=>{
      if(initial==='resize'&&checked('lock')){
        const bitmap=active!.source.bitmap;
        if(event.target===inputs.get('height')){
          byHeight=true;inputs.get('width')!.value=String(Math.max(1,Math.round(n('height')*bitmap.width/bitmap.height)));
        }else if(event.target===inputs.get('width')||event.target===inputs.get('lock')){
          byHeight=false;inputs.get('height')!.value=String(Math.max(1,Math.round(n('width')*bitmap.height/bitmap.width)));
        }
      }
      refresh();
    };
    ready=true;refresh();
    async function paint(row:Row){
      const result=original?undefined:row.result;
      const bitmap=result?await createImageBitmap(new Blob([decodePictureData(result.base64)],{type:result.mime})):row.source.bitmap;
      if(active===row&&(original?undefined:row.result)===result&&dialog.open){
        preview.width=bitmap.width;preview.height=bitmap.height;
        preview.style.width='min(100%, '+(46*bitmap.width/bitmap.height)+'vh)';
        preview.style.justifySelf='center';
        preview.getContext('2d')!.drawImage(bitmap,0,0);
        details.textContent=row.source.name+' · '+dimensions(row.source.bitmap)+(result?' → '+dimensions(result):'');
      }
      if(result)bitmap.close();
    }
    function refresh(){
      if(!ready)return;
      const id=++ticket;window.clearTimeout(timer);
      if(original)toggleOriginal(false);
      apply.disabled=output.disabled=true;
      for(const row of rows){row.result=undefined;row.status.textContent=''}
      const mode=(get('mode')||initial) as PictureMode;
      const limited=mode==='each'||mode==='total';
      if(compression){show('amount',limited);show('unit',limited)}
      if(masking){
        show('brush',['brush','eraser'].includes(get('brushMode')));
        if(initial!=='repair'){
          const bg=get('background');
          show('color',bg==='solid'||bg==='gradient');show('end',bg==='gradient');show('image',bg==='image');
        }
      }
      if(initial==='resize')for(const k of ['width','height','lock','scale'])show(k,(k==='scale')===(get('method')==='ratio'));
      if(watermarkMode){show('x',get('position')==='custom');show('y',get('position')==='custom')}
      const chosen=selectedRows();
      if(!chosen.length){preview.getContext('2d')!.clearRect(0,0,preview.width,preview.height);details.textContent='';status.textContent=t('请选择图片','Select pictures');return}
      if(active&&!active.box.checked)active=chosen[0];
      const invalid=[...inputs.values()].find(c=>!c.parentElement!.hidden&&c instanceof HTMLInputElement&&c.type==='number'&&
        (!c.value||!c.validity.valid));
      if(invalid){status.textContent=invalid.getAttribute('aria-label')+' · '+t('请输入有效值','Enter a valid number');return}
      const before=chosen.reduce((sum,r)=>sum+pictureBytes(r.source),0);
      const limit=limited?Math.ceil(n('amount')*n('unit'))-1:0;
      status.textContent=t('正在预览','Preparing preview')+' '+chosen.length+' / '+rows.length;
      timer=window.setTimeout(async()=>{
        let processed=0,after=0,failures=0,commandCount=0;
        for(const row of chosen){
          const target=mode==='total'?Math.max(1,Math.floor(limit*pictureBytes(row.source)/before)):limit;
          const settings:Settings={mode,degrees:n('degrees'),mirrorX:checked('xflip'),mirrorY:checked('yflip'),
            width:n('width'),height:n('height'),byHeight,lock:checked('lock'),x:n('x',50)/100,y:n('y',50)/100,
            scale:initial==='resize'&&get('method')==='pixels'?0:n('scale',100)/100,
            quality:n('quality',95)/100,dpi:n('dpi',150),target,
            text:get('text'),font:get('font'),color:get('color'),opacity:1-n('transparency')/100,
            size:n('size'),position:get('position'),strokes:row.strokes,watermark,
            background:{kind:get('background'),color:get('color'),end:get('end'),image:watermark},
            effect:effects[n('preset')]};
          try{
            const result=await processPicture(sheetId,row.source,settings);
            if(id!==ticket)return;
            row.result=result;after+=result.bytes;commandCount+=result.commands.length;processed++;
            const failed=!result.met&&mode==='each';
            if(failed)failures++;
            row.status.textContent=dimensions(result)+' · '+result.bytes+' B'+(limited?' / '+target+' B':'')+
              (failed?' · '+t('最小编码仍超过目标','Cannot fit the encoded image'):'');
          }catch(e){if(id!==ticket)return;row.status.textContent=message(e);failures++}
        }
        if(id!==ticket)return;
        const exceeded=mode==='total'&&after>limit;
        const delta=mode==='total'?limit-after:mode==='each'?chosen.length*limit-after:0;
        status.textContent=t('已选','Selected')+' '+chosen.length+' / '+rows.length+' · '+before+' B → '+after+' B'+
          (limited?' · '+t('目标差额','Remaining')+' '+delta+' B':'')+
          (exceeded?' · '+t('最小编码仍超过总量目标','Cannot fit the total limit'):'')+
          (failures?' · '+t('未达标或未完成','Failed or incomplete')+' '+failures:'')+
          (!commandCount&&!failures&&!exceeded?' · '+t('无需更改原图','No change to the source'):'')+
          (commandCount>1000?' · '+t('超过单次编辑上限','Too many edits for one batch'):'');
        apply.disabled=!!failures||exceeded||!commandCount||commandCount>1000;
        output.disabled=!!failures||exceeded||processed!==chosen.length;
        if(active)try{await paint(active)}catch(e){status.textContent=message(e)}
      },90);
    }
    async function submit(exporting:boolean){
      if(busy||(exporting?output:apply).disabled)return;
      const unchanged=apply.disabled;
      busy=true;body.inert=true;cancel.disabled=apply.disabled=output.disabled=true;
      try{
        await read({view:'sheet-organization',expected});
        if(!dialog.open)return;
        const results=selectedRows().map(r=>({name:r.source.name,result:r.result!}));
        if(exporting&&save){
          await save(results.map(({name,result:{base64,mime}})=>({name,base64,mime})));
        }else{
          await batch(results.flatMap(r=>r.result.commands));dialog.close();
        }
      }catch(e){status.textContent=message(e)}
      finally{busy=false;body.inert=false;cancel.disabled=output.disabled=false;apply.disabled=unchanged}
    }
  }
}
