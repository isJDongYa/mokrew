import { sheetAddress, sheetColumn, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from './dom.js';
import { object, records, stringValue, type Fields } from './office-ribbon.js';
import type { OfficeView, SheetSelection } from './office-workbench.js';
import { openPathPicker } from './path-picker.js';
import { recognizeSheetImage, type SheetOcrResult } from './sheet-local-ocr.js';

type Page={text:string;table:string[][];merges:string[];review:Set<string>};
type Format='docx'|'pptx';
type Read=(request:Fields)=>Promise<Fields>;
type Batch=(commands:Fields[])=>Promise<void>;
const captions=[
  ['text','图片提取文字','Extract text from images'],['docx','图片转为文档','Convert images to a document'],
  ['table','图片转为表格','Convert images to a table'],['pptx','图片转为 PPT','Convert images to slides'],
  ['card','提取卡证','Extract card fields'],
] as const;
type Mode=typeof captions[number][0];

function cardFields(result:SheetOcrResult){
  const names=/^(姓名|名称|证件号码|编号|卡号|工号|有效期|部门|公司|单位|地址|出生日期|性别|签发机关|电话|name|member id|card number|card no\.?|id|number|team|department|company|address|phone|expires|valid until|birth date|date of birth)[：:\s]+(.+)$/iu;
  return result.text.split('\n').flatMap(line=>{
    const match=names.exec(line.trim());
    return match?[[match[1]!,match[2]!.trim()]]:[];
  });
}
function masked(value:string){
  const chars=Array.from(value);
  return chars.length>4?chars.slice(0,1).join('')+'***'+chars.slice(-2).join(''):'***';
}
function sheetValue(value:string){
  if(!/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/u.test(value)||value.replace(/\D/gu,'').length>15)return value;
  return Number(value);
}

// Vision sometimes omits isolated glyphs. Recheck only gaps with a reliable row and
// column location. Require agreement across four copies of the same ink before suggesting a value.
async function checkSingleGlyphs(view:OfficeView,canvas:HTMLCanvasElement,result:SheetOcrResult,signal:AbortSignal,review:Set<string>){
  const {table,lines}=result;
  if(!table.some(row=>row.includes(''))||table.length*(table[0]?.length??0)>500)return;
  let position=0;
  const matched=table.map(row=>row.map(text=>text?lines[position++]:undefined));
  const template=matched.find(row=>row.every(Boolean));
  if(!template||position!==lines.length||matched.some((row,r)=>row.some((cell,c)=>(cell?.text??'')!==table[r]![c])))return;
  const {width,height}=canvas;
  const source=canvas.getContext('2d')!;
  const candidates:{row:number;column:number;x:number;y:number;w:number;h:number}[]=[];
  for(const [row,entries] of matched.entries()){
    const neighbor=entries.find(Boolean);
    if(!neighbor)continue;
    const lineHeight=Math.round((neighbor.rect[3]-neighbor.rect[1])*height);
    if(lineHeight<6)continue;
    for(const [column,entry] of entries.entries()){
      if(entry||candidates.length>=64)continue;
      const x=Math.max(0,Math.round(template[column]!.rect[0]*width-lineHeight*.42));
      const y=Math.max(0,Math.round((1-neighbor.rect[3])*height-lineHeight*.35));
      const w=Math.min(width-x,Math.round(lineHeight*2.2)),h=Math.min(height-y,Math.round(lineHeight*1.7));
      if(w<=0||h<=0)continue;
      const {data}=source.getImageData(x,y,w,h);
      let left=w,right=0,top=h,bottom=0;
      for(let j=0;j<h;j++)for(let i=0;i<w;i++){
        const offset=(j*w+i)*4;
        if(Math.abs(data[offset]!-data[0]!)<100&&Math.abs(data[offset+1]!-data[1]!)<100&&Math.abs(data[offset+2]!-data[2]!)<100)continue;
        left=Math.min(left,i);right=Math.max(right,i);top=Math.min(top,j);bottom=Math.max(bottom,j);
      }
      const glyphHeight=bottom-top+1,glyphWidth=right-left+1;
      if(left<1||top<1||right>=w-1||bottom>=h-1||glyphHeight<lineHeight*.5||glyphWidth<2||glyphWidth>glyphHeight*1.3)continue;
      candidates.push({row,column,x:x+left-1,y:y+top-1,w:glyphWidth+2,h:glyphHeight+2});
    }
  }
  if(!candidates.length)return;
  const strip=element('canvas');
  strip.width=210;strip.height=candidates.length*64;
  const ctx=strip.getContext('2d')!;
  ctx.fillStyle='white';ctx.fillRect(0,0,strip.width,strip.height);
  for(const [i,box] of candidates.entries()){
    const w=32*box.w/box.h;
    for(let j=0;j<4;j++)ctx.drawImage(canvas,box.x,box.y,box.w,box.h,12+j*(w+1),16+i*64,w,32);
  }
  try{
    const scan=await recognizeSheetImage(view,strip.toDataURL('image/png').split(',')[1]!,signal);
    for(const {text,rect,confidence} of scan.lines){
      const target=candidates[Math.floor((1-(rect[1]+rect[3])/2)*candidates.length)];
      const repeated=/^([\p{L}\p{N}])\1{3}$/u.exec(text.replaceAll(' ',''));
      if(target&&repeated&&confidence>0){
        table[target.row]![target.column]=repeated[1]!;
        review.add(sheetColumn(target.column+1)+(target.row+1));
      }
    }
  }finally{strip.width=strip.height=0}
}

// The image is decoded only in the renderer. Keep the resulting text, never the bitmap or a file path.
async function scan(view:OfficeView,blob:Blob,signal:AbortSignal,table:boolean){
  if(!/^image\/(?:png|jpeg|webp|bmp|gif)$/iu.test(blob.type))throw new Error(view.tools.label(['请选择 PNG、JPEG、WebP、BMP 或 GIF 图片。','Choose a PNG, JPEG, WebP, BMP or GIF image.']));
  const bitmap=await createImageBitmap(blob);
  const canvas=element('canvas');
  try{
    signal.throwIfAborted();
    const factor=Math.min(1,3600/Math.max(bitmap.width,bitmap.height));
    canvas.width=Math.max(1,Math.round(bitmap.width*factor));
    canvas.height=Math.max(1,Math.round(bitmap.height*factor));
    const context=canvas.getContext('2d')!;
    context.fillStyle='#fff';context.fillRect(0,0,canvas.width,canvas.height);
    context.drawImage(bitmap,0,0,canvas.width,canvas.height);
    const result=await recognizeSheetImage(view,canvas.toDataURL('image/png').split(',')[1]!,signal);
    const review=new Set<string>();
    if(table)await checkSingleGlyphs(view,canvas,result,signal,review);
    return {...result,review};
  }finally{
    bitmap.close();canvas.width=canvas.height=0;
  }
}

async function savePages(view:OfficeView,path:string,format:Format,pages:Page[]){
  const {tools,localData}=view;
  const {workspace}=localData.scope;
  const api=<T>(action:string,params:Fields)=>{
    if(!tools.app.localRuntime)throw new Error(tools.label(['仅支持本机导出。','A local runtime is required.']));
    return tools.app.api<T>(action,{workspace,...params},undefined,false,true);
  };
  const paragraphs=pages.map(page=>page.text.split(/\r?\n/u));
  if(!path.toLowerCase().endsWith('.'+format))throw new Error(tools.label(['请使用正确的扩展名','Check the file extension'])+' .'+format);
  const created=await api<{ok:boolean;text:string}>('tool.invoke',{name:'document_create',input:{path}});
  if(!created.ok)throw new Error(created.text);
  const {id}=await api<{id:string}>('document.open',{path,editor:true});
  let {revision}=await api<{revision:number}>('document.mode',{id,edit:true});
  const send=async(commands:Fields[])=>{
    for(let index=0;index<commands.length;index+=1000){
      const command={kind:'document.batch',commands:commands.slice(index,index+1000)};
      revision=(await api<{revision:number}>('document.command',{id,revision,command})).revision;
    }
  };
  try{
    if(format==='pptx')await send(pages.slice(1).map((_,i)=>({kind:'presentation.addSlide',position:i+1})));
    const {content}=await api<{content:Fields}>('document.preview',{id,view:'workbench'});
    if(format==='docx'){
      const first=records(object(content.word).blocks)[0]!;
      await send(paragraphs.flat().map((text,i)=>i?{kind:'word.insertParagraph',text}:
        {kind:'word.editTextSelection',paragraphId:first.id,startOffset:0,endOffset:0,text}));
    }else{
      const slides=records(object(content.presentation).slides);
      const size=object(object(content.presentation).slideSize);
      const width=Number(size.width),height=Number(size.height);
      await send(paragraphs.map((rows,i)=>{
        const bottom=Math.floor(height*.88),right=Math.floor(width*.90);
        const longest=Math.max(1,...rows.map(row=>Array.from(row).length));
        const fontSize=Math.max(1,Math.floor(Math.min(26,bottom/12700/rows.length/1.4,right/12700/longest)));
        return {kind:'presentation.addTextShape',slideId:slides[i]!.id,
          bounds:{x:Math.floor(width*.05),y:Math.floor(height*.06),width:right,height:bottom},
          paragraphs:rows.map(text=>({runs:[{text,fontSize}]}))};
      }));
    }
    await api('document.save',{id});
  }finally{await api('document.discard',{id})}
}

export function sheetPictureOcr(view:OfficeView,selected:()=>SheetSelection|undefined,read:Read,batch:Batch):MenuAction[]{
  const {tools}=view;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  return captions.map(([mode,zh,en])=>({label:t(zh,en),disabled:!tools.app.localRuntime,run:()=>tools.app.act(()=>open(mode,t(zh,en)))}));

  function open(mode:Mode,title:string){
    const selection=selected();
    if(!selection||!tools.app.localRuntime)throw new Error(t('请在本机选择工作表。','Select a local worksheet.'));
    const {sheet,cell}=selection;
    const origin=view.localData.current()?.id;
    const card=mode==='card',table=mode==='table',exporting=mode==='docx'||mode==='pptx';
    const dialog=element('dialog','sheet-settings sheet-local-dialog sheet-picture-ocr');
    dialog.setAttribute('aria-label',title);dialog.style.inlineSize='min(700px,94vw)';
    const signal=new AbortController();
    const files=input(t('添加本机图片','Select local images'),'','file');
    files.accept='image/png,image/jpeg,image/webp,image/bmp,image/gif';
    files.multiple=exporting;
    const choice=element('select');
    choice.setAttribute('aria-label',t('工作表图片','Worksheet image'));
    choice.hidden=true;
    const sheetSource=button(t('从当前工作表选图','Choose a worksheet image'),()=>task(async()=>{
      const snapshot=await read({view:'sheet-removable-objects',sheetId:sheet,ranges:['A1:XFD1048576']});
      const pictures=records(snapshot.items).filter(item=>item.media&&(item.category==='picture'||item.category==='cellImage'));
      if(!pictures.length)throw new Error(t('未找到工作表图片。','No worksheet images found.'));
      choice.replaceChildren(...pictures.map(item=>new Option(stringValue(item.name||item.cell||item.id),stringValue(item.id))));
      choice.hidden=false;files.value='';expected=snapshot.expected;
    }));
    files.onchange=()=>{choice.hidden=true;choice.replaceChildren()};
    const recognize=button(t('开始本机识别','Recognize locally'),()=>task(load));
    const source=element('div','sheet-settings-actions');
    source.style.justifyContent='start';
    source.append(files,sheetSource,choice,recognize);
    const notice=element('div','muted',card?t('仅在本机解析明确选择的图片。字段默认遮蔽，关闭后清除。','Only selected images are processed locally. Fields are masked and cleared when closed.'):
      exporting?t('按图片顺序导出可编辑文字，原图不会嵌入。每行对应一个段落。','Editable text is exported in image order. Each line is a paragraph. Images are not embedded.'):
      t('只在本机识别，校对后再写入。','Recognize locally and review before inserting.'));
    const status=element('output','sheet-text-status');
    status.setAttribute('aria-live','polite');
    const result=element('div','sheet-local-body');
    const target=input(t('插入位置','Destination'),cell);
    const name=input(t('新工作表名','New worksheet name'));
    const overwrite=input(t('允许覆盖已有内容','Replace existing contents'),'','checkbox');
    const mask=input(t('遮蔽字段值','Mask field values'),'','checkbox');mask.checked=true;
    const numeric=input(t('将数字写为数值，保留前导零','Convert numbers and keep leading zeros'),'','checkbox');numeric.checked=true;
    const option=(box:HTMLInputElement)=>{
      const wrapper=element('label','office-flatten-option');
      wrapper.append(box,element('span','',box.placeholder));return wrapper;
    };
    const cancel=button(t('取消','Cancel'),()=>dialog.close());
    const confirm=button(exporting?t('导出','Export')+' '+mode.toUpperCase():table?t('写入新工作表','Create worksheet'):t('确认插入','Insert'),
      ()=>task(commit),undefined,'primary-button');
    const actions=element('div','sheet-settings-actions');
    const copy=button(t('复制文字','Copy text'),()=>task(async()=>{
      await navigator.clipboard.writeText(pages[0]!.text);status.textContent=t('已复制','Copied');
    }));
    if(mode==='text')actions.append(copy);
    actions.append(cancel,confirm);
    let expected:unknown,busy=false,writing=false,index=0;
    let pages:Page[]=[];
    const verify=()=>{
      if(!tools.app.localRuntime||!origin||view.localData.current()?.id!==origin||selected()?.sheet!==sheet)
        throw new Error(t('工作表已更改，请重新选择。','The sheet changed. Select it again.'));
      signal.signal.throwIfAborted();
    };
    const sync=()=>{
      confirm.disabled=copy.disabled=busy||!pages.length;
      sheetSource.disabled=files.disabled=recognize.disabled=choice.disabled=busy;
      result.inert=busy;cancel.disabled=writing;
    };
    function task(action:()=>Promise<void>){
      if(busy)return;
      status.textContent='';busy=true;sync();
      void action().catch(error=>{if(dialog.open)status.textContent=error instanceof Error?error.message:String(error)})
        .finally(()=>{busy=writing=false;sync()});
    }
    async function load(){
      verify();
      const selectedFiles=[...(files.files??[])];
      files.value='';
      if(!selectedFiles.length&&choice.value){
        const data=await read({view:'sheet-picture-source',sheetId:sheet,drawingId:choice.value,expected});
        selectedFiles.push(new File([Uint8Array.from(atob(stringValue(data.base64)),v=>v.charCodeAt(0))],'image',{type:stringValue(data.mime)}));
      }
      if(!selectedFiles.length)throw new Error(t('请选择本地图片。','Select a local image.'));
      pages=[];result.replaceChildren();index=0;mask.checked=true;overwrite.checked=false;
      const scanned:Page[]=[];
      for(const file of selectedFiles){
        status.textContent=t('正在本机识别','Recognizing locally')+' '+(scanned.length+1)+'/'+selectedFiles.length;
        const data=await scan(view,file,signal.signal,table);
        verify();
        const values=card?cardFields(data):data.table;
        if(card&&values.length<2)throw new Error(t('识别失败，不支持该卡证类型。请重新选择图片。','Unsupported card. Select another image.'));
        if(!values.length)throw new Error(t('未识别到文字。','No text recognized.'));
        scanned.push({text:card?'':data.text,table:values,merges:[],review:data.review});
      }
      if(table){
        const book=await read({view:'sheet-organization'});
        const names=new Set(records(book.sheets).map(item=>item.name));
        const base=t('识别表格','Recognized table');
        let n=1;while(names.has(base+n))n++;
        name.value=base+n;
      }
      verify();
      pages=scanned;status.textContent='';
      render();
    }
    function render(){
      result.replaceChildren();
      const page=pages[index]!;
      if(exporting){
        const navigation=element('div','sheet-settings-actions');
        const back=button(t('上一页','Previous page'),()=>{index--;render()});
        const next=button(t('下一页','Next page'),()=>{index++;render()});
        back.disabled=index===0;next.disabled=index===pages.length-1;
        navigation.append(back,element('strong','',(index+1)+' / '+pages.length),next);
        result.append(navigation);
      }
      if(!card&&!table){
        const text=element('textarea');
        text.setAttribute('aria-label',t('校对文字','Review text'));text.value=page.text;
        text.rows=10;text.style.lineHeight='1.5';
        if(mode==='pptx')text.style.cssText='aspect-ratio:16/9;padding:6% 5%;width:100%;background:#fff;color:#111;resize:none';
        text.oninput=()=>{page.text=text.value};
        result.append(text);
      }else{
        const holder=element('div');
        holder.style.cssText='overflow:auto;max-height:35vh';
        const grid=element('table','sheet-range-preview');
        grid.style.minWidth=page.table[0]!.length*120+'px';
        const merges=page.merges.map(ref=>sheetRange(ref)!);
        for(const [r,row] of page.table.entries()){
          const line=grid.insertRow();
          for(const [c,value] of row.entries()){
            const merge=merges.find(m=>m.start.row<=r+1&&m.end.row>=r+1&&m.start.column<=c+1&&m.end.column>=c+1);
            if(merge&&(merge.start.row!==r+1||merge.start.column!==c+1))continue;
            const td=line.insertCell();
            if(merge){td.colSpan=merge.end.column-c;td.rowSpan=merge.end.row-r}
            const address=sheetColumn(c+1)+(r+1);
            const box=input(address,card&&mask.checked&&c===1?masked(value):value);
            box.style.width='100%';
            box.readOnly=card&&mask.checked&&c===1;
            if(page.review.has(address)){
              box.title=t('单字符二次识别，请核对','Single-character retry. Please verify.');
              box.style.outline='1px solid #c48605';
            }
            box.oninput=()=>{row[c]=box.value;page.review.delete(address);box.style.outline='';box.title=''};
            td.append(box);
          }
        }
        holder.append(grid);result.append(holder);
        if(page.review.size)result.append(element('div','muted',t('黄色边框为单字符二次识别结果，请核对。','Check single-character results outlined in gold.')));
        if(table){
          const mergeRange=input(t('合并区域','Merge range'));
          mergeRange.placeholder='A1:B1';
          const merge=button(t('合并','Merge'),()=>{
            const ref=mergeRange.value.trim().toUpperCase(),bounds=sheetRange(ref);
            if(!bounds||bounds.sheet||bounds.start.row===bounds.end.row&&bounds.start.column===bounds.end.column||bounds.end.column>page.table[0]!.length||bounds.end.row>page.table.length||
              merges.some(m=>m.start.row<=bounds.end.row&&m.end.row>=bounds.start.row&&m.start.column<=bounds.end.column&&m.end.column>=bounds.start.column)){
              status.textContent=t('请使用表格内未合并的区域。','Choose an unmerged range in the table.');return;
            }
            for(let row=bounds.start.row;row<=bounds.end.row;row++)for(let col=bounds.start.column;col<=bounds.end.column;col++)
              if((row!==bounds.start.row||col!==bounds.start.column)&&page.table[row-1]![col-1]){
                status.textContent=t('请先校正要合并的其他非空单元格。','Clear the other cells before merging.');return;
              }
            page.merges.push(ref);status.textContent='';render();
          });
          const undo=button(t('取消上次合并','Undo last merge'),()=>{page.merges.pop();render()});
          undo.disabled=!page.merges.length;
          const controls=element('div','sheet-settings-actions');
          controls.append(mergeRange,merge,undo);
          result.append(controls,option(numeric),field(name.placeholder,name));
        }else{
          mask.onchange=render;
          result.append(option(mask));
        }
      }
      if(!exporting&&!table)result.append(field(target.placeholder,target),option(overwrite));
    }
    async function commit(){
      verify();
      if(!pages.length)return;
      if(exporting){
        if(pages.some(p=>!p.text.trim()))throw new Error(t('请先校对空白页。','Review empty pages first.'));
        openPathPicker(tools.app,{kind:'save',workspace:view.localData.scope.workspace,
          title:t('导出','Export')+' '+mode.toUpperCase(),name:t('识别结果','Recognized')+'.'+mode,accept:t('保存','Save'),
          confirm:async([path])=>{verify();await savePages(view,path,mode,pages)},accepted:()=>dialog.close()});
        return;
      }
      const page=pages[0]!;
      const values=table?page.table.map(row=>row.map(value=>value===''?null:numeric.checked?sheetValue(value):value)):
        card?page.table.map(([key,value])=>[key!,mask.checked?masked(value!):value!]):[[page.text]];
      if(!values.some(r=>r.some(v=>v!==''))||values.some(r=>r.some(v=>String(v).length>32767)))
        throw new Error(t('请校对内容和单元格字符长度。','Review the contents and cell lengths.'));
      const commands:Fields[]=[];
      if(table){
        const snapshot=await read({view:'sheet-organization'});
        const sheetId=snapshot.nextSheetId;
        const title=name.value.trim();
        if(!title||title.length>31||/[\\/?:*\[\]]/u.test(title)||records(snapshot.sheets).some(s=>stringValue(s.name).toLowerCase()===title.toLowerCase()))
          throw new Error(t('请输入有效且未使用的工作表名。','Choose an unused worksheet name.'));
        commands.push({kind:'workbook.addSheet',name:title},{kind:'sheet.setRange',sheet:sheetId,startCell:'A1',values});
        for(const range of page.merges)commands.push({kind:'sheet.mergeCells',sheetId,range});
      }else{
        const startCell=target.value.trim().toUpperCase(),start=sheetAddress(startCell);
        const width=values[0]!.length;
        if(!start||start.column+width-1>sheetLimits.columns||start.row+values.length-1>sheetLimits.rows)
          throw new Error(t('请检查插入位置。','Check the destination.'));
        const range=startCell+':'+sheetColumn(start.column+width-1)+(start.row+values.length-1);
        const projected=await read({view:'foreign-clipboard',sheet,range,includeFormulaKind:true});
        const cells=records(object(projected.content).cells);
        if(cells.length!==width*values.length)throw new Error(t('无法核对目标区域。','Could not verify the output area.'));
        if(!overwrite.checked&&cells.some(c=>object(c.content).kind!=='blank'||c.formula||c.formulaKind))
          throw new Error(t('目标区域已有数据，确认覆盖或选择其他位置。','Confirm replacement or choose a different location.'));
        commands.push({kind:'sheet.setRange',sheet,startCell,values});
      }
      verify();writing=true;sync();await batch(commands);dialog.close();
    }
    dialog.append(element('strong','',title),notice,source,result,status,actions);
    dialog.oncancel=event=>{if(writing)event.preventDefault()};
    dialog.onclose=()=>{signal.abort();pages=[];files.value='';dialog.replaceChildren();dialog.remove()};
    document.body.append(dialog);sync();dialog.showModal();
  }
}
