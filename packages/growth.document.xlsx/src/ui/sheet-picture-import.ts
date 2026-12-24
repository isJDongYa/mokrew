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
import type { SingleEdit, SheetWorkbench, SheetSelection } from './sheet-workbench.js';
import { choiceSelect } from './sheet-inputs.js';
import { readSheetLayout } from './sheet-grid-results.js';
import { sheetRevision } from './sheet-inputs.js';
import { sheetAddress, sheetAxes, sheetColumn, sheetLimits, sheetRange, sheetRangeAxis } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import type { RangePicker } from './sheet-page-setup.js';
import { captureSheetCamera, cameraPage } from './sheet-camera.js';

type Read=(request:Fields)=>Promise<Fields>;
type Label=(zh:string,en:string)=>string;
type Mode='float'|'cell'|'stack';
type ImportOptions={mode:Mode;start:string;direction:'column'|'row';count:number;rowHeight?:number;
  names:'none'|'left'|'right';match:'none'|'exact'|'fuzzy';keys?:string};
type ExportOptions={source:string;scale:number;format:'png'|'jpeg';color:'color'|'grey'|'mono';watermark:string};
type Resource=(id:string)=>Promise<string>;
const ref=(row:number,column:number)=>sheetColumn(column)+row;
const stem=(s:string)=>s.replace(/\.(?:png|jpe?g|gif)$/iu,'');
const key=(s:string)=>stem(s.trim()).normalize('NFC').toLowerCase();
const select=<T extends string>(name:string,items:[T,string][],value?:string)=>{
  const control=element('select');control.setAttribute('aria-label',name);
  for(const item of items)control.append(new Option(item[1],item[0]));
  if(value!==undefined)control.value=value;
  return choiceSelect(control,items);
};

async function pin(read:Read,sheet:string,t:Label) {
  const selector={scope:'sheet',sheetId:sheet,limit:1};
  const result=await read({view:'xlsx-agent-ast',selector,pinAst:true});
  const stamp=sheetRevision(result.astStamp);
  if(!stamp)throw new Error(t('无法读取当前工作表','Sheet unavailable'));
  const expected=stamp;
  const model=records(object((await read({view:'workbench'})).workbook).sheets).find(s=>s.id===sheet);
  if(!model)throw new Error(t('找不到工作表','Sheet not found'));
  const verify=()=>read({view:'xlsx-agent-ast',selector,expected});
  return {expected,model,verify};
}

async function matchedFiles(read:Read,sheet:string,files:OfficeFile[],options:ImportOptions,t:Label){
  const warnings:string[]=[],indices=new Map<number,number>();
  if(options.match==='none')files.forEach((_,i)=>indices.set(i,i));
  else {
    const range=options.keys??'',area=sheetRange(range);
    if(!area||area.sheet||area.start.row!==area.end.row&&area.start.column!==area.end.column)
      throw new Error(t('请选择一行或一列图片名','Select one row or column of picture names'));
    const values=records(object((await read({view:'foreign-clipboard',sheet,range})).content).cells);
    if(!values.length)throw new Error(t('请选择 500 格以内的图片名区域','Select up to 500 picture names'));
    const keys=values.map(c=>key(stringValue(object(object(c.content).value).text??c.display??object(c.content).value)));
    const targets=new Map<number,number[]>();
    for(const [i,file] of files.entries()){
      const id=key(file.name);
      const candidates=keys.flatMap((s,j)=>s&&id&&(s===id||options.match==='fuzzy'&&(s.includes(id)||id.includes(s)))?[j]:[]);
      const exact=candidates.filter(j=>keys[j]===id);
      const matches=exact.length?exact:candidates;
      if(matches.length!==1){
        warnings.push(file.name+' · '+(matches.length?t('匹配到多个位置','Ambiguous match'):t('未找到对应名称','No matching name')));
        continue;
      }
      const j=itemAt(matches, 0);
      if(!targets.has(j))targets.set(j,[]);
      targets.get(j)?.push(i);
    }
    for(const [j,matches] of targets){
      if(matches.length===1)indices.set(itemAt(matches, 0),j);
      else warnings.push(matches.map(i=>itemAt(files, i).name).join('、')+t(' · 多个文件匹配同一格',' · Multiple files for one cell'));
    }
  }
  return {warnings,indices};
}

export async function planPictureImport(read:Read,sheet:string,files:OfficeFile[],options:ImportOptions,t:Label) {
  const start=sheetAddress(options.start);
  if(!start)throw new Error(t('请选择起始单元格','Select the starting cell'));
  const {mode,count,names,direction,rowHeight}=options;
  if(!files.length)throw new Error(t('请先添加图片','Add pictures first'));
  if(!Number.isSafeInteger(count)||count<1||count>sheetLimits.columns)throw new Error(t('排列数量无效','Invalid arrangement count'));
  if(rowHeight!==undefined&&(!Number.isFinite(rowHeight)||rowHeight<20||rowHeight>400))
    throw new Error(t('自定义行高应在 20 到 400 磅之间','Use a row height between 20 and 400 points'));
  const {model,verify,expected}=await pin(read,sheet,t),axes=sheetAxes(readSheetLayout(model.layout) ?? {});
  if(object(model.protection).sheet)throw new Error(t('请先取消工作表保护','Unprotect the sheet before inserting pictures'));
  const {warnings,indices}=await matchedFiles(read,sheet,files,options,t);
  const commands:SingleEdit[]=[],occupied:string[]=[],heights=new Set<number>();
  const placements:{file:number;cell:string;caption?:string}[]=[];
  const stride=names==='none'?1:2;
  for(const [i,index] of indices){
    const file=itemAt(files, i);
    if(!['image/png','image/jpeg','image/gif'].includes(file.mime)||!file.base64)
      throw new Error(t('不支持此图片 ','Unsupported image ')+file.name);
    const row=start.row+(mode==='stack'?0:direction==='column'?Math.floor(index/count):index%count);
    const column=start.column+(mode==='stack'?0:direction==='column'?index%count:Math.floor(index/count))*stride;
    const side=column+(names==='left'?-1:names==='right'?1:0);
    if(side<1||side>sheetLimits.columns||column>sheetLimits.columns||row>sheetLimits.rows||
      mode==='float'&&(column===sheetLimits.columns||row===sheetLimits.rows))throw new Error(t('图片或名称超出工作表边界','A picture or caption exceeds sheet limits'));
    const cell=ref(row,column),caption=mode==='stack'||names==='none'?undefined:ref(row,side);
    const image={sheetId:sheet,mimeType:file.mime,dataBase64:file.base64};
    const name=stem(file.name);
    if(rowHeight!==undefined)heights.add(row);
    placements.push({file:i,cell,...optionalField('caption', caption)});
    if(mode==='cell')commands.push({kind:'sheet.insertCellImage',...image,cell,alt:name});
    else{
      const offset=mode==='stack'?i*8:0;
      const from={row,column,rowOffset:offset,columnOffset:offset};
      const anchor=mode==='float'?{kind:'twoCell' as const,from,to:{row:row+1,column:column+1,rowOffset:0,columnOffset:0}}:
        {kind:'oneCell' as const,from,width:Math.max(1,axes.columns.size(column)),height:Math.max(1,rowHeight?rowHeight*4/3:axes.rows.size(row))};
      commands.push({kind:'sheet.addImage',...image,name:file.name,anchor});
    }
    if(caption)commands.push({kind:'sheet.setCell',sheet,cell:caption,value:name});
    for(const dest of [mode==='cell'?cell:undefined,caption]){
      if(!dest)continue;
      const target=records(object((await read({view:'foreign-clipboard',sheet,range:dest})).content).cells)[0];
      if(!target)throw new Error(t('目标区域不可用 ','Destination unavailable ')+dest);
      if(object(target.content).kind!=='blank'||target.formula)occupied.push(dest);
    }
  }
  await verify();
  if(rowHeight!==undefined)commands.unshift(...[...heights].map<SingleEdit>(row=>({kind:'sheet.setRowProperties',sheetId:sheet,row,height:rowHeight})));
  return {placements,commands,occupied,warnings,expected};
}

export async function planPictureExport(read:Read,sheet:string,source:string,scale:number,t:Label) {
  const {model,verify,expected}=await pin(read,sheet,t);
  const used=object(model.usedCell),lastRow=Number(used.row)||1,lastCol=Number(used.column)||1;
  let range=source.trim().toUpperCase();
  if(range==='*')range='A1:'+ref(lastRow,lastCol);
  range=range.replace(/^(\d+):(\d+)$/u,'A$1:XFD$2').replace(/^([A-Z]+):([A-Z]+)$/u,(_m,a: string,b: string)=>a+'1:'+b+sheetLimits.rows);
  const bounds=sheetRange(range);
  if(!bounds||bounds.sheet)throw new Error(t('请选择当前工作表的连续区域','Select a contiguous area on this sheet'));
  const axis=sheetRangeAxis(bounds);
  if(axis==='row')bounds.end.column=lastCol;
  if(axis==='column')bounds.end.row=lastRow;
  if((bounds.end.row-bounds.start.row+1)*(bounds.end.column-bounds.start.column+1)>4096)
    throw new Error(t('当前工作表截图支持 4096 格以内的区域，请缩小选区','Select up to 4,096 cells for a worksheet image'));
  const area=ref(bounds.start.row,bounds.start.column)+':'+ref(bounds.end.row,bounds.end.column);
  const page=cameraPage(await read({view:'camera',sheet,source:area}));
  await verify();
  const width=Math.round(page.width*scale),height=Math.round(page.height*scale);
  if(![1,2].includes(scale)||!(width>0&&height>0)||width*height>32000000)
    throw new Error(t('输出尺寸无效，请缩小范围或倍率','Reduce the range or output scale'));
  return {page,area,width,height,expected,name:stringValue(model.name)};
}

type Capture=Awaited<ReturnType<typeof planPictureExport>>;
export async function renderPictureExport(capture:Capture,options:ExportOptions,resource:Resource,signal:AbortSignal) {
  const bytes=await captureSheetCamera(capture.page,resource,signal);
  const img=await createImageBitmap(new Blob([new Uint8Array(bytes)],{type:'image/png'}));
  const canvas=element('canvas');
  canvas.width=capture.width;canvas.height=capture.height;
  try{
    signal.throwIfAborted();
    const ctx=canvas.getContext('2d');
    if(!ctx)throw new Error('Image output unavailable');
    const {width,height}=canvas;
    ctx.fillStyle='white';ctx.fillRect(0,0,width,height);
    ctx.drawImage(img,0,0,width,height);
    if(options.color!=='color'){
      const pixels=ctx.getImageData(0,0,width,height),data=pixels.data;
      for(let i=0;i<data.length;i+=4) {
        const y=.2126*itemAt(data, i)+.7152*itemAt(data, i+1)+.0722*itemAt(data, i+2);
        data[i]=data[i+1]=data[i+2]=options.color==='mono'?(y>=128?255:0):y;
      }
      ctx.putImageData(pixels,0,0);
    }
    if(options.watermark){
      ctx.font=Math.min(32,Math.max(9,Math.round(height/9)))+'px sans-serif';
      ctx.fillStyle='rgba(75,75,75,.45)';ctx.textAlign='right';ctx.textBaseline='bottom';
      ctx.fillText(options.watermark,width-4,height-4,width*.8);
    }
    return canvas;
  }finally{img.close()}
}

type Batch=(commands:SingleEdit[])=>Promise<void>;
type PictureAction={mode:'output'}|{mode:'float'|'cell';batch:Batch};

export function pictureRangeLabel(value:string):string {
  const range=sheetRange(value);
  if(!range||range.sheet)return value;
  const axis=sheetRangeAxis(range);
  if(axis==='row')return range.start.row+':'+range.end.row;
  if(axis==='column')return sheetColumn(range.start.column)+':'+sheetColumn(range.end.column);
  return value;
}

export function sheetPictureImport(view:SheetWorkbench,selected:()=>SheetSelection|undefined,read:Read,
  batch:Batch,pick?:RangePicker,pictureUrl?:Resource,sheetName?:string):MenuAction[]{
  return (['float','cell','output'] as const).map(mode=>
    pictureAction(view,selected,read,mode==='output'?{mode}:{mode,batch},pick,pictureUrl,sheetName));
}

// Keep the menu's range fixed while a picker is open. Only the active sheet may supply its data.
export function sheetPictureContext(view:SheetWorkbench,current:()=>SheetSelection|undefined,read:Read,
  pick?:RangePicker,pictureUrl?:Resource) {
  return (sheet:string,ranges:readonly string[]):MenuAction=>{
    const selected=()=>{
      const live=current();
      return live?.sheet===sheet?{...live,range:itemAt(ranges, 0),ranges}:undefined;
    };
    return {...pictureAction(view,selected,read,{mode:'output'},pick,pictureUrl),
      icon:'image',disabled:ranges.length!==1};
  };
}

function pictureAction(view:SheetWorkbench,selected:()=>SheetSelection|undefined,read:Read,
  action:PictureAction,pick?:RangePicker,pictureUrl?:Resource,sheetName?:string):MenuAction {
  const {tools}=view,{mode}=action;
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const title=mode==='output'?t('输出单元格为图片','Export cells as image'):
    mode==='cell'?t('批量插图 · 嵌入单元格','Insert pictures in cells'):t('批量插图 · 浮于单元格','Insert floating pictures');
  return {label:title,run:()=>tools.app.act(async()=>{
    const selection=selected();
    if(!selection||(selection.ranges?.length??0)>1)throw new Error(t('请选择一个连续区域','Select one contiguous range'));
    const sheet=selection.sheet,output=mode==='output';
    const dialog=element('dialog','sheet-settings sheet-picture-import');
    dialog.style.inlineSize='min(720px,94vw)';dialog.setAttribute('aria-label',title);
    const form=element('div','sheet-local-body sheet-range-fields'),params=element('div','sheet-local-body sheet-range-fields');
    const preview=element('div','sheet-local-body'),footer=element('div','sheet-settings-actions'),status=element('div','muted');
    status.setAttribute('role','status');status.style.overflowWrap='anywhere';
    let generation=0,timer=0,busy=false,controller=new AbortController();
    let apply:(()=>Promise<void>)|undefined;
    const cancel=t('取消','Cancel'),confirm=t('确定','OK');
    const close=()=>{controller.abort();generation++;window.clearTimeout(timer);dialog.close();dialog.remove()};
    const dismiss=button(cancel,close);
    const submit=button(output?t('保存图片','Save image'):t('开始插入','Insert pictures'),()=>void commit(),undefined,'primary-button');
    const allow=input(t('确认覆盖已有数据','Replace existing values'),'','checkbox');
    const warning=field(allow.placeholder,allow);
    const wrap=()=>{const row=element('div','sheet-settings-actions');row.style.margin='0';row.style.justifyContent='start';return row};
    const files:OfficeFile[]=[];
    const add=(text:string,control:HTMLInputElement|HTMLSelectElement)=>{
      const label=field(text,control);params.append(label);return label;
    };
    const absolute=(cell:string)=>{
      const at=sheetAddress(cell);
      if(!at||!sheetName)return cell;
      const qualifier=/^[a-zA-Z_㐀-鿿][a-zA-Z_㐀-鿿0-9.]*$/u.test(sheetName)?sheetName:"'"+sheetName.replaceAll("'","''")+"'";
      return '='+qualifier+'!$'+sheetColumn(at.column)+'$'+at.row;
    };
    function location(name:string,initial:string,single=false){
      const value=input(name,initial),row=wrap();
      value.style.flex='1';row.append(element('span','',name),value);
      if(pick)row.append(button(t('从网格选择','Pick from grid')+' · '+name,()=>{
        const dock=element('div','sheet-setup-picker'),temp=input(name,value.value);
        temp.readOnly=true;temp.style.minInlineSize='0';dock.style.maxInlineSize='calc(100vw - 28px)';
        const finish=(accept:boolean)=>{
          restore?.();dock.remove();dialog.showModal();
          if(accept)value.value=temp.value;
          value.focus();schedule();
        };
        dock.append(temp,button(confirm,()=>finish(true)),button(cancel,()=>finish(false)));
        document.body.append(dock);dialog.close();
        const restore=pick(raw=>{
          const a=sheetRange(raw);if(a)temp.value=single?absolute(ref(a.start.row,a.start.column)):output?pictureRangeLabel(raw):raw;
        });
        if(!restore)finish(false);
      },'scan'));
      params.append(row);return {row,value};
    }
    const verify=()=>{if(selected()?.sheet!==sheet)throw new Error(t('请返回原工作表','Return to the original worksheet'))};
    let draw:(token:number)=>Promise<void>;
    if(action.mode!=='output'){
      const bar=wrap(),list=element('div','sheet-local-body');
      const showList=()=>{
        list.replaceChildren();
        files.forEach((file,i)=>{
          const row=wrap(),thumb=element('img'),name=element('span','',file.name);
          thumb.src='data:'+file.mime+';base64,'+file.base64;
          thumb.width=48;thumb.height=32;thumb.style.objectFit='contain';name.style.overflowWrap='anywhere';
          const move=(delta:number)=>{const item=itemAt(files.splice(i,1), 0);files.splice(i+delta,0,item);showList()};
          const up=button(t('上移','Move up'),()=>move(-1)),down=button(t('下移','Move down'),()=>move(1));
          up.disabled=!i;down.disabled=i===files.length-1;
          row.append(thumb,name,up,down,button(t('移除','Remove'),()=>{files.splice(i,1);showList()}));
          list.append(row);
        });schedule();
      };
      bar.append(button(t('添加文件','Add files'),()=>view.files(['添加图片','Add pictures'],['png','jpg','jpeg','gif'],async data=>{
        if(!dialog.open)return;
        if([...files,...data].reduce((sum,file)=>sum+file.base64.length,0)>80*1024*1024)
          throw new Error(t('图片总大小超出导入上限','Image size limit exceeded'));
        files.push(...data);showList();
      })),button(t('按名称排序','Sort by name'),()=>{files.sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true}));showList()}),
      button(t('清空','Clear'),()=>{files.length=0;showList()}));
      const queue=element('section','sheet-local-body picture-queue');
      const drop=element('div','picture-empty',t('添加本地图片后，可调整顺序并预览插入位置。','Add local pictures to reorder and preview their positions.'));
      queue.append(bar,list,drop,preview);
      form.classList.add('picture-placement');form.append(queue);
      dialog.style.inlineSize='min(920px,94vw)';
      function options<T extends string>(label:string,choices:[T,string][],initial:T,segments=false){
        const panel=element('fieldset','picture-choices'+(segments?' segmented':''));
        panel.append(element('legend','',label));
        const inputs=choices.map(([key,text])=>{
          const radio=input(text,key,'radio'),wrapper=element('label');
          radio.name=label;radio.checked=initial===key;
          wrapper.append(radio,element('span','',text));panel.append(wrapper);
          return radio;
        });
        params.append(panel);
        return {panel,get value(){return choices.find((_,index)=>inputs[index]?.checked)?.[0]??initial}};
      }
      const insertion=options(t('插入方式','Placement'),[['float',t('浮于单元格','Float over cells')],['cell',t('嵌入单元格','In cells')],['stack',t('悬浮叠放','Stack')]],action.mode,true);
      const start=location(t('起始单元格','Starting cell'),absolute(selection.cell),true);
      const direction=options(t('排列方向','Direction'),[['column',t('按列竖排','Down')],['row',t('按行横排','Across')]],'column');
      const count=input(t('列数或行数','Columns or rows'),'1','number');count.min='1';
      const axis=element('span','',t('列','columns'));direction.panel.append(count,axis);
      const shape=options(t('表格行高','Row height'),[['default',t('默认','Default')],['custom',t('自定义','Custom')]],'default');
      const height=input(t('行高（磅）','Height in points'),'100','number');
      height.min='20';height.max='400';height.disabled=true;
      shape.panel.append(height,element('span','muted',t('磅 (20–400)','pt (20–400)')));
      const names=options(t('添加图片名','Add file name'),[['none',t('不添加','None')],['right',t('图片右侧','Right')],['left',t('图片左侧','Left')]],'none');
      const match=options(t('图片名匹配','Match names'),[['none',t('不做匹配','None')],['exact',t('精确匹配','Exact')],['fuzzy',t('模糊匹配','Contains')]],'none');
      const keys=location(t('图片名区域','Names range'),selection.range);
      const sync=()=>{
        const stack=insertion.value==='stack';
        direction.panel.hidden=names.panel.hidden=match.panel.hidden=stack;
        keys.row.hidden=stack||match.value==='none';height.disabled=shape.value!=='custom';
        axis.textContent=direction.value==='column'?t('列','columns'):t('行','rows');
        drop.hidden=files.length>0;
      };
      params.addEventListener('input',sync);sync();
      draw=async token=>{
        sync();
        const stack=insertion.value==='stack';
        const origin=sheetRange(start.value.value);
        if(!origin||origin.start.row!==origin.end.row||origin.start.column!==origin.end.column||
          origin.sheet!==undefined&&origin.sheet.toLowerCase()!==sheetName?.toLowerCase())
          throw Error(t('请选择当前工作表的一个起始格','Select one starting cell on this sheet'));
        const options:ImportOptions={mode:insertion.value,start:ref(origin.start.row,origin.start.column),direction:direction.value,
          count:stack?1:Number(count.value),...optionalField('rowHeight', shape.value==='custom'?Number(height.value):undefined),
          names:stack?'none':names.value,match:stack?'none':match.value,keys:keys.value.value};
        const plan=await planPictureImport(read,sheet,files,options,t);
        if(token!==generation)return;
        const table=element('table','sheet-range-preview');
        for(const placement of plan.placements){
          const tr=table.insertRow();
          for(const label of [itemAt(files, placement.file).name,placement.cell,placement.caption??'']){const c=tr.insertCell();c.textContent=c.title=label}
        }
        preview.append(element('strong','',t('插入预览','Placement preview')),table);
        const warnings=[...plan.warnings];
        if(plan.occupied.length)warnings.push(t('将覆盖 ','Replace ')+plan.occupied.join('、'));
        status.textContent=warnings.join(' · ');warning.hidden=!plan.occupied.length;
        if(plan.commands.length)apply=async()=>{
          await read({view:'xlsx-agent-ast',expected:plan.expected,selector:{scope:'sheet',sheetId:sheet,limit:1}});
          verify();await action.batch(plan.commands);
        };
      };
    }else{
      const scope=select(t('输出范围','Scope'),[['range',t('选中的区域','Selected range')],['sheet',t('当前工作表','Current worksheet')]]);
      add(scope.ariaLabel??'',scope);
      const source=location(t('选区','Range'),pictureRangeLabel(selection.range));
      const format=select(t('输出格式','Format'),[['png','PNG'],['jpeg','JPEG']]);add(format.ariaLabel??'',format);
      const scale=select(t('输出品质','Resolution'),[['2',t('标清（2 倍）','Standard (2×)')],['1',t('原始尺寸','Original size')]]);add(scale.ariaLabel??'',scale);
      const color=select(t('输出颜色','Color'),[['color',t('彩色','Color')],['grey',t('灰度','Grayscale')],['mono',t('黑白','Black and white')]]);
      add(color.ariaLabel??'',color);
      const watermark=input(t('自定义水印（留空为无水印）','Watermark (blank for none)'));add(watermark.placeholder,watermark);
      draw=async token=>{
        source.row.hidden=scope.value==='sheet';
        itemAt(scope.options, 0).textContent=t('选中的区域','Selected range')+'('+source.value.value+')';
        const options:ExportOptions={source:source.row.hidden?'*':source.value.value,format:format.selectedValue(),
          color:color.selectedValue(),scale:Number(scale.value),watermark:watermark.value};
        const capture=await planPictureExport(read,sheet,options.source,options.scale,t);
        if(token!==generation)return;
        const canvas=await renderPictureExport(capture,options,pictureUrl??(async()=>{throw new Error('Image resource unavailable')}),controller.signal);
        if(token!==generation)return;
        canvas.style.maxWidth='100%';canvas.style.height='auto';
        preview.append(element('strong','',capture.area+' · '+capture.width+' × '+capture.height+' px'),canvas);
        apply=async()=>{
          await read({view:'xlsx-agent-ast',expected:capture.expected,selector:{scope:'sheet',sheetId:sheet,limit:1}});
          verify();
          const blob=await new Promise<Blob>((resolve,reject)=>canvas.toBlob(data=>data?resolve(data):reject(new Error('Image export failed')),'image/'+options.format,.95));
          const url=URL.createObjectURL(blob),link=element('a');link.href=url;
          link.download=capture.name+'-'+capture.area.replace(':','-')+'.'+options.format;
          link.click();window.setTimeout(()=>URL.revokeObjectURL(url),30000);
        };
      };
    }
    function schedule(){
      if(busy)return;
      controller.abort();controller=new AbortController();
      const token=++generation;
      window.clearTimeout(timer);apply=undefined;submit.disabled=true;allow.checked=false;warning.hidden=true;preview.replaceChildren();status.textContent='';
      timer=window.setTimeout(async()=>{
        try{verify();await draw(token);if(token===generation)submit.disabled=!apply||!warning.hidden&&!allow.checked}
        catch(error){if(token===generation)status.textContent=error instanceof Error?error.message:String(error)}
      },110);
    }
    async function commit(){
      if(busy||submit.disabled||!apply)return;
      busy=true;form.inert=true;dismiss.disabled=submit.disabled=true;
      try{verify();await apply();close()}
      catch(error){status.textContent=error instanceof Error?error.message:String(error)}
      finally{busy=false;form.inert=false;dismiss.disabled=submit.disabled=false}
    }
    params.oninput=schedule;allow.oninput=()=>{submit.disabled=!apply||!warning.hidden&&!allow.checked};
    form.append(params);if(output)form.append(preview);form.append(status,warning);footer.append(dismiss,submit);
    dialog.oncancel=e=>{e.preventDefault();if(!busy)close()};
    dialog.append(element('h3','',title),form,footer);document.body.append(dialog);dialog.showModal();schedule();
  })};
}
