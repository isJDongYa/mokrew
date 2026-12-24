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
import { projectedPdfEdit, type PdfEdit } from './pdf-edit.js';
import {watermarkStyleControls,type WatermarkImage} from './pdf-watermark-styles.js';
import { element, field, input } from '@mokrew/workbench/ui/elements';
import { itemAt, isList, numeric, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeTools } from '@mokrew/document/ui/office-ribbon';

export type PdfDecoration = 'header' | 'footer' | 'page-number' | 'bates' | 'watermark';
export type PdfDecorationPreview = (edit:Fields,page:number,signal:AbortSignal)=>Promise<Fields>;

export function pdfDecorationCommands(snapshot: Fields, kind: PdfDecoration, options: {
  first: number; last: number; text: string; number: number; digits: number; fontSize: number; color: number[];
  offsetX?:number; offsetY?:number; angle?:number; opacity?:number;
  face?:string;pattern?:string;spacing?:number;
  group?:string; parity?:string; numbering?:string; alignment?:string;
}): Fields {
  const sizes = records(snapshot.pageSizes);
  const { first, last, text, number, digits, fontSize, color } = options;
  if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first < 1 || last < first || last > sizes.length) {
    throw new RangeError('PDF page range is invalid');
  }
  const numbered = kind === 'page-number' || kind === 'bates';
  if (numbered && (!Number.isSafeInteger(number) || number < 0 || !Number.isSafeInteger(number + last - first))) {
    throw new RangeError('PDF page numbering has an invalid starting value');
  }
  if (kind === 'bates' && (!Number.isSafeInteger(digits) || digits < 1 || digits > 12)) {
    throw new RangeError('PDF Bates numbering requires 1–12 digits');
  }
  if ((!numbered && !text.trim()) || text.length > 512 || /[\u0000-\u001f]/u.test(text)
    || !Number.isFinite(fontSize) || fontSize < 6 || fontSize > 96) throw new RangeError('Invalid PDF decoration text or font size');
  const offsetX=options.offsetX ?? 0, offsetY=options.offsetY ?? 0;
  const angle=options.angle ?? (kind==='watermark' ? 28 : 0);
  const opacity=options.opacity ?? 1;
  if (![angle,opacity,offsetX,offsetY].every(Number.isFinite) || Math.abs(angle)>180 || opacity<=0 || opacity>1) {
    throw new RangeError('PDF decoration requires valid offsets, an angle from −180° through 180°, and opacity above zero');
  }
  const measure = document.createElement('canvas').getContext('2d');
  const face=kind==='watermark'?options.face:undefined;
  const font=face==='Courier'?'Courier New':face==='Times-Roman'?'Times New Roman':face==='SimSun'?'Songti SC':'Arial';
  if (measure) measure.font = fontSize + 'px "'+font+'", "Songti SC", sans-serif';
  const id=(options.group??kind).trim();
  const parity=options.parity??'all';
  if(!/^[A-Za-z0-9_-]{1,48}$/u.test(id))throw new Error('Use 1–48 letters, digits, underscores or hyphens for a group name');
  const sequence=kind==='page-number'&&first===1&&last===sizes.length&&parity==='all'&&options.numbering!=='fixed';
  const furniture=kind==='header'||kind==='footer';
  const alignment=options.alignment??'left';
  if(furniture && !['left','right','center'].includes(alignment))throw new Error('Invalid header or footer alignment');
  const commands = sizes.slice(first - 1, last).flatMap((page, index) => {
    if(parity!=='all'&&(first+index)%2!==Number(parity==='odd'))return [];
    const value = numbered ? text + String(number + index).padStart(kind === 'bates' ? digits : 0, '0')
      : furniture ? text.replace(/\{(page|pages)\}/gu,(_,name:string)=>String(name==='page'?first+index:sizes.length)) : text;
    const rotation = numeric(page.rotation);
    const unit = numeric(page.userUnit) || 1;
    const crop = page.cropBox;
    if (!isList(crop) || crop.length !== 4) throw new Error('PDF page has no visible bounds');
    const [left, bottom, right, top] = [numeric(crop[0]),numeric(crop[1]),numeric(crop[2]),numeric(crop[3])];
    const width = numeric(page.width), height = numeric(page.height);
    const length = measure?.measureText(value).width ?? value.length * fontSize * .55;
    const radians=angle*Math.PI/180;
    const vx=length*Math.cos(radians),vy=length*Math.sin(radians);
    const inline=offsetX+(kind==='watermark' || furniture&&alignment==='center' ? (width-vx)/2
      : numbered||furniture&&alignment==='right' ? width-24-vx : 24);
    const block=offsetY+(kind==='watermark' ? (height+vy)/2 : kind==='header' ? 24+fontSize : height-(kind==='bates'?44:24));
    if ([inline,inline+vx].some(position=>position<0 || position>width)
      || [block,block-vy].some(position=>position<fontSize || position>height)) {
      throw new RangeError('PDF decoration does not fit its page');
    }
    const i = inline / unit, b = block / unit;
    const point = rotation === 90 ? { x: left + b, y: bottom + i }
      : rotation === 180 ? { x: right - i, y: bottom + b }
      : rotation === 270 ? { x: right - b, y: top - i } : { x: left + i, y: top - b };
    const spacing=options.spacing??144;
    let grid:number[]|undefined;
    if(kind==='watermark'&&options.pattern==='tile'){
      if(!Number.isFinite(spacing)||spacing<=0||spacing>14400)throw new Error('Invalid watermark spacing');
      const step=spacing/unit;
      const cols=Math.floor((right-left)/(2*step)),rows=Math.floor((top-bottom)/(2*step));
      if((2*cols+1)*(2*rows+1)>225)throw new Error('请增大水印间距，每页最多支持 225 个平铺位置。');
      grid=[cols,rows,step,step];
    }
    return [{ operation: 'appendText', pageNumber: first + index, text: value, ...point, fontSize: fontSize / unit,
      decoration:{role:kind,id,...(face?{face}:{}),...(grid?{grid}:{}),...(sequence?{policy:'sequence',start:number,prefix:text}:{policy:'fixed'})},
      color, rotationDegrees: (rotation + angle) % 360, ...(opacity===1 ? {} : {opacity}) }];
  });
  if(!commands.length)throw new Error('No page in the selected range matches this parity');
  return commands.length === 1 ? itemAt(commands, 0) : { operation:'batch',edits:commands };
}

export function showPdfDecorationForm(tools:OfficeTools<PdfEdit>, anchor:HTMLElement | DOMRect,
  fields:OfficeField[], prepare:(values:Record<string,string>)=>Fields, inspect:PdfDecorationPreview,
  options:{page:number;total:number;signal:AbortSignal;automatic?:boolean;note?:string;watermarkImage?:WatermarkImage;commit?:(edit:Fields)=>Promise<void>}): void {
  if (options.signal.aborted) return;
  const label=tools.label.bind(tools);
  const panel=element('div','menu form-popover pdf-decoration-form');
  const form=element('form');
  const inputs=fields.map(spec=>{
    if(spec.options){
      const control=element('select','office-select');
      control.setAttribute('aria-label',label(spec.label));
      for(const [value,caption] of spec.options)control.add(new Option(label(caption),value));
      control.value=spec.value??'';
      return {id:spec.id,control,view:field(label(spec.label),control)};
    }
    if(spec.id==='parity'||spec.id==='numbering') {
      const control=element('select','office-select');
      control.setAttribute('aria-label',label(spec.label));
      const choices=spec.id==='parity'
        ? [['all',label(['全部','All'])],['odd',label(['奇数页','Odd pages'])],['even',label(['偶数页','Even pages'])]]
        : [['sequence',label(['全册随页序更新','Renumber whole document'])],['fixed',label(['固定在原页','Keep on original page'])]];
      for(const [value,caption] of choices)control.add(new Option(caption,value));
      control.value=spec.value??'';
      return {id:spec.id,control,view:field(label(spec.label),control)};
    }
    const control=input(label(spec.label),spec.value,spec.type);
    if (spec.type==='number') control.step='any';
    return {id:spec.id,control,view:field(label(spec.label),control)};
  });
  const settings=element('div','pdf-decoration-fields');
  settings.append(...inputs.map(entry=>entry.view));
  const pageLabel=label(['预览页','Preview page']);
  const page=input(pageLabel,String(options.page),'number');
  page.min='1';
  page.max=String(options.total);
  const preview=element('button','',label(['预览实际页面','Preview PDF page']));
  preview.setAttribute('aria-label',preview.textContent ?? '');
  preview.type='button';
  const confirm=element('button','primary-button',label(['应用','Apply']));
  confirm.setAttribute('aria-label',confirm.textContent ?? '');
  confirm.type='submit';
  const status=element('p','muted pdf-decoration-status');
  status.setAttribute('role','status');
  const paper=element('img','pdf-decoration-draft');
  paper.hidden=true;
  const actions=element('div','pdf-decoration-actions');
  actions.append(field(pageLabel,page),preview,confirm);
  if(options.note)form.append(element('p','muted',options.note));
  if(inputs.some(({id})=>id==='alignment'))form.append(element('p','muted',label([
    '文字中可用 {page} 表示当前页，{pages} 表示文档总页数。同名组只更新所选页。',
    'Use {page} for the current page and {pages} for the document total. A matching group updates only the selected pages.',
  ])));
  form.append(settings,actions,status,paper);
  panel.append(form);
  let active:AbortController|undefined;
  let timer=0;
  let previewing=options.automatic===true;
  const dispose=()=>{
    active?.abort();
    window.clearTimeout(timer);
  };
  const values=()=>Object.fromEntries(inputs.map(({id,control})=>[id,control.value]));
  function showPreview():void {
    if (!panel.isConnected || options.signal.aborted || confirm.disabled) return;
    previewing=true;
    active?.abort();
    const pending=new AbortController();
    active=pending;
    const signal=AbortSignal.any([options.signal,pending.signal]);
    paper.hidden=true;
    status.textContent=label(['正在渲染预览…','Rendering preview…']);
    tools.app.act(async()=>{
      try {
        const plan=prepare(values());
        const selected=page.valueAsNumber;
        const edit=plan.operation==='batch' ? records(plan.edits).find(item=>item.pageNumber===selected)
          : selected>=numeric(plan.pageNumber) && selected<=numeric(plan.lastPage ?? plan.pageNumber) ? plan : undefined;
        if (!edit) throw new RangeError(label(['预览页须在应用范围内。','Choose a preview page in the affected range.']));
        const result=await inspect(edit,selected,signal);
        if (signal.aborted || pending!==active || !panel.isConnected) return;
        const width=Number(numeric(result.width).toFixed(1)),height=Number(numeric(result.height).toFixed(1));
        const caption=label(['第 ','Page '])+selected+label([' 页',''])+' · '+width+' × '+height+' pt';
        paper.alt=caption;
        paper.src='data:image/png;base64,'+stringValue(result.image);
        paper.hidden=false;
        const under=edit.operation==='setPageBackground'||edit.layer==='back';
        status.textContent=caption+' · '+(edit.operation==='removePageWatermark'
          ? label(['移除选中水印后','After removing the selected watermark'])
          : edit.operation==='removePageDecoration'?label(['移除选中页面装饰后','After removing the selected page decoration'])
          : under?label(['正文下方','Below page content']):label(['正文上方','Above page content']))
          +(edit.operation==='appendText' ? ' · '+String(edit.rotationDegrees??0)+'° · '+label(['不改变页标签','Page labels unchanged']) : '');
      } catch(error) {
        if (!signal.aborted) status.textContent=error instanceof Error ? error.message : String(error);
      }
    });
  }
  preview.addEventListener('click',showPreview);
  const preset=inputs.find(item=>item.id==='preset')?.control;
  if(preset||options.watermarkImage)watermarkStyleControls(tools,settings,inputs,status,()=>prepare(values()),options.watermarkImage);
  preset?.addEventListener('change',()=>{
    if(!preset.value)return;
    previewing=true;
    if(preset.value.startsWith('saved:'))return;
    const text=preset.value;
    const style:Record<string,string>={text,face:'',pattern:'single',spacing:'144',size:'42',angle:'32',opacity:'32',
      color:text==='内部资料'?'#475d74':'#b0232a',offsetX:'0',offsetY:'0'};
    for(const {id,control} of inputs)if(style[id]!==undefined)control.value=style[id];
  });
  function queuePreview():void {
    if (!previewing || confirm.disabled) return;
    dispose();
    paper.hidden=true;
    timer=window.setTimeout(showPreview,180);
  }
  form.addEventListener('input',queuePreview);
  form.addEventListener('change',queuePreview);
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if (confirm.disabled || options.signal.aborted) return;
    status.textContent='';
    confirm.disabled=true;
    dispose();
    tools.app.act(async()=>{
      try {
        const edit=prepare(values());
        if(options.commit)await options.commit(edit);
        else await tools.dispatch(projectedPdfEdit(edit));
        if (panel.isConnected) tools.app.popups.close();
      } catch(error) {
        status.textContent=error instanceof Error ? error.message : String(error);
      } finally {
        confirm.disabled=false;
      }
    });
  });
  function close():void { remove() }
  // Loading the real page preview resizes the popup. Its ribbon group
  // can collapse at this point, invalidating the original button.
  const location=anchor instanceof HTMLElement?anchor.getBoundingClientRect():anchor;
  const remove=tools.app.popups.open(location,panel,true,false,'bottom',()=>{
    dispose();
    options.signal.removeEventListener('abort',close);
  });
  options.signal.addEventListener('abort',close,{once:true});
  if (previewing) showPreview();
}
