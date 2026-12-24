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
import type { WordTools } from './word-tools.js';
import type { ImageData } from '../engine/docxRuntime/wordCommandInputs.js';
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { cloneWordElement, wordCanvasContext } from './word-dom.js';
import { fitDrawingLine, isDrawingLinePreset, snapDrawingLineEndpoint } from '@mokrew/document/drawing/drawing-line';
import { frameWordPicture, pictureBatchMenu } from './word-picture-batch.js';
import { wordSplitButton } from './word-split-button.js';
import { wordAlignmentItems, wordGroupActions } from './word-grouping.js';
import { pictureMask, pictureCropPresets } from './word-picture-crop-presets.js';
import { rasterizeWordSvg, wordVectorColor } from './word-vector-icon.js';
import { paintPictureStyle, pictureStyleTool, pictureStyleMenus, pictureCamera } from './word-picture-style.js';
import { cm, pts, flag, unit, wordCentimeters, wordLauncher, openWordSettings, type Values } from './word-settings.js';
import { element, icon } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, isList, numeric, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTab } from '@mokrew/document/ui/office-ribbon';
import type { WordWorkbench } from './word-workbench.js';

const pictureTypes = ['png', 'jpeg', 'jpg', 'gif'];
const pictureAndVectorTypes=[...pictureTypes,'svg'];
const cropLabels = {
  left: ['左侧（%）', 'Left (%)'], top: ['上侧（%）', 'Top (%)'],
  right: ['右侧（%）', 'Right (%)'], bottom: ['下侧（%）', 'Bottom (%)'],
} as const;

type FileData = { name: string; mime: string; base64: string };
type CropSide = keyof typeof cropLabels;
type PictureCrop = Record<CropSide, number>;
export type WordPictureCropActions = {
  active?: string;
  originals: Map<string,{width:number; height:number; rotation:number}>;
  sizes?: HTMLElement;
  start: (drawingId: string, ratio?:number) => void;
  apply: () => void;
  cancel: () => void;
};

export function insertWordPictureControl(view:WordWorkbench,afterParagraphId:string) {
  const canvas=element('canvas');
  canvas.width=384;canvas.height=240;
  const g=wordCanvasContext(canvas);
  g.fillStyle='#f3f6fa';g.fillRect(0,0,384,240);
  g.strokeStyle='#8a9ab1';g.lineWidth=3;g.setLineDash([9,6]);g.strokeRect(3,3,378,234);
  g.setLineDash([]);g.lineWidth=6;g.lineJoin='round';
  g.strokeRect(129,61,126,96);g.beginPath();g.arc(219,86,9,0,Math.PI*2);g.stroke();
  g.beginPath();g.moveTo(129,136);g.lineTo(165,96);g.lineTo(201,134);g.lineTo(222,111);g.lineTo(255,145);g.stroke();
  const title=view.tools.label(['图片','Picture']);
  view.tools.app.act(()=>view.tools.dispatch({kind:'word.insertContentControl',afterParagraphId,
    controlType:'picture',title,value:'',showingPlaceholder:true,alt:title,
    fileName:'picture-placeholder.png',mimeType:'image/png',base64:itemAt(canvas.toDataURL().split(','),1),width:144,height:90}));
}

export function chooseWordPicture(view: WordWorkbench, anchor: HTMLElement, target: Fields,
  place?:(command:WordCommand<'word.insertImage'>)=>void): void {
  const caption = ['插入图片', 'Insert picture'] as const;
  const prepare=async (file:FileData): Promise<WordCommand<'word.insertImage'>>=>{
    const source = await pictureFile(view,file);
    const scale = Math.min(0.75, 260 / source.width, 220 / source.height);
    return {kind:'word.insertImage', ...target, ...source.media, width: source.width * scale, height: source.height * scale };
  };
  if(place) {
    view.file(caption,anchor,pictureAndVectorTypes,async file=>place(await prepare(file)));
    return;
  }
  view.files(caption,pictureAndVectorTypes,async files=>{
    const commands=await Promise.all(files.map(prepare));
    if(!commands.length)return;
    // At a shared text offset the editor appends inline drawings in command order.
    await view.tools.dispatch(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands});
  });
}

async function pictureFile(view:WordWorkbench,file:FileData): Promise<{ width:number; height:number; media:ImageData }> {
  if (/\.svg$/iu.test(file.name)) {
    const {pngBase64,width,height}=await rasterizeWordSvg(view,file.base64);
    return {width,height,media:{fileName:file.name,svgBase64:file.base64,mimeType:'image/png',base64:pngBase64}};
  }
  if (file.mime!=='image/png' && file.mime!=='image/jpeg' && file.mime!=='image/gif') {
    throw new Error(view.tools.label(['不支持的图片格式', 'Unsupported picture format']));
  }
  const sample=new Image();
  sample.src='data:'+file.mime+';base64,'+file.base64;
  await sample.decode();
  return {width:sample.naturalWidth,height:sample.naturalHeight,media:{fileName:file.name,mimeType:file.mime,base64:file.base64}};
}

export function replaceWordPicture(view: WordWorkbench, anchor: HTMLElement, picture:Fields) {
  if (picture.contentLocked) return;
  view.file(['替换图片', 'Replace picture'], anchor, pictureAndVectorTypes, async file =>{
    const source=await pictureFile(view,file);
    const frame=numeric(picture.width)/numeric(picture.height);
    const crop=picture.controlId && Number.isFinite(frame) && frame>0
      ? frameWordPicture(source.width/source.height,frame,50,50):undefined;
    await view.tools.dispatch({kind:'word.replaceImage',drawingId:stringValue(picture.drawingId),...source.media,...optionalField('crop',crop)});
  });
}

export function wordPictureTurns(view: WordWorkbench, picture: Fields) {
  const command=(angle:number)=>({kind:'word.setImageProperties' as const,drawingId:stringValue(picture.drawingId),
    rotation:(numeric(picture.rotation)+angle+360)%360});
  return [view.tools.item(['向左旋转 90°','Rotate left 90°'],command(-90),'rotate-ccw'),
    view.tools.item(['向右旋转 90°','Rotate right 90°'],command(90),'rotate-cw'),
    view.tools.item(['水平翻转','Flip horizontally'],{kind:'word.setImageProperties',drawingId:stringValue(picture.drawingId),flipH:!picture.flipH},'flip-horizontal'),
    view.tools.item(['垂直翻转','Flip vertically'],{kind:'word.setImageProperties',drawingId:stringValue(picture.drawingId),flipV:!picture.flipV},'flip-vertical'),
    {label:view.tools.label(['旋转所有图片','Rotate pictures']),run:()=>view.processWordPictures?.('rotate',stringValue(picture.drawingId)),separated:true}];
}

export function wordPictureLayers(view:WordWorkbench,picture:Fields|undefined,peers:readonly string[],readOnly:boolean) {
  const {tools}=view;
  const drawingId=stringValue(picture?.drawingId);
  const index=peers.indexOf(drawingId);
  const movable=!readOnly && picture?.placement==='floating' && !object(picture.anchor).locked && index>=0;
  return (direction:'forward'|'backward')=>{
    const front=direction==='forward';
    const stepLabel=front?['上移一层','Bring forward'] as const:['下移一层','Send backward'] as const;
    const edgeLabel=front?['置于顶层','Bring to front'] as const:['置于底层','Send to back'] as const;
    const options=front?['上移选项','Bring forward options'] as const:['下移选项','Send backward options'] as const;
    const enabled=movable && !!peers[index+(front?1:-1)];
    const command=enabled?{kind:'word.shiftImageLayer' as const,drawingId,direction,peerIds:[...peers]}:undefined;
    const step=tools.item(stepLabel,command);
    const boundary=tools.item(edgeLabel,enabled?{kind:'word.setImageProperties',drawingId,
      layerTarget:itemAt(peers,front?peers.length-1:0),layerPosition:front?'above':'below'}:undefined);
    return {command,stepLabel,options,step,boundary,children:[step,boundary]};
  };
}

export function pictureExtraction(view:WordWorkbench,picture:Fields) {
  if(!view.wordImageText || !picture.resourceId || picture.vectorResourceId || object(picture.pictureSources).linked)return [];
  const {tools}=view;
  return [
    {label:tools.label(['提取原图','Extract original']),icon:'image-down',
      run:()=>view.processWordPictures?.('raw',stringValue(picture.drawingId))},
    {label:tools.label(['图片转文字','Image to text']),icon:'text',run:()=>view.wordImageText?.('text',picture)},
  ];
}

export function wordPictureRibbon(view: WordWorkbench, picture: Fields, readOnly: boolean, peers: readonly string[] = [],
  cropActions?: WordPictureCropActions,palette:Fields={}): OfficeTab {
  const tools = view.tools;
  const drawingId = stringValue(picture.drawingId);
  const crop = object(picture.crop);
  const update = (values: Fields) => ({ kind: 'word.setImageProperties' as const, drawingId, ...values });
  const replace=tools.action(['替换图片', 'Replace picture'], 'image-up', anchor => replaceWordPicture(view,anchor,picture), { disabled: readOnly });
  if(picture.pictureUnavailable) return {...tools.tab('picture',['图片格式','Picture format'],
    tools.group(['修复图片','Repair picture'],replace)),contextual:true};
  const layers=wordPictureLayers(view,picture,peers,readOnly);
  if (cropActions?.active === drawingId && !readOnly) {
    return { ...tools.tab('picture', ['图片格式', 'Picture format'], tools.group(['裁剪', 'Crop'],
      tools.primary(tools.action(['应用裁剪', 'Apply crop'], 'check', cropActions.apply)),
      tools.action(['取消裁剪', 'Cancel crop'], 'x', cropActions.cancel), cropActions.sizes,
    )), contextual: true };
  }
  const w = numeric(picture.width), h = numeric(picture.height);
  const locked = () => picture.lockAspect === true;
  const lock = tools.action(['锁定纵横比','Lock aspect ratio'],'lock',
    ()=>tools.app.act(()=>tools.dispatch(update({lockAspect:!locked()}))),{pressed:locked(),disabled:readOnly || !cropActions || !w || !h});
  const size = wordCentimeters(tools,[
    {name:['图片宽度（厘米）','Picture width (cm)'],value:w,update:width=>update({width,...(locked()?{height:h*width/w}:{})})},
    {name:['图片高度（厘米）','Picture height (cm)'],value:h,update:height=>update({height,...(locked()?{width:w*height/h}:{})})},
  ],!readOnly && w>0 && h>0);
  function sizeLimits() {
    // The paired dimension must also fit the native extent after twip rounding.
    for (const [axis,input] of size.querySelectorAll('input').entries()) {
      const ratio = axis === 0 ? w / h : h / w;
      const linked = locked() && Number.isFinite(ratio) && ratio > 0;
      input.min = String(linked ? Math.max(.01, Math.ceil(ratio) / 100) : .01);
      input.max = String(linked ? Math.min(352, Math.floor(35200 * ratio) / 100) : 352);
    }
  }
  sizeLimits();
  const dimensions=['图片尺寸设置','Picture size settings'] as const;
  const sizeWindow=wordLauncher(tools,dimensions,anchor=>{
    let last='width',aspect=w/h;
    const link=(axis:'width'|'height',other:string)=>(draft:Values):Values=>{
      last=axis;
      if(draft.lockAspect!=='true'||!draft[axis])return {};
      const ratio=axis==='width'?1/aspect:aspect;
      return {[other]:String(Number((Number(draft[axis])*ratio).toFixed(2)))};
    };
    openWordSettings(tools,anchor,dimensions,[{name:['大小','Size'],requireChanges:true,fields:[
      {...unit('width',['宽度（厘米）','Width (cm)'],cm(w),.01,352),step:.01,link:link('width','height')},
      {...unit('height',['高度（厘米）','Height (cm)'],cm(h),.01,352),step:.01,link:link('height','width')},
      {...flag('lockAspect',['锁定纵横比','Lock aspect ratio'],locked()),link:draft=>{
        if(draft.lockAspect==='true'&&Number(draft.width)>0&&Number(draft.height)>0) {
          aspect=Number(draft.width)/Number(draft.height);
          last='';
        }
        return {};
      }},
    ]}],(draft,dirty)=>{
      const lockAspect=draft.lockAspect==='true';
      const change:Fields=dirty.has('lockAspect')?{lockAspect}:{};
      if(dirty.has('width')||dirty.has('height')){
        const width=pts(Number(draft.width)),height=pts(Number(draft.height));
        if(!last||!lockAspect)Object.assign(change,{width:dirty.has('width')?width:w,height:dirty.has('height')?height:h});
        else Object.assign(change,last==='width'?{width,height:width/aspect}:{height,width:height*aspect});
      }
      return update(change);
    });
  },!readOnly&&!!cropActions&&w>0&&h>0);
  const original = cropActions?.originals.get(drawingId);
  const resetSize = tools.command(['还原初始尺寸','Restore initial size'],'undo-2',
    !readOnly && original && (original.width !== w || original.height !== h) ? update({width:original.width,height:original.height}) : undefined);
  const resetRotation = tools.command(['还原初始旋转','Restore initial rotation'],'rotate-ccw',
    !readOnly && original && original.rotation !== numeric(picture.rotation) ? update({rotation:original.rotation}) : undefined);
  const style = object(picture.pictureStyle);
  // Leave unsupported authored line/effect definitions alone when resetting a
  // different picture adjustment. Shape transparency is independent of the image.
  const defaults: Fields = {borderWidth:0,effect:'none',softEdge:0,reflection:null,camera:null,threshold:null,brightness:0,contrast:0,grayscale:false,transparency:0};
  const clear = Object.fromEntries(Object.entries(defaults).filter(([key]) => style[key] !== undefined));
  const resetStyle = tools.command(['重设图片样式','Reset picture style'],'rotate-ccw',
    !readOnly && Object.keys(clear).length ? update({pictureStyle:clear}) : undefined);
  const preview = (button:HTMLButtonElement, next:Fields, description:string) => {
    if (button.disabled) return;
    button.setAttribute('aria-description',description);
    let sample:HTMLElement|undefined;
    function close() { sample?.remove(); sample = undefined }
    function show() {
      if (sample || !button.isConnected) return;
      const pane = button.closest('.document-pane') ?? document;
      const img = pane.querySelector<HTMLImageElement>('[data-word-picture="'+CSS.escape(drawingId)+'"][data-selected] .word-picture-surface > img');
      if (!img) return;
      const width = numeric(next.width), height = numeric(next.height);
      const scale = Math.min(1, 124 / Math.max(width,height,1));
      const source = cloneWordElement(img, HTMLImageElement);
      source.style.filter = '';
      source.style.opacity = '';
      const thumb = renderWordPicture({...next,width:width*scale,height:height*scale},source);
      const box = element('span','word-picture-reset-sample');
      box.setAttribute('aria-hidden','true');
      box.popover = 'manual';
      const stage = element('span');
      stage.append(thumb);
      box.append(stage,element('span','',description));
      button.append(box);
      sample = box;
      box.showPopover();
      const bounds = button.getBoundingClientRect();
      box.style.left = Math.max(4,Math.min(innerWidth-box.offsetWidth-4,bounds.left))+'px';
      box.style.top = (bounds.bottom+box.offsetHeight+6 < innerHeight ? bounds.bottom+4 : Math.max(4,bounds.top-box.offsetHeight-4))+'px';
    }
    button.addEventListener('pointerenter',show);
    button.addEventListener('focus',show);
    for (const event of ['pointerleave','blur','click']) button.addEventListener(event,close);
    button.addEventListener('keydown',e=>{ if (e.key==='Escape') close() });
  };
  if (original) {
    const sizeText = cm(original.width)+' × '+cm(original.height)+' cm';
    preview(resetSize,{...picture,width:original.width,height:original.height},sizeText+tools.label(['，保留样式、旋转与裁剪',' · Keep style, rotation and crop']));
    preview(resetRotation,{...picture,rotation:original.rotation},original.rotation+'°'+tools.label(['，保留样式、尺寸与裁剪',' · Keep style, size and crop']));
  }
  preview(resetStyle,{...picture,pictureStyle:undefined},tools.label(
    ['清除边框、效果与颜色调整，保留尺寸、旋转与裁剪','Clear border, effects and color changes. Keep size, rotation and crop.']));
  function layer(direction: 'forward' | 'backward') {
    const {stepLabel,command,options,children}=layers(direction);
    const control = tools.command(stepLabel,'layers',command);
    if (control.disabled) {
      const reason = tools.label(readOnly ? ['文档保护或修订限制此操作','Unavailable under protection or tracking']
        : picture.placement !== 'floating' ? ['嵌入型图片随文字排列，请先切换文字环绕。','Choose floating text wrapping first.']
        : ['当前图层没有可交换的相邻对象。','No adjacent picture in this layer.']);
      control.dataset.hint = control.title = reason;
      control.setAttribute('aria-description',reason);
    }
    return wordSplitButton(control,tools.menu(options,'chevron-down',children,true));
  }
  const adjust=(key:'brightness'|'contrast',step:number)=>{
    const now=numeric(style[key]),value=Math.min(100,Math.max(-100,now+step));
    return !readOnly && value!==now ? update({pictureStyle:{brightness:numeric(style.brightness),contrast:numeric(style.contrast),[key]:value}}) : undefined;
  };
  const raster=!!picture.vectorResourceId||!!object(picture.pictureSources).linked;
  const menus=pictureStyleMenus(tools,picture,readOnly,raster?undefined:()=>view.transparentWordPicture?.(picture));
  return { ...tools.tab('picture', ['图片格式', 'Picture format'],
    tools.group(['图片', 'Picture'],
      wordVectorColor(view,picture,palette,readOnly),replace,
      cropActions && tools.primary(tools.action(['裁剪图片', 'Crop picture'], 'crop', () => cropActions.start(drawingId), { disabled: readOnly })),
      cropActions && tools.action(['裁剪选项','Crop options'],'chevron-down',
        anchor=>pictureCropPresets(tools,anchor,picture,ratio=>cropActions.start(drawingId,ratio)),{compact:true,disabled:readOnly}),
      tools.form(cropActions ? ['裁剪数值', 'Crop values'] : ['裁剪图片', 'Crop picture'], 'ruler', Object.entries(cropLabels).map(([id, label]) => ({
        id, label, type: 'number', value: String(numeric(crop[id])),
      })), readOnly ? undefined : values => update({
        crop: Object.fromEntries(Object.keys(cropLabels).map(side => [side, Number(values[side])])),
      })),
      tools.form(['旋转图片', 'Rotate picture'], 'rotate-cw', [
        { id: 'rotation', label: ['角度（°）', 'Angle (°)'], type: 'number', value: String(numeric(picture.rotation)) },
      ], readOnly ? undefined : values => update({ rotation: Number(values.rotation) })),
      tools.form(['替代文本', 'Alternative text'], 'text', [
        { id: 'alt', label: ['图片说明', 'Image description'], type: 'textarea', value: stringValue(picture.alt) },
      ], readOnly ? undefined : values => update({ alt: values.alt ?? '' }))),
    tools.group(['大小','Size'],size,lock,resetSize,resetRotation,sizeWindow),
    tools.group(['图片处理','Picture tools'],
      tools.action(['移除背景','Remove background'],'eraser',()=>view.processWordPictures?.('remove',drawingId),{disabled:readOnly||raster}),
      tools.action(['锐化','Sharpen'],'scan-line',()=>view.processWordPictures?.('sharpen',drawingId),{disabled:readOnly||raster}),
      tools.action(['图片压缩','Compress pictures'],'minimize-2',()=>view.processWordPictures?.('compress',drawingId),{disabled:readOnly||raster}),
      view.wordImageText && tools.menu(['提取图片与文字','Extract picture and text'],'scan-line',
        readOnly?[]:pictureExtraction(view,picture)),
      pictureBatchMenu(view,readOnly,drawingId)),
    tools.group(['排列', 'Arrange'],
      tools.primary(tools.menu(['文字环绕', 'Wrap text'], 'text-wrap', readOnly ? [] : wordPictureWrapActions(view, picture, false))),
      tools.menu(['旋转','Rotate'],'rotate-cw',readOnly?[]:wordPictureTurns(view,picture)),
      tools.menu(['图片对齐','Align pictures'],'align-center',()=>wordAlignmentItems(view)),
      layer('forward'),layer('backward'),...wordGroupActions(view),
      view.wordObjects && tools.action(['选择窗格','Selection pane'],'list-tree',view.wordObjects.toggle,{pressed:view.wordObjects.active()}),
      view.wordObjects && tools.action(['框选对象','Select objects by rectangle'],'box-select',view.wordObjects.toggleBox,
        {pressed:view.wordObjects.boxActive(),disabled:readOnly || picture.placement!=='floating'})),
    tools.group(['样式与效果','Style and effects'],pictureStyleTool(tools,picture,readOnly),resetStyle,
      menus.color,menus.line,menus.effects,
      tools.command(['增加对比度','Increase contrast'],'contrast',adjust('contrast',10),{compact:true}),
      tools.command(['降低对比度','Decrease contrast'],'contrast',adjust('contrast',-10),{compact:true}),
      tools.command(['增加亮度','Increase brightness'],'sun',adjust('brightness',10),{compact:true}),
      tools.command(['降低亮度','Decrease brightness'],'sun',adjust('brightness',-10),{compact:true}),menus.launcher),

  ), contextual: true };
}

type OutlinePoint={x:number;y:number};
const outlineCache=new WeakMap<HTMLImageElement,{src:string;key:string;points:OutlinePoint[]|undefined}>();

// Sample only the alpha channel of an already decoded local picture. Each
// band contributes its outermost opaque pixels; an interior hole is not a
// passage for tight wrapping. Preserve explicit wrap polygons on every edit.
function tightPictureOutline(image:HTMLImageElement|undefined|null,picture:Fields) {
  if(!image?.complete||!image.naturalWidth||!image.naturalHeight||picture.cropShape)return;
  const crop=object(picture.crop);
  const left=numeric(crop.left),top=numeric(crop.top);
  const w=100-left-numeric(crop.right),h=100-top-numeric(crop.bottom);
  if(w<=0||h<=0)return;
  const key=JSON.stringify([left,top,w,h,!!picture.flipH,!!picture.flipV]);
  const cached=outlineCache.get(image);
  if(cached?.key===key&&cached.src===image.currentSrc)return cached.points;
  const measure=()=>{
    const size=120,unit=21600/size;
    const ctx=new OffscreenCanvas(size,size).getContext('2d',{willReadFrequently:true});
    if(!ctx)return;
    if(picture.flipH){ctx.translate(size,0);ctx.scale(-1,1)}
    if(picture.flipV){ctx.translate(0,size);ctx.scale(1,-1)}
    ctx.drawImage(image,-left*size/w,-top*size/h,100*size/w,100*size/h);
    const pixels=ctx.getImageData(0,0,size,size).data;
    const bands:{top:number;bottom:number;left:number;right:number}[]=[];
    for(let y=0;y<size;y+=3){
      let min=size,max=-1;
      for(let row=y;row<y+3;row++)for(let x=0;x<size;x++){
        if(itemAt(pixels, (row*size+x)*4+3)<16)continue;
        min=Math.min(min,x);max=Math.max(max,x);
      }
      if(max<min)continue;
      const prev=bands.at(-1);
      if(prev&&prev.left===min&&prev.right===max+1)prev.bottom=y+3;
      else bands.push({top:y,bottom:y+3,left:min,right:max+1});
    }
    if(!bands.length||bands.length===1&&itemAt(bands, 0).top===0&&itemAt(bands, 0).bottom===size&&itemAt(bands, 0).left===0&&itemAt(bands, 0).right===size)return;
    const edge=(side:'left'|'right')=>bands.flatMap(b=>
      [{x:b[side]*unit,y:b.top*unit},{x:b[side]*unit,y:b.bottom*unit}]);
    const points=edge('left').concat(edge('right').reverse());
    return [...points,itemAt(points, 0)];
  };
  let points: { x: number; y: number }[] | undefined;
  try{points=measure()}catch{ /* Unavailable alpha: keep rectangular wrapping. */ }
  outlineCache.set(image,{src:image.currentSrc,key,points});
  return points;
}

export function wordPictureWrapActions(view: WordWorkbench, picture: Fields, radio: boolean) {
  const tools = view.tools;
  const anchor = object(picture.anchor);
  const drawingId = stringValue(picture.drawingId);
  const authored = isList(object(anchor.polygon).points) || !!view.canRestoreWordOutline?.(drawingId);
  const sample=()=>authored?undefined:tightPictureOutline(view.wordPictureImage?.(drawingId),picture);
  const outline = authored || !!sample();
  const modes = [
    ['inline', ['嵌入型', 'In line with text'], { placement: 'inline' }],
    ['square', ['四周型', 'Square'], { wrap: 'square' }],
    ['tight', outline ? ['紧密型', 'Tight'] as const : ['紧密型（矩形轮廓）', 'Tight (rectangular outline)'] as const, { wrap: 'tight' }],
    ['through', authored ? ['穿越型', 'Through'] as const : ['穿越型（矩形轮廓）', 'Through (rectangular outline)'] as const, { wrap: 'through' }],
    ['top-bottom', ['上下型', 'Top and bottom'], { wrap: 'top-bottom' }],
    ['behind', ['衬于文字下方', 'Behind text'], { wrap: 'none', behindText: true }],
    ['front', ['浮于文字上方', 'In front of text'], { wrap: 'none', behindText: false }],
  ] as const;
  const active = picture.placement !== 'floating' ? 'inline'
    : anchor.wrap === 'none' ? anchor.behindText === true ? 'behind' : 'front' : anchor.wrap;
  const icons = { inline: 'align-left', square: 'square', tight: 'text-wrap', through: 'layers',
    'top-bottom': 'arrow-up-down', behind: 'image', front: 'bring-to-front' };
  return modes.map(([id, label, value]) => ({
    label: tools.label(label), icon: !radio && active === id ? 'check' : icons[id], ...(radio ? { checked: active === id } : {}),
    ...(radio && view.previewWordWrap ? { preview: (show: boolean) =>
      view.previewWordWrap?.(drawingId, show ? 'wrap' in value ? value.wrap : 'none' : undefined) } : {}),
    run: () => tools.app.act(() => tools.dispatch({ kind: 'word.setImageProperties', drawingId:stringValue(picture.drawingId),
      ...(id === 'inline' ? {} : { behindText: false }), ...value,
      ...(id==='tight' && !authored ? optionalField('wrapPolygon',sample()) : {}) })),
  }));
}

function pictureTransform(picture: Fields): string {
  const flips = picture.flipH || picture.flipV ? ' scale(' + (picture.flipH ? -1 : 1) + ',' + (picture.flipV ? -1 : 1) + ')' : '';
  return 'rotate(' + numeric(picture.rotation) + 'deg)' + flips;
}

const cropHandles = [
  ['left', 'top', ['左上裁剪', 'Crop top left']], [null, 'top', ['向下裁剪', 'Crop top']],
  ['right', 'top', ['右上裁剪', 'Crop top right']], ['right', null, ['向左裁剪', 'Crop right']],
  ['right', 'bottom', ['右下裁剪', 'Crop bottom']], [null, 'bottom', ['向上裁剪', 'Crop bottom']],
  ['left', 'bottom', ['左下裁剪', 'Crop bottom left']], ['left', null, ['向右裁剪', 'Crop left']],
] as const;

export function wordPictureCrop(frame: HTMLElement, picture: Fields, local: (caption: readonly [string, string]) => string, ratio?:number) {
  const original = frame.querySelector<HTMLImageElement>('.word-picture-surface > img');
  if (!original) return;
  const authored = object(picture.crop);
  const initial: PictureCrop = { left: numeric(authored.left), top: numeric(authored.top),
    right: numeric(authored.right), bottom: numeric(authored.bottom) };
  const width = numeric(picture.width) || 144;
  const height = numeric(picture.height) || 96;
  const visible = (crop: PictureCrop) => ({ width: 100 - crop.left - crop.right, height: 100 - crop.top - crop.bottom });
  const previous = visible(initial);
  if (previous.width <= 0 || previous.height <= 0) return;

  const origin = { x: Math.min(0, initial.left), y: Math.min(0, initial.top) };
  const bounds = { width: 100 - Math.min(0, initial.right) - origin.x, height: 100 - Math.min(0, initial.bottom) - origin.y };
  const stage = element('span', 'word-picture-crop-stage');
  // Match the saved frame exactly. A second crop exposes the full source at
  // the document scale, rotating around the visible frame's original center.
  const stageSize = { x: bounds.width / previous.width, y: bounds.height / previous.height };
  const offsetX = (initial.left - origin.x) / previous.width;
  const offsetY = (initial.top - origin.y) / previous.height;
  Object.assign(stage.style, {
    left: -100 * offsetX + '%', top: -100 * offsetY + '%',
    transformOrigin: 100 * (.5 + offsetX) / stageSize.x + '% ' + 100 * (.5 + offsetY) / stageSize.y + '%',
    width: 100 * stageSize.x + '%', height: 100 * stageSize.y + '%', transform: pictureTransform(picture),
  });
  const source = cloneWordElement(original, HTMLImageElement);
  source.alt = '';
  Object.assign(source.style, { width: 10000 / bounds.width + '%', height: 10000 / bounds.height + '%',
    left: -100 * origin.x / bounds.width + '%', top: -100 * origin.y / bounds.height + '%' });
  const box = element('span', 'word-picture-crop-box');
  stage.append(source, box);
  frame.append(stage);
  frame.dataset.wordCropping = '';
  const plane = frame.closest<HTMLElement>('[data-word-float-plane="behind"]');
  if (plane) plane.dataset.wordCropping = '';
  let crop = { ...initial };
  const sizes = element('div','word-crop-dimensions');
  const mode = element('select');
  mode.setAttribute('aria-label',local(['裁剪度量','Crop measurements']));
  mode.append(new Option(local(['裁剪位置','Crop position']),'box'),new Option(local(['图片位置','Picture position']),'source'));
  sizes.append(mode);
  const sourceWidth = width * 100 / previous.width, sourceHeight = height * 100 / previous.height;
  const clamp = (value: number, min: number, max: number) => Math.min(max, Math.max(min, value));
  // Preserve authored crops smaller than one percent. Numeric edits and drags
  // obey the same visible-area floor, including for negative source margins.
  const minimum = { width: Math.min(1, previous.width), height: Math.min(1, previous.height) };
  // A ratio is a physical width/height, whereas crop edges are percentages
  // of the original source. Fix the opposite edge and center the linked axis.
  const fit=(base:PictureCrop,x?:'right'|'left'|null,y?:'top'|'bottom'|null)=>{
    if (!ratio) return;
    const k=ratio*sourceHeight/sourceWidth, previous=visible(base), current=visible(crop);
    const span=(side:'left'|'right'|'top'|'bottom')=>100-base[side]-Math.min(0,initial[side==='left'?'right':side==='right'?'left':side==='top'?'bottom':'top']);
    const maxW=x ? span(x==='left'?'right':'left') : bounds.width;
    const maxH=y ? span(y==='top'?'bottom':'top') : bounds.height;
    const fromWidth=x && (!y || Math.abs(current.width-previous.width)>Math.abs(current.height-previous.height)*k);
    const max=Math.min(maxH,maxW/k), min=Math.min(max,Math.max(minimum.height,minimum.width/k));
    const h=clamp(x||y ? fromWidth?current.width/k:current.height : Math.min(current.height,current.width/k),min,max);
    const w=k*h;
    const left=x==='left'?100-base.right-w:x==='right'?base.left:clamp(base.left+(previous.width-w)/2,origin.x,origin.x+bounds.width-w);
    const top=y==='top'?100-base.bottom-h:y==='bottom'?base.top:clamp(base.top+(previous.height-h)/2,origin.y,origin.y+bounds.height-h);
    crop={left,top,right:100-left-w,bottom:100-top-h};
  };
  fit(initial);
  const boxLabels=[['裁剪宽度','Crop width'],['裁剪高度','Crop height'],['左偏移','Left offset'],['上偏移','Top offset']] as const;
  const imageLabels=[['原图宽度','Source width'],['原图高度','Source height'],['原图水平偏移','Source X offset'],['原图垂直偏移','Source Y offset']] as const;
  const values = (['width','height','left','top'] as const).map((property,index)=>{
    const label = element('label');
    const field = element('input');
    field.type = 'number';
    field.step = '.01';
    label.append(element('span','',local(itemAt(([['宽','W'],['高','H'],['水平','X'],['垂直','Y']] as const), index))),field,element('small','','cm'));
    sizes.append(label);
    field.onkeydown = event=>{
      if (event.key === 'Enter' || event.key === 'Escape') {
        event.preventDefault(); event.stopPropagation();
        if (event.key === 'Escape') paint();
        field.blur();
        frame.focus({preventScroll:true});
      }
    };
    field.onchange = ()=>{
      if (field.readOnly || field.disabled) { paint(); return }
      const horizontal = property === 'width' || property === 'left';
      const delta = field.valueAsNumber * 72 / 2.54 * 100 / (horizontal ? sourceWidth : sourceHeight);
      const side = horizontal ? 'left' : 'top', opposite = horizontal ? 'right' : 'bottom';
      if (Number.isFinite(delta)) {
        if (index < 2 && mode.value === 'box') {
          const base={...crop};
          const minimumExtent = horizontal ? minimum.width : minimum.height;
          crop[opposite] = clamp(100 - crop[side] - delta, Math.min(initial[opposite],0), Math.min(100, 100 - minimumExtent - crop[side]));
          fit(base,horizontal?'right':null,horizontal?null:'bottom');
        }
        if (index >= 2) {
          const limit = crop[side]+crop[opposite];
          const position = clamp(mode.value === 'box' ? delta : -delta,Math.min(0,initial[side]),limit - Math.min(0,initial[opposite]));
          crop[side] = position;
          crop[opposite] = limit - position;
        }
      }
      paint();
    };
    return field;
  });
  mode.onchange = () => paint();
  const paint = () => {
    const extent = visible(crop);
    const isBox = mode.value === 'box', sign = isBox ? 1 : -1;
    const fields = [isBox ? sourceWidth * extent.width / 100 : sourceWidth,isBox ? sourceHeight * extent.height / 100 : sourceHeight,
      sign * sourceWidth * crop.left / 100, sign * sourceHeight * crop.top / 100];
    values.forEach((field,i)=>{
      field.readOnly = !isBox && i < 2;
      const axis = i % 2 === 0 ? 'width' : 'height';
      const near = axis === 'width' ? 'left' : 'top';
      const far = axis === 'width' ? 'right' : 'bottom';
      const points = (axis === 'width' ? sourceWidth : sourceHeight) / 100;
      const lower = Math.min(0, initial[near]);
      const upper = crop[near] + crop[far] - Math.min(0, initial[far]);
      const low = i < 2 ? minimum[axis] : isBox ? lower : -upper;
      const high = i < 2 ? 100 - crop[near] - Math.min(0, initial[far]) : isBox ? upper : -lower;
      field.min = String(i < 2 && !isBox ? cm(itemAt(fields, i)) : cm(low * points));
      field.max = String(i < 2 && !isBox ? cm(itemAt(fields, i)) : cm(high * points));
      field.disabled = i >= 2 && high - low < .0005;
      const name=local(isBox?itemAt(boxLabels,i):itemAt(imageLabels,i));
      field.setAttribute('aria-label',name);
      field.title=field.readOnly ? name+local(['（只读）',' (read only)']) : name;
      field.value = String(cm(itemAt(fields, i)));
    });
    Object.assign(box.style, { left: 100 * (crop.left - origin.x) / bounds.width + '%', top: 100 * (crop.top - origin.y) / bounds.height + '%',
      width: 100 * extent.width / bounds.width + '%', height: 100 * extent.height / bounds.height + '%' });
  };
  paint();
  const angle = numeric(picture.rotation) * Math.PI / 180;
  const cosine = Math.cos(angle), sine = Math.sin(angle);
  function adjust(horizontal: 'left' | 'right' | null, vertical: 'top' | 'bottom' | null,
    base: PictureCrop, dx: number, dy: number, frameWidth: number, frameHeight: number): void {
    const x = (cosine * dx + sine * dy) / (frameWidth * stageSize.x) * bounds.width * (picture.flipH ? -1 : 1);
    const y = (-sine * dx + cosine * dy) / (frameHeight * stageSize.y) * bounds.height * (picture.flipV ? -1 : 1);
    if (!horizontal && !vertical) {
      const shiftX = clamp(-x, origin.x - base.left, base.right - Math.min(0, initial.right));
      const shiftY = clamp(-y, origin.y - base.top, base.bottom - Math.min(0, initial.bottom));
      crop = { left: base.left + shiftX, right: base.right - shiftX, top: base.top + shiftY, bottom: base.bottom - shiftY };
    }
    if (horizontal || vertical) crop={...base};
    if (horizontal) {
      const opposite = horizontal === 'left' ? 'right' : 'left';
      crop[horizontal] = clamp(base[horizontal] + (horizontal === 'left' ? x : -x), Math.min(0, initial[horizontal]),
        Math.min(100, 100 - base[opposite] - minimum.width));
    }
    if (vertical) {
      const opposite = vertical === 'top' ? 'bottom' : 'top';
      crop[vertical] = clamp(base[vertical] + (vertical === 'top' ? y : -y), Math.min(0, initial[vertical]),
        Math.min(100, 100 - base[opposite] - minimum.height));
    }
    if (horizontal || vertical) fit(base,horizontal,vertical);
    paint();
  }
  const lifetime = new AbortController();
  let abortDrag: (() => void) | undefined;
  // The numeric controls live outside the paper. During pointer capture,
  // Escape rolls back just this drag even if keyboard focus moved to a toolbar.
  window.addEventListener('keydown', event => {
    if (!abortDrag || event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    abortDrag();
  }, {capture:true,signal:lifetime.signal});
  function bindCropDrag(handle: HTMLElement, horizontal: 'left' | 'right' | null, vertical: 'top' | 'bottom' | null): void {
    let drag: { id: number; x: number; y: number; crop: PictureCrop } | undefined;
    let frameRequest = 0;
    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      abortDrag?.();
      frame.focus({preventScroll:true});
      abortDrag = cancel;
      drag = { id: event.pointerId, x: event.clientX, y: event.clientY, crop: { ...crop } };
      handle.setPointerCapture(event.pointerId);
    });
    const move = (event: PointerEvent) => {
      if (drag?.id !== event.pointerId) return;
      const geometry = frame.getBoundingClientRect();
      if (geometry.width > 0 && geometry.height > 0) adjust(horizontal, vertical, drag.crop,
        event.clientX - drag.x, event.clientY - drag.y, geometry.width, geometry.height);
    };
    function cancelFrame(): void {
      cancelAnimationFrame(frameRequest);
      frameRequest = 0;
    }
    handle.addEventListener('pointermove', event => {
      if (drag?.id !== event.pointerId) return;
      cancelFrame();
      frameRequest = requestAnimationFrame(() => { frameRequest = 0; move(event) });
    });
    handle.addEventListener('pointerup', event => {
      if (drag?.id !== event.pointerId) return;
      cancelFrame();
      event.stopPropagation();
      move(event);
      drag = undefined;
      abortDrag = undefined;
    });
    const cancel = () => {
      if (!drag) return;
      cancelFrame();
      const { id } = drag;
      abortDrag = undefined;
      crop = drag.crop;
      drag = undefined;
      if (handle.hasPointerCapture(id)) handle.releasePointerCapture(id);
      paint();
    };
    handle.addEventListener('pointercancel', cancel);
    handle.addEventListener('lostpointercapture', cancel);
    window.addEventListener('blur', cancel, { signal: lifetime.signal });
    lifetime.signal.addEventListener('abort', cancel, { once: true });
    handle.addEventListener('keydown', event => {
      const dx = event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0;
      const dy = event.key === 'ArrowDown' ? 1 : event.key === 'ArrowUp' ? -1 : 0;
      if (!dx && !dy) return;
      event.preventDefault();
      event.stopPropagation();
      const geometry = frame.getBoundingClientRect();
      const step = event.shiftKey ? 10 : 2;
      if (geometry.width > 0 && geometry.height > 0) adjust(horizontal, vertical, { ...crop }, dx * step, dy * step, geometry.width, geometry.height);
    });
  }
  const pan = element('button', 'word-picture-crop-pan');
  pan.type = 'button';
  pan.setAttribute('aria-label', local(['移动裁剪范围', 'Pan crop']));
  box.append(pan);
  bindCropDrag(pan, null, null);
  for (const [horizontal, vertical, caption] of cropHandles) {
    const handle = element('button', 'word-picture-crop-handle');
    handle.type = 'button';
    handle.dataset.wordCropHandle = [vertical, horizontal].filter(Boolean).join('-');
    handle.setAttribute('aria-label', local(caption));
    box.append(handle);
    bindCropDrag(handle, horizontal, vertical);
  }
  return {
    sizes, ratio,
    cancelDrag() {
      if (!abortDrag) return false;
      abortDrag();
      return true;
    },
    close() {
      lifetime.abort();
      stage.remove();
      delete frame.dataset.wordCropping;
      if (plane) delete plane.dataset.wordCropping;
    },
    change() {
      const round = (value:number) => Math.round(value * 1000) / 1000;
      const cropValues: PictureCrop = {left:round(crop.left), top:round(crop.top), right:round(crop.right), bottom:round(crop.bottom)};
      if ((['left','top','right','bottom'] as const).every(side => Math.abs(initial[side] - cropValues[side]) < .001)) return;
      const extent = visible(cropValues);
      const nextWidth = width * extent.width / previous.width;
      const nextHeight = height * extent.height / previous.height;
      const scale = Math.min(1, 10_000 / Math.max(nextWidth, nextHeight));
      return { crop: cropValues, width: nextWidth * scale, height: nextHeight * scale };
    },
  };
}

type DrawingDisplacement = { x:number; y:number; centered:boolean; flipH?:boolean; flipV?:boolean };
export type WordDrawingControls = {
  label: string;
  resize?: (width: number, height: number, displacement?: DrawingDisplacement) => Promise<void>;
  floating?: boolean;
  rotatedFrame?: boolean;
  rotationLabel: string;
  rotate?: (rotation: number) => Promise<void>;
  signal?: AbortSignal;
  failed: (error: unknown) => void;
  ratio?:()=>boolean | undefined;
  quick?: {local:(caption:readonly [string,string])=>string; crop:()=>void; rotate:()=>void; recognize?:()=>void; more:(anchor:HTMLElement)=>void};
  layout?: { label: string; open: (anchor: HTMLElement) => void };
  anchor?: { label: string; locked: boolean; at: (x: number, y: number) => HTMLElement | undefined; move: (paragraph: HTMLElement) => Promise<void> };
};

export function renderWordPicture(picture: Fields, image: HTMLImageElement, edit?: WordDrawingControls): HTMLElement {
  const frame = element('span', 'word-picture');
  const surface = element('span', 'word-picture-surface');
  const width = numeric(picture.width) || 144;
  const height = numeric(picture.height) || 96;
  const baseline = numeric(picture.baseline);
  Object.assign(frame.style, { position: 'relative', display: 'inline-block', verticalAlign: baseline ? baseline + 'pt' : 'baseline',
    width: width + 'pt', height: height + 'pt' });
  Object.assign(surface.style, { position: 'absolute', inset: '0', overflow: 'hidden', transform: pictureTransform(picture) });
  const crop = object(picture.crop);
  const left = numeric(crop.left);
  const top = numeric(crop.top);
  const horizontal = 100 - left - numeric(crop.right);
  const vertical = 100 - top - numeric(crop.bottom);
  Object.assign(image.style, { position: 'absolute', maxWidth: 'none', maxHeight: 'none', margin: '0', objectFit: 'fill',
    width: horizontal > 0 ? 10_000 / horizontal + '%' : '100%',
    height: vertical > 0 ? 10_000 / vertical + '%' : '100%',
    left: horizontal > 0 ? -100 * left / horizontal + '%' : '0',
    top: vertical > 0 ? -100 * top / vertical + '%' : '0',
  });
  image.alt = stringValue(picture.alt);
  image.draggable = false;
  surface.append(image);
  if(picture.cropShape)pictureMask(surface,picture,width,height);
  if (picture.pictureStyle) paintPictureStyle(surface,object(picture.pictureStyle));
  if (object(picture.pictureStyle).camera) frame.style.transform=pictureCamera(picture);
  frame.toggleAttribute('data-word-rotated',numeric(picture.rotation)%180!==0);
  frame.append(surface);
  if (edit) {
    frame.contentEditable = 'false';
    frame.tabIndex = 0;
    frame.setAttribute('role', 'group');
    frame.setAttribute('aria-label', image.alt || stringValue(picture.name) || edit.label);
    frame.addEventListener('click', event => event.preventDefault());
    mountWordDrawingControls(frame, surface, picture, width, height, edit);
  }
  return frame;
}

export function mountWordDrawingControls(frame: HTMLElement, surface: HTMLElement, drawing: Fields,
  width: number, height: number, edit: WordDrawingControls): void {
  const size = (w: number, h: number) => {
    frame.style.width = w + 'pt';
    frame.style.height = h + 'pt';
  };
  const controls = element('span', 'word-picture-handles');
  const rotation = numeric(drawing.rotation);
  const angle = rotation * Math.PI / 180;
  const cosine = Math.cos(angle), sine = Math.sin(angle);
  const flipX = edit.rotatedFrame && drawing.flipH ? -1 : 1;
  const flipY = edit.rotatedFrame && drawing.flipV ? -1 : 1;
  if (!edit.rotatedFrame) controls.style.transform = 'rotate(' + rotation + 'deg)';
  controls.contentEditable = 'false';
  frame.append(controls);
  if (edit.layout) {
    const { label, open } = edit.layout;
    const layout = element('button', 'word-picture-layout-handle');
    layout.type = 'button';
    layout.setAttribute('aria-label', label);
    layout.setAttribute('aria-haspopup', 'menu');
    layout.append(icon('text-wrap'));
    layout.addEventListener('pointerdown', event => { event.preventDefault(); event.stopPropagation() });
    layout.addEventListener('click', event => { event.stopPropagation(); open(layout) });
    layout.title = label;
    frame.append(layout);
    if (edit.quick) {
      const {local,crop,rotate,recognize,more} = edit.quick;
      const collapse=element('button','word-picture-fold');
      const extra=element('button','word-picture-more');
      for(const control of [collapse,extra]){
        control.type='button';
        control.onpointerdown=event=>{event.preventDefault();event.stopPropagation()};
      }
      const folded=(hide:boolean)=>{
        frame.toggleAttribute('data-word-tools-hidden',hide);
        collapse.title=local(hide?['展开图片工具','Show picture tools']:['收起图片工具','Hide picture tools']);
        collapse.setAttribute('aria-label',collapse.title);
        collapse.setAttribute('aria-expanded',String(!hide));
        collapse.replaceChildren(icon(hide?'plus':'minus'));
      };
      folded(false);
      collapse.onclick=event=>{
        event.stopPropagation();
        folded(!frame.hasAttribute('data-word-tools-hidden'));
        frame.focus({preventScroll:true});
      };
      extra.title=local(['更多图片工具','More picture tools']);
      extra.setAttribute('aria-label',extra.title);
      extra.setAttribute('aria-haspopup','menu');
      extra.append(icon('ellipsis'));
      extra.onclick=event=>{event.stopPropagation();more(extra)};
      frame.prepend(collapse);
      frame.append(extra);
      const preview = () => {
        const editor=frame.closest('.document-body');
        const drawingId=frame.dataset.wordPicture;
        const dialog = element('dialog','word-picture-preview');
        dialog.setAttribute('aria-label',local(['图片预览','Picture preview']));
        const content = cloneWordElement(surface, HTMLElement, true);
        content.style.position = 'relative';
        content.style.width = 'min(75vw, ' + 65 * width / height + 'vh)';
        content.style.aspectRatio = width + '/' + height;
        const close = element('button');
        close.type = 'button';
        close.setAttribute('aria-label',local(['关闭预览','Close preview']));
        close.append(icon('x'));
        close.onclick = () => dialog.close();
        const viewport=element('div','word-picture-preview-viewport');
        const toolbar=element('div','word-picture-preview-tools');
        const scale=element('output');
        const adjust=(name:string,iconName:string,change:number)=>{
          const control=element('button');
          control.type='button';
          control.setAttribute('aria-label',name);
          control.append(icon(iconName));
          control.onclick=()=>zoom(change);
          return control;
        };
        let percent=100;
        const smaller=adjust(local(['缩小预览','Zoom out']),'minus',-25);
        const larger=adjust(local(['放大预览','Zoom in']),'plus',25);
        function zoom(delta:number) {
          percent=Math.min(400,Math.max(25,percent+delta));
          scale.textContent=percent+'%';
          content.style.width=percent+'%';
          smaller.disabled=percent===25;
          larger.disabled=percent===400;
        }
        viewport.style.width=content.style.width;
        viewport.style.aspectRatio=content.style.aspectRatio;
        viewport.append(content);
        toolbar.append(smaller,scale,larger);
        zoom(0);
        dialog.append(close,toolbar,viewport);
        document.body.append(dialog);
        // Restore the selected object before the Escape key reaches the
        // document. Some platforms also restore the previous element on close.
        const restore=()=>{
          const selected=drawingId ? editor?.querySelector<HTMLElement>('[data-word-picture="'+CSS.escape(drawingId)+'"][data-selected]') : frame;
          if(selected?.isConnected)selected.focus({preventScroll:true});
        };
        dialog.addEventListener('cancel',event=>{
          event.preventDefault();
          event.stopPropagation();
          dialog.close();
          restore();
        });
        dialog.addEventListener('close',()=>{restore();dialog.remove()},{once:true});
        dialog.showModal();
      };
      const shortcuts=[
        ['crop',local(['裁剪图片','Crop picture']),crop],
        ['eye',local(['图片预览','Picture preview']),preview],
        ['rotate-cw',local(['向右旋转 90°','Rotate right 90°']),rotate],
        ...(recognize?[['scan-line',local(['图片转文字','Image to text']),recognize]] as const:[]),
      ] as const;
      extra.style.insetBlockStart='calc('+(12+shortcuts.length*26)+'px / var(--word-page-zoom,1))';
      for (const [i,[glyph,title,run]] of shortcuts.entries()) {
        const button = element('button','word-picture-layout-handle');
        button.type = 'button';
        button.title = title;
        if (run === preview) button.dataset.wordImagePreview = '';
        button.style.insetBlockStart = 'calc('+(12+i*26)+'px / var(--word-page-zoom,1))';
        button.setAttribute('aria-label',title);
        button.append(icon(glyph));
        button.onpointerdown = event=>{event.preventDefault();event.stopPropagation()};
        button.onclick = event=>{event.stopPropagation();run()};
        frame.append(button);
      }
    }
  }
  function dragHandle(handle: HTMLButtonElement, preview: (event: PointerEvent, start: PointerEvent, bounds: DOMRect) => void,
    commit: () => Promise<void>, reset: () => void): void {
    handle.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      start.stopPropagation();
      const gesture = new AbortController();
      const signal = gesture.signal;
      const bounds = frame.getBoundingClientRect();
      let moved = false;
      let frameRequest = 0;
      let latest: PointerEvent | undefined;
      const stop = () => {
        cancelAnimationFrame(frameRequest);
        gesture.abort();
        if (handle.hasPointerCapture(start.pointerId)) handle.releasePointerCapture(start.pointerId);
      };
      const abort = () => { stop(); if (moved) reset() };
      edit?.signal?.addEventListener('abort', abort, { once: true, signal });
      window.addEventListener('pointermove', event => {
        if (event.pointerId !== start.pointerId) return;
        if (!moved) {
          if (Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
          moved = true;
          handle.setPointerCapture(start.pointerId);
        }
        event.preventDefault();
        event.stopPropagation();
        latest = event;
        if (!frameRequest) frameRequest = requestAnimationFrame(() => {
          frameRequest = 0;
          if (latest) preview(latest, start, bounds);
        });
      }, { signal, capture: true });
      window.addEventListener('pointerup', event => {
        if (event.pointerId !== start.pointerId) return;
        event.stopPropagation();
        if (moved) preview(event, start, bounds);
        stop();
        if (moved) void commit().catch((error: unknown) => { reset(); edit?.failed(error) });
      }, { signal, capture: true });
      for (const type of ['pointercancel', 'lostpointercapture'] as const) handle.addEventListener(type, abort, { signal });
      window.addEventListener('blur', abort, { signal });
      window.addEventListener('keydown', event => {
        if (event.key !== 'Escape' || event.isComposing) return;
        event.preventDefault();
        event.stopPropagation();
        abort();
      }, { signal, capture: true });
    });
  }
  const gripDirections = [[1, 1], [1, 0], [1, -1], [0, -1], [-1, -1], [-1, 0], [-1, 1], [0, 1]] as const;
  const resizeGrips: { grip: HTMLButtonElement; x: number; y: number }[] = [];
  const paintResizeCursors = (degrees: number) => {
    for (const { grip, x, y } of resizeGrips) {
      const direction = Math.round((Math.atan2(y * flipY, x * flipX) + degrees * Math.PI / 180) / (Math.PI / 4));
      grip.style.cursor = itemAt(['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'], (direction % 4 + 4) % 4);
    }
  };
  // Drawing shapes retain their own grip limits. Picture dimensions use the
  // same centimetre range as the ribbon, without snapping an untouched axis.
  const line = edit.rotatedFrame && edit.floating && isDrawingLinePreset(drawing.geometry);
  const inverted = drawing.geometry==='lineInv';
  const min = line ? .1 : edit.quick ? .01 * 72 / 2.54 : 4;
  const max = edit.quick ? 352 * 72 / 2.54 : 1000;
  const dimension = (value: number) => Math.max(min, Math.min(max, value));
  const ratioStep = (factor: number) => Math.max(Math.min(1,min / Math.min(width,height)),
    Math.min(Math.max(1,max / Math.max(width,height)),factor));
  const resize = edit.resize;
  if (resize) for (const [x, y] of gripDirections) {
    if(line && x*y!==(inverted?-1:1))continue;
    const grip = element('button', 'word-picture-resize');
    grip.type = 'button';
    grip.style.left = 50 * (1 + x) + '%';
    grip.style.top = 50 * (1 + y) + '%';
    grip.dataset.wordResize = x + ',' + y;
    if(line)grip.dataset.wordLineEnd=x<0?'start':'end';
    resizeGrips.push({ grip, x, y });
    const location = (y < 0 ? '↑' : y > 0 ? '↓' : '') + (x < 0 ? '←' : x > 0 ? '→' : '');
    grip.setAttribute('aria-label', x === 1 && y === 1 ? edit.label : edit.label + ' ' + location);
    controls.append(grip);
    let nextWidth = width, nextHeight = height;
    let displacement: DrawingDisplacement | undefined;
    const originalTransform=frame.style.transform;
    dragHandle(grip, (event, start, bounds) => {
      const page = frame.closest<HTMLElement>('.office-page');
      const scale = page?.offsetWidth ? page.getBoundingClientRect().width / page.offsetWidth : bounds.width / (width * 4 / 3);
      const dx = (event.clientX - start.clientX) / scale * .75;
      const dy = (event.clientY - start.clientY) / scale * .75;
      if(line) {
        // In the unrotated local frame the opposite endpoint stays fixed.
        const moving={x:x*flipX>0?width:0,y:y*flipY>0?height:0};
        const fixed={x:width-moving.x,y:height-moving.y};
        const to={x:moving.x+cosine*dx+sine*dy,y:moving.y-sine*dx+cosine*dy};
        const at=event.shiftKey ? snapDrawingLineEndpoint(fixed,to) : to;
        const units=(p:{x:number;y:number})=>({x:p.x*10,y:p.y*10});
        const draft=x<0 ? fitDrawingLine(units(at),units(fixed),inverted) : fitDrawingLine(units(fixed),units(at),inverted);
        nextWidth=draft.bounds.width/10;nextHeight=draft.bounds.height/10;
        const cx=(at.x-moving.x)/2,cy=(at.y-moving.y)/2;
        displacement={x:cosine*cx-sine*cy-(nextWidth-width)/2,y:sine*cx+cosine*cy-(nextHeight-height)/2,
          centered:false,flipH:draft.flipHorizontal,flipV:draft.flipVertical};
        frame.style.transform='rotate('+rotation+'deg) scale('+(draft.flipHorizontal?-1:1)+','+(draft.flipVertical?-1:1)+')';
        frame.style.translate=displacement.x+'pt '+displacement.y+'pt';
        size(nextWidth,nextHeight);
        return;
      }
      const centered = edit.floating === true && (event.ctrlKey || event.metaKey);
      const factor = centered ? 2 : 1;
      const dw = x * flipX * (cosine * dx + sine * dy) * factor;
      const dh = y * flipY * (-sine * dx + cosine * dy) * factor;
      if ((edit.ratio?.() ?? (x && y && !event.altKey)) || event.shiftKey) {
        const ratio = 1 + (!y ? dw/width : !x ? dh/height : (dw * width + dh * height) / (width ** 2 + height ** 2));
        const bounded = ratioStep(ratio);
        nextWidth = width * bounded;
        nextHeight = height * bounded;
      } else {
        nextWidth = x ? dimension(width + dw) : width;
        nextHeight = y ? dimension(height + dh) : height;
      }
      size(nextWidth, nextHeight);
      if (edit.floating) {
        const halfWidth = (nextWidth - width) / 2, halfHeight = (nextHeight - height) / 2;
        const centerX = centered ? 0 : cosine * x * flipX * halfWidth - sine * y * flipY * halfHeight;
        const centerY = centered ? 0 : sine * x * flipX * halfWidth + cosine * y * flipY * halfHeight;
        displacement = { x: centerX - halfWidth, y: centerY - halfHeight, centered };
        frame.style.translate = displacement.x + 'pt ' + displacement.y + 'pt';
      }
    }, () => Math.abs(width - nextWidth) + Math.abs(height - nextHeight) >= .1
      || line && displacement && (displacement.flipH!==!!drawing.flipH || displacement.flipV!==!!drawing.flipV)
      ? resize(nextWidth, nextHeight, displacement) : Promise.resolve(), () => {
      if(line)frame.style.transform=originalTransform;
      frame.style.removeProperty('translate');
      size(width, height);
    });
    grip.addEventListener('keydown', event => {
      const direction = event.key === 'ArrowRight' || event.key === 'ArrowDown' ? 1
        : event.key === 'ArrowLeft' || event.key === 'ArrowUp' ? -1 : 0;
      if (!direction) return;
      event.preventDefault();
      event.stopPropagation();
      const step = direction * (event.shiftKey ? 12 : 2);
      if (edit.ratio?.()) {
        const factor = ratioStep(1+step/(x?width:height));
        void resize(width * factor,height * factor).catch(edit.failed);
      } else void resize(x ? dimension(width + step) : width, y ? dimension(height + step) : height).catch(edit.failed);
    });
  }
  paintResizeCursors(rotation);
  const rotate = edit.rotate;
  if (rotate) {
    const rotationGrip = element('button', 'word-picture-rotate');
    rotationGrip.type = 'button';
    rotationGrip.setAttribute('aria-label', edit.rotationLabel);
    rotationGrip.append(icon('rotate-cw'));
    const angleValue = element('span', 'word-table-resize-value word-picture-angle-value');
    angleValue.hidden = true;
    angleValue.setAttribute('aria-hidden', 'true');
    controls.append(rotationGrip, angleValue);
    let nextAngle = rotation;
    const paintAngle = (angle: number) => {
      surface.style.transform = pictureTransform({ ...drawing, rotation: angle });
      if (!edit.rotatedFrame) controls.style.transform = 'rotate(' + angle + 'deg)';
      paintResizeCursors(angle);
    };
    dragHandle(rotationGrip, (event, start, bounds) => {
      const x = bounds.left + bounds.width / 2, y = bounds.top + bounds.height / 2;
      const delta = Math.atan2(event.clientY - y, event.clientX - x) - Math.atan2(start.clientY - y, start.clientX - x);
      const updated = (rotation + delta * 180 / Math.PI + 720) % 360;
      nextAngle = event.shiftKey ? Math.round(updated / 15) * 15 % 360 : updated;
      paintAngle(nextAngle);
      angleValue.textContent = Number(nextAngle.toFixed(1)) + '°';
      angleValue.style.rotate = -nextAngle + 'deg';
      angleValue.hidden = false;
    }, async () => {
      angleValue.hidden = true;
      if (Math.abs(nextAngle - rotation) >= .01) await rotate(nextAngle);
    }, () => {
      angleValue.hidden = true;
      paintAngle(rotation);
    });
  }
  if (edit.anchor) {
    const anchor = edit.anchor;
    const handle = element('button', 'word-picture-anchor-handle');
    handle.type = 'button';
    handle.setAttribute('aria-label', anchor.label);
    handle.title = anchor.label;
    handle.disabled = anchor.locked;
    handle.append(icon(anchor.locked ? 'lock' : 'anchor'));
    frame.append(handle);
    let destination: HTMLElement | undefined;
    const clearTarget = () => {
      destination?.removeAttribute('data-word-anchor-target');
      destination = undefined;
    };
    if (!anchor.locked) dragHandle(handle, event => {
      clearTarget();
      destination = anchor.at(event.clientX, event.clientY);
      if (destination) destination.dataset.wordAnchorTarget = '';
    }, async () => {
      const landing = destination;
      clearTarget();
      if (landing) await anchor.move(landing);
    }, clearTarget);
  }
}

export function clipWordPaper(root:HTMLElement,life:AbortSignal,tools:WordTools,target:Fields) {
  const controller=new AbortController(),{signal}=controller;
  const cancel=()=>controller.abort();
  const box=document.createElement('div');box.className='word-clip-box';
  let selected:{paper:HTMLElement;x:number;y:number}|undefined;
  root.dataset.wordClipping='';
  life.addEventListener('abort',cancel,{once:true});
  signal.addEventListener('abort',()=>{
    delete root.dataset.wordClipping;box.remove();life.removeEventListener('abort',cancel);
  });
  window.addEventListener('keydown',e=>{
    if(e.key==='Escape'){e.stopImmediatePropagation();e.preventDefault();cancel()}
  },{capture:true,signal});
  window.addEventListener('pointerdown',e=>{
    const paper=e.target instanceof Element&&e.target.closest<HTMLElement>('.office-page[data-word-section]');
    if(!paper||!root.contains(paper)||e.button){cancel();return}
    e.stopImmediatePropagation();e.preventDefault();
    selected={paper,x:e.clientX,y:e.clientY};
    document.body.append(box);
  },{capture:true,signal});
  function move(e:PointerEvent){
    if(!selected)return;
    e.stopImmediatePropagation();e.preventDefault();
    const {paper,x,y}=selected;
    const r=paper.getBoundingClientRect(),body=root.getBoundingClientRect();
    const left=Math.max(body.left,r.left,Math.min(x,e.clientX)),top=Math.max(body.top,r.top,Math.min(y,e.clientY));
    const right=Math.min(body.right,r.right,Math.max(x,e.clientX)),bottom=Math.min(body.bottom,r.bottom,Math.max(y,e.clientY));
    Object.assign(box.style,{left:left+'px',top:top+'px',width:right-left+'px',height:bottom-top+'px'});
    return [left,top,right,bottom] as const;
  }
  window.addEventListener('pointermove',move,{capture:true,signal});
  window.addEventListener('pointercancel',cancel,{signal});
  window.addEventListener('blur',cancel,{signal});
  window.addEventListener('pointerup',e=>{
    const rect=move(e);
    if(!rect||!selected)return;
    const {paper}=selected;
    cancel();
    const width=rect[2]-rect[0],height=rect[3]-rect[1];
    if(width<4||height<4)return;
    tools.app.act(async()=>{
      paper.dataset.wordClip=JSON.stringify(rect);
      try{
        await new Promise<void>(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r())));
        if(life.aborted||!paper.isConnected)return;
        if (!window.mokrew?.wordClip) return;
      const base64=await window.mokrew.wordClip();
        const scale=Math.min(.75,380/width,480/height);
        if(!life.aborted&&paper.isConnected)await tools.dispatch({kind:'word.insertImage',...target,fileName:'Screenshot.png',
          mimeType:'image/png',base64,width:width*scale,height:height*scale});
      }finally{delete paper.dataset.wordClip}
    });
  },{capture:true,signal});
}
