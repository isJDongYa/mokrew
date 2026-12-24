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
import {paintPictureColors} from './sheet-picture-bitmap.js';
import { shapePreview } from './sheet-shape-preview.js';
import { element } from '@mokrew/workbench/ui/elements';
import { renderWordArt } from '@mokrew/document/ui/word-art';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';

type Fields = Record<string, unknown>;
type GroupCanvas = { x: number; y: number; width: number; height: number };

function applyEffects(node:HTMLElement,source:Fields) {
  const filter: string[]=[];
  for(const item of records(source.effects)){
    const size=Math.max(0,Math.min(100,numeric(item.amount))),color=stringValue(item.color)||'#31465b';
    if(item.kind==='outerShdw'){
      const angle=numeric(item.angle)*Math.PI/180;
      const blur=typeof item.blur==='number'?item.blur:size;
      const alpha=Math.round(Number(item.opacity??50000)*255/100000).toString(16).padStart(2,'0');
      filter.push('drop-shadow('+size*Math.cos(angle)+'px '+size*Math.sin(angle)+'px '+blur+'px '+color+alpha+')');
    }
    if(item.kind==='glow')filter.push('drop-shadow(0 0 '+size+'px '+color+')');
    if(item.kind==='softEdge')filter.push('blur('+Math.min(size/4,6)+'px)');
    if(item.kind==='reflection')node.style.setProperty('-webkit-box-reflect','below '+size+'px linear-gradient(transparent 30%,#0007)');
  }
  if(filter.length)node.style.filter=filter.join(' ');
  const preset=stringValue(source.rotation3d);
  if(preset)node.style.transform+=' perspective(650px) '+(preset==='isometricTopUp'?'rotateX(36deg) rotateZ(-25deg)':
    preset==='perspectiveLeft'?'rotateY(36deg)':preset==='perspectiveRight'?'rotateY(-36deg)':'rotateX(22deg) rotateY(-28deg)');
}
function applyTextPaint(node:HTMLElement,paint:Fields){
  if(!paint.kind)return;
  if(paint.kind==='none'){node.style.color='transparent';return}
  const start=stringValue(paint.color)||'#18212c',end=stringValue(paint.end)||'#dddddd';
  if(paint.kind==='image'&&stringValue(paint.src).startsWith('data:image/')){
    node.style.backgroundImage='url("'+paint.src+'")';
    node.style.backgroundSize=paint.tile?'32px 32px':'cover';
  }else if(paint.kind==='gradient')node.style.backgroundImage='linear-gradient('+(numeric(paint.angle)+90)+'deg,'+start+','+end+')';
  else if(paint.kind==='pattern'){
    const hatch=(angle:number)=>'repeating-linear-gradient('+angle+'deg,'+start+' 0 1px,transparent 1px 5px)';
    node.style.backgroundColor=end;
    node.style.backgroundImage=paint.pattern==='smGrid'?hatch(0)+','+hatch(90):paint.pattern==='diagCross'?hatch(45)+','+hatch(135):
      paint.pattern==='pct50'?'repeating-conic-gradient('+start+' 0 25%, '+end+' 25% 50%)':hatch(paint.pattern==='ltUpDiag'?45:135);
    if(paint.pattern==='pct50')node.style.backgroundSize='6px 6px';
  }else return;
  node.style.backgroundClip='text';node.style.color='transparent';
}
export function worksheetMemberImages(tree:Fields):string[]{
  const id=stringValue(tree.resourceId);
  return id && !tree.hidden?[id]:records(tree.children).flatMap(worksheetMemberImages);
}
export function worksheetGroupPicture(assets:ReadonlyMap<string,string>){
  return (id:string)=>{
    const url=assets.get(id);
    if(!url)return;
    const image=element('img');
    image.src=url;
    return image;
  };
}
function paintShapeText(visual:HTMLElement,tree:Fields) {
  visual.style.display='flex';
  visual.style.flexDirection='column';
  visual.style.justifyContent=tree.valign==='ctr'?'center':tree.valign==='b'?'end':'start';
  if (tree.vertical===true) visual.style.writingMode='vertical-rl';
  const body=object(tree.body);
  if(tree.body){
    visual.style.padding=['tIns','rIns','bIns','lIns'].map(k=>numeric(body[k])/9525+'px').join(' ');
    if(body.wrap==='none')visual.style.whiteSpace='pre';
    if(body.vert==='vert'||body.vert==='vert270')visual.style.writingMode='vertical-rl';
    if(numeric(body.numCol)>1){
      visual.style.display='block';visual.style.columnCount=String(body.numCol);
      visual.style.columnGap=numeric(body.spcCol)/9525+'px';
      if(body.rtlCol)visual.style.direction='rtl';
    }
  }
  visual.classList.add('sheet-drawing-text-box');
  for (const paragraph of records(tree.paragraphs)) {
    const row = element('div','sheet-drawing-paragraph');
    applyEffects(row,{rotation3d:tree.textRotation3d});
    row.style.paddingInlineStart=numeric(paragraph.indent)+'px';
    row.style.textAlign = paragraph.alignment === 'ctr' ? 'center' : paragraph.alignment === 'r' ? 'right' :
      paragraph.alignment==='dist'||paragraph.alignment==='just'?'justify':'left';
    if (paragraph.alignment==='dist') {
      row.style.textAlignLast='justify';
      row.style.setProperty('text-justify','inter-character');
    }
    for (const run of records(paragraph.runs)) {
      const text = element('span','',stringValue(run.text));
      if (stringValue(run.fontFamily)) text.style.fontFamily = stringValue(run.fontFamily);
      if (numeric(run.fontSize)) text.style.fontSize = numeric(run.fontSize) + 'pt';
      if (stringValue(run.color)) text.style.color = stringValue(run.color);
      if(typeof run.opacity==='number')text.style.opacity=String(run.opacity/100000);
      if (run.bold === true) text.style.fontWeight = '700';
      if (run.italic === true) text.style.fontStyle = 'italic';
      text.style.textDecorationLine=[run.underline?'underline':'',run.strike?'line-through':''].filter(Boolean).join(' ');
      if(run.outline) text.style.webkitTextStroke=numeric(run.outlineWidth)+'px '+stringValue(run.outline);
      applyTextPaint(text,object(run.paint));applyEffects(text,run);
      row.append(text);
    }
    visual.append(row);
  }
  if (!visual.firstChild) visual.textContent = stringValue(tree.text);
}

export function paintWorksheetShape(tree: Fields, canvas?: GroupCanvas, bounds?: Pick<GroupCanvas,'width'|'height'>,
  picture?:(id:string)=>HTMLElement|undefined): HTMLElement {
  const group = tree.storage === 'grpSp';
  const visual = element('div', group ? 'sheet-drawing-group' : 'sheet-drawing-shape');
  visual.dataset.nativeShape = stringValue(tree.name) || stringValue(tree.id);
  visual.dataset.preset = stringValue(tree.shape) || (tree.storage === 'cxnSp' ? 'line' : 'rect');
  const alt = stringValue(tree.alt);
  if (alt) { visual.setAttribute('role', 'img'); visual.setAttribute('aria-label', alt) }
  visual.title = stringValue(tree.title) || alt;
  const geometry = object(tree.transform);
  const rotate = numeric(geometry.rotation), scaleX = geometry.flipX === true ? -1 : 1, scaleY = geometry.flipY === true ? -1 : 1;
  if (rotate || scaleX !== 1 || scaleY !== 1) visual.style.transform = 'rotate(' + rotate + 'deg) scale(' + scaleX + ',' + scaleY + ')';
  if(tree.storage!=='pic')applyEffects(visual,tree);
  if (canvas) {
    visual.style.left = ((numeric(geometry.x) - canvas.x) / canvas.width * 100) + '%';
    visual.style.top = ((numeric(geometry.y) - canvas.y) / canvas.height * 100) + '%';
    visual.style.width = (numeric(geometry.width) / canvas.width * 100) + '%';
    visual.style.height = (numeric(geometry.height) / canvas.height * 100) + '%';
  }
  if (group) {
    const extent = { x: numeric(geometry.childX), y: numeric(geometry.childY),
      width: numeric(geometry.childWidth) || numeric(geometry.width) || 1,
      height: numeric(geometry.childHeight) || numeric(geometry.height) || 1 };
    for (const child of records(tree.children)) if(!child.hidden&&!child.emptyGeometry)visual.append(paintWorksheetShape(child,extent,undefined,picture));
  } else if(tree.storage==='pic') {
    const resource=stringValue(tree.resourceId);
    const image=resource&&picture?.(resource);
    visual.style.border='none';
    if(image){
      Object.assign(image.style,{position:'absolute',width:'100%',height:'100%',objectFit:'fill'});
      visual.append(paintWorksheetPicture({...tree,tree:{...tree,transform:{}}},image));
    }else visual.textContent=alt||stringValue(tree.name);
  } else {
    const color = stringValue(tree.fill);
    const line = stringValue(tree.stroke);
    const appearance=object(tree.appearance);
    const strokeOpacity=object(object(appearance.line).color).opacity;
    if(color)visual.style.backgroundColor=color+Math.round(Number(tree.opacity??100000)*255/100000).toString(16).padStart(2,'0');
    if (line) visual.style.borderColor = line;
    if (visual.dataset.preset === 'line' && line) visual.style.setProperty('--sheet-native-line', line);
    const width = numeric(geometry.width) || bounds?.width || 300;
    const height = numeric(geometry.height) || bounds?.height || 120;
    const decorative = renderWordArt(tree,width,height);
    if (decorative) {
      visual.dataset.wordArt = stringValue(tree.wordArtPreset);
      visual.append(decorative);
    } else if (tree.textBox === true) {
      paintShapeText(visual,tree);
    } else {
      const vector=shapePreview(visual.dataset.preset,width,height,{...tree,paths:object(tree.custom).paths,strokeOpacity,
        fill:color||'none',stroke:line||'none'});
      if (vector.querySelector('path')) {
        visual.dataset.vector='true';
        visual.style.background='transparent';
        visual.style.border='none';
        visual.style.clipPath='none';
        visual.append(vector);
      }
      if (tree.text) {
        const label=element('div','sheet-vector-text');
        paintShapeText(label,tree);visual.append(label);
      }
    }
  }
  return visual;
}

function stylePicture(visual:HTMLElement,tree:Fields) {
  const transform=object(tree.transform);
  if(tree.stroke&&tree.stroke!=='none'){
    visual.style.outline=(numeric(tree.lineWidth)||1)+'px '+(tree.dash==='dash'?'dashed':tree.dash==='dot'?'dotted':'solid')+' '+stringValue(tree.stroke);
    visual.style.outlineOffset=-(numeric(tree.lineWidth)||1)+'px';
  }
  if(transform.flipX||transform.flipY)visual.style.transform='scale('+(transform.flipX?-1:1)+','+(transform.flipY?-1:1)+')';
  applyEffects(visual,tree);
}

export function picturePreview(grid:()=>HTMLElement|undefined,drawing:Fields){
  const tree=object(drawing.tree);
  return (changes:Fields)=>{
    let reset:(()=>void)|undefined;
    return (active:boolean)=>{
      reset?.();reset=undefined;
      if(!active)return;
      const target=grid()?.querySelector<HTMLElement>('[data-drawing-id="'+CSS.escape(stringValue(drawing.id))+'"] [data-sheet-picture-style]');
      if(!target)return;
      const before=target.style.cssText;
      reset=()=>{target.style.cssText=before};
      for(const property of ['outline','outline-offset','filter','transform','-webkit-box-reflect'])target.style.removeProperty(property);
      const effects=records(tree.effects),effect=object(changes.effect);
      const next=effect.kind==='clear'?[]:effect.kind?[...effects.filter(e=>e.kind!==effect.kind),{angle:45,...effect}]:effects;
      stylePicture(target,{...tree,...changes,effects:next,rotation3d:changes.rotation3d==='none'?undefined:changes.rotation3d??tree.rotation3d});
    };
  };
}

export function paintWorksheetPicture(source: Fields, image: HTMLElement): HTMLElement {
  const alternative = stringValue(source.alt);
  const title = stringValue(source.title);
  if (alternative) image.setAttribute('alt', alternative);
  if (title) image.title = title;
  const tree=object(source.tree);
  if(tree.picture && image instanceof HTMLImageElement)paintPictureColors(image,object(tree.picture));
  const paint=(visual:HTMLElement)=>{
    visual.dataset.sheetPictureStyle='';
    stylePicture(visual,tree);
    const shape=stringValue(tree.shape);
    if(shape&&shape!=='rect'){
      const template=shapePreview(shape,100,100);
      const paths=Array.from(template.querySelectorAll('path[d]'));
      if(paths.length){
        const wrapper=element('div','sheet-drawing-crop');
        const ns='http://www.w3.org/2000/svg';
        const svg=document.createElementNS(ns,'svg');
        const clip=document.createElementNS(ns,'clipPath');
        clip.id='sheet-clip-'+crypto.randomUUID();
        clip.setAttribute('clipPathUnits','objectBoundingBox');
        for(const path of paths){
          path.setAttribute('transform','scale(.01)');
          clip.append(path);
        }
        svg.style.cssText='position:absolute;width:0;height:0';
        svg.append(clip);wrapper.append(svg,visual);
        wrapper.style.clipPath='url(#'+clip.id+')';
        wrapper.dataset.cropShape=shape;
        return wrapper;
      }
    }
    return visual;
  };
  if (!source.crop) return paint(image);
  const crop = object(source.crop);
  const width = 1 - numeric(crop.left) - numeric(crop.right);
  const height = 1 - numeric(crop.top) - numeric(crop.bottom);
  if (width <= 0 || height <= 0) return image;
  const viewport = element('div', 'sheet-drawing-crop');
  image.style.width = 100 / width + '%';
  image.style.height = 100 / height + '%';
  image.style.left = -numeric(crop.left) / width * 100 + '%';
  image.style.top = -numeric(crop.top) / height * 100 + '%';
  viewport.append(image);
  return paint(viewport);
}

export function installSheetPictureHitTest(node:HTMLElement,image:HTMLImageElement): void {
  const addHitArea = () => {
    if(!image.complete){image.addEventListener('load',addHitArea,{once:true});return}
    if (!image.naturalWidth || !image.naturalHeight || !node.contains(image)) return;
    const picture = image.parentElement;
    if(!picture)return;
    const {naturalWidth,naturalHeight} = image;
    const scale = Math.min(1,128/Math.max(naturalWidth,naturalHeight));
    const canvas = document.createElement('canvas');
    const width = canvas.width = Math.max(1,Math.round(naturalWidth*scale));
    const height = canvas.height = Math.max(1,Math.round(naturalHeight*scale));
    const context = canvas.getContext('2d');
    if (!context) return;
    let pixels:Uint8ClampedArray;
    try {
      context.drawImage(image,0,0,width,height);
      pixels = context.getImageData(0,0,width,height).data;
    } catch { return }
    const rectangles:{left:number;right:number;top:number;bottom:number}[] = [];
    let previous = new Map<string,typeof rectangles[number]>();
    for (let y=0;y<height;y++) {
      const runs = new Map<string,typeof rectangles[number]>();
      const visible = (x:number) => itemAt(pixels, (y*width+x)*4+3)>8;
      for (let x=0;x<width;) {
        if (!visible(x)) { x++; continue }
        const left = x++;
        while (x<width && visible(x)) x++;
        const key = left+':'+x;
        const prior = previous.get(key);
        const area = prior ?? {left,right:x,top:y,bottom:y+1};
        if (prior) prior.bottom = y+1;
        else rectangles.push(area);
        runs.set(key,area);
      }
      previous = runs;
    }
    const ns = 'http://www.w3.org/2000/svg';
    const hit = document.createElementNS(ns,'svg');
    hit.classList.add('worksheet-picture-hit');
    hit.setAttribute('aria-hidden','true');
    hit.setAttribute('viewBox','0 0 '+naturalWidth+' '+naturalHeight);
    if (picture!==node) {
      hit.setAttribute('preserveAspectRatio','none');
      const {left,top,width,height} = image.style;
      Object.assign(hit.style,{left,top,width,height});
    }
    const path = document.createElementNS(ns,'path');
    path.setAttribute('d',rectangles.map(({left,right,top,bottom})=>`M${left} ${top}H${right}V${bottom}H${left}Z`).join(' '));
    path.setAttribute('transform',`scale(${naturalWidth/width} ${naturalHeight/height})`);
    hit.append(path);
    picture.append(hit);
    node.dataset.pictureHit = '';
  };
  if (image.complete && image.naturalWidth) addHitArea();
  else image.addEventListener('load',addHitArea,{once:true});
}
