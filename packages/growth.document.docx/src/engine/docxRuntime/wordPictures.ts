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
import { isList } from '@mokrew/contracts/field-values';
import type { PictureCrop, PictureGeometry, WordPictureStyle } from './wordCommandInputs.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { hasDrawingShapePreset } from '@mokrew/document/drawing/shape-geometry-core';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

type PictureTarget = NonNullable<ReturnType<typeof wordPicturePart>>;
const drawingNamespaces = new Set<string>([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const pictureNamespaces = new Set<string>([OOXML_NAMESPACE.picture, OOXML_NAMESPACE.strictPicture]);
const directChild = (parent: OoxmlXmlElement | undefined, name: string, namespaces: Set<string>) => parent && childOoxmlElements(parent)
  .find(node => node.name.localName === name && namespaces.has(node.name.namespaceUri));

export function wordPicturePart(placement: OoxmlXmlElement | undefined) {
  const graphic = directChild(placement, 'graphic', drawingNamespaces);
  const data = directChild(graphic, 'graphicData', drawingNamespaces);
  const picture = directChild(data, 'pic', pictureNamespaces);
  const fill = directChild(picture, 'blipFill', pictureNamespaces);
  const blip = directChild(fill, 'blip', drawingNamespaces);
  if (placement && picture && fill && blip) return { picture, fill, blip, placement };
  return undefined;
}

const drawingChild = (parent: OoxmlXmlElement | undefined, name: string) => directChild(parent,name,drawingNamespaces);
const shape = (target: PictureTarget) => directChild(target.picture,'spPr',pictureNamespaces);
const frameNamespaces = new Set<string>([OOXML_NAMESPACE.wordprocessingDrawing,OOXML_NAMESPACE.strictWordprocessingDrawing]);
function pictureLocks(target: PictureTarget) {
  const frame=directChild(target.placement,'cNvGraphicFramePr',frameNamespaces);
  const nonvisual=directChild(target.picture,'nvPicPr',pictureNamespaces);
  const picture=directChild(nonvisual,'cNvPicPr',pictureNamespaces);
  return {frame,picture,locks:[drawingChild(frame,'graphicFrameLocks'),drawingChild(picture,'picLocks')].filter(node=>node!==undefined)};
}
export function readWordAspectLock(target: PictureTarget) {
  return pictureLocks(target).locks.some(lock=>['1','true','on'].includes(getOoxmlAttribute(lock,'','noChangeAspect') ?? ''));
}

// Both frame locks and picture locks are authored by desktop editors. Avoid a
// second, conflicting value on unlock and preserve all unrelated lock flags.
function writeAspectLock(target: PictureTarget,locked: boolean) {
  if(typeof locked!=='boolean')throw new TypeError('The picture aspect lock must be a boolean');
  const {locks,frame,picture}=pictureLocks(target);
  if(locked&&!locks.length){
    const parent=picture??frame;
    if(!parent)throw new Error('Select a picture with non-visual properties');
    const {prefix,namespaceUri}=target.blip.name;
    const lock=ooxmlElement(ooxmlName(prefix,picture?'picLocks':'graphicFrameLocks',namespaceUri));
    parent.children.unshift(lock);
    locks.push(lock);
  }
  for(const lock of locks)setOoxmlAttribute(lock,ooxmlName('','noChangeAspect',''),locked?'1':undefined);
}

// Read only the direct picture shape. A grouped picture or an extension can
// contain unrelated nested transforms and geometries.
export function wordPictureMask(target: PictureTarget) {
  const preset=drawingChild(shape(target),'prstGeom');
  const name=preset && getOoxmlAttribute(preset,'','prst');
  if (!name || name==='rect' || !hasDrawingShapePreset(name)) return;
  const adjustments=childOoxmlElements(drawingChild(preset,'avLst')??preset)
    .filter(node=>drawingNamespaces.has(node.name.namespaceUri)&&node.name.localName==='gd')
    .map(node=>({name:getOoxmlAttribute(node,'','name'),formula:getOoxmlAttribute(node,'','fmla')}))
    .filter(g=>g.name&&g.formula);
  return {cropShape:name,...(adjustments.length?{cropAdjustments:adjustments}:{})};
}

export function writeWordPictureGeometry(target: PictureTarget,command: PictureGeometry) {
  if(command.lockAspect!==undefined)writeAspectLock(target,command.lockAspect);
  if(command.cropShape===undefined && command.flipH===undefined && command.flipV===undefined)return;
  const props=shape(target);
  if(!props)throw new Error('Select a DrawingML picture with shape properties');
  for (const key of ['flipH','flipV'] as const) if(command[key]!==undefined){
    const transform=drawingChild(props,'xfrm');
    if(typeof command[key]!=='boolean'||!transform)throw new Error('A picture transform and a boolean flip flag are required');
    setOoxmlAttribute(transform,ooxmlName('',key,''),command[key]?'1':undefined);
  }
  if(command.cropShape!==undefined){
    const name=command.cropShape;
    if(typeof name!=='string'||!hasDrawingShapePreset(name)) throw new Error('Unknown picture crop shape');
    const current=drawingChild(props,'prstGeom');
    if(!current || drawingChild(props,'custGeom')) throw new Error('Select a DrawingML picture with preset geometry');
    if(getOoxmlAttribute(current,'','prst')===name)return;
    setOoxmlAttribute(current,ooxmlName('','prst',''),name);
    const list=drawingChild(current,'avLst');
    if(list)list.children=list.children.filter(item=>!(item.kind==='element'&&item.name.localName==='gd'&&drawingNamespaces.has(item.name.namespaceUri)));
  }
}

function percentage(node: OoxmlXmlElement,key: string) {
  const raw=node && getOoxmlAttribute(node,'',key);
  return !raw ? 0 : raw.endsWith('%') ? Number(raw.slice(0,-1)) : Number(raw)/1000;
}
export function readWordPictureStyle(target: PictureTarget) {
  const properties=shape(target);
  const line=drawingChild(properties,'ln');
  const color=drawingChild(drawingChild(line,'solidFill'),'srgbClr');
  const effects=drawingChild(properties,'effectLst');
  const light=drawingChild(target.blip,'lum');
  const alpha=drawingChild(target.blip,'alphaModFix');
  const result: WordPictureStyle={};
  // DrawingML stores the remaining opacity. An absent amount defaults to 100%.
  if (alpha && getOoxmlAttribute(alpha,'','amt') !== undefined) {
    const amount=percentage(alpha,'amt');
    if (Number.isFinite(amount) && amount>=0 && amount<=100)
      result.transparency=Math.round((100-amount)*1000)/1000;
  }
  if (color) {
    const borderColor=getOoxmlAttribute(color,'','val');
    if(borderColor!==undefined)result.borderColor=borderColor;
    result.borderWidth=Number(getOoxmlAttribute(line,'','w')??12700)/12700;
  }
  const shadow=drawingChild(effects,'outerShdw'),glow=drawingChild(effects,'glow');
  if (shadow) {
    result.effect='shadow';
    result.shadowAngle=Number(getOoxmlAttribute(shadow,'','dir')??0)/60000;
    result.shadowDistance=Number(getOoxmlAttribute(shadow,'','dist')??0)/12700;
    result.shadowBlur=Number(getOoxmlAttribute(shadow,'','blurRad')??0)/12700;
    result.rotateShadow=!['false','0'].includes(getOoxmlAttribute(shadow,'','rotWithShape') ?? '');
  }
  if (glow) {
    result.effect=shadow?'both':'glow';
    result.glowRadius=Number(getOoxmlAttribute(glow,'','rad')??0)/12700;
    const source=drawingChild(glow,'srgbClr');
    const glowColor=source && getOoxmlAttribute(source,'','val');
    if(glowColor!==undefined)result.glowColor=glowColor;
  }
  const soft=drawingChild(effects,'softEdge'),reflection=drawingChild(effects,'reflection');
  if (soft) result.softEdge=Number(getOoxmlAttribute(soft,'','rad'))/12700;
  if (reflection) {
    result.reflection=Number(getOoxmlAttribute(reflection,'','dist')??0)/12700;
    result.reflectionOpacity=getOoxmlAttribute(reflection,'','stA')===undefined?100:percentage(reflection,'stA');
    result.reflectionLength=getOoxmlAttribute(reflection,'','endPos')===undefined?100:percentage(reflection,'endPos');
  }
  const camera=drawingChild(drawingChild(properties,'scene3d'),'camera');
  if (camera) {
    const preset=getOoxmlAttribute(camera,'','prst');
    if (preset==='orthographicFront' || preset==='perspectiveFront') {
      const rotation=drawingChild(camera,'rot');
      const turn=(key: string)=>{
        const angle=rotation?Number(getOoxmlAttribute(rotation,'',key))/60000:0;
        return angle>180?angle-360:angle;
      };
      result.camera={preset,latitude:turn('lat'),longitude:turn('lon'),revolution:turn('rev')};
    }
  }
  const mono=drawingChild(target.blip,'biLevel');
  if (mono) result.threshold=percentage(mono,'thresh');
  else if (drawingChild(target.blip,'grayscl')) result.grayscale=true;
  if (light) {
    result.brightness=percentage(light,'bright');
    result.contrast=percentage(light,'contrast');
  }
  return Object.keys(result).length ? result : undefined;
}

// Only touch the selected DrawingML properties. Keep embedded media, relationships and unrelated effects.
export function writeWordPictureStyle(target: PictureTarget,changes: WordPictureStyle) {
  const props=shape(target);
  if (!props || !changes || typeof changes!=='object') throw new Error('Cannot style this picture');
  const {blip}=target;
  const draw=(name: string,attrs: Record<string, string|number>={},children: OoxmlXmlElement[]=[])=>{
    const node=ooxmlElement(ooxmlName(blip.name.prefix,name,blip.name.namespaceUri));
    for (const [attr,value] of Object.entries(attrs)) setOoxmlAttribute(node,ooxmlName('',attr,''),String(value));
    node.children.push(...children);
    return node;
  };
  function replace(parent: OoxmlXmlElement,name: string,node?: OoxmlXmlElement,successors: string[]=[]) {
    const current=drawingChild(parent,name);
    if (current) parent.children.splice(parent.children.indexOf(current),1,...(node?[node]:[]));
    else if (node) {
      const index=parent.children.findIndex(item=>item.kind==='element' && successors.includes(item.name.localName));
      parent.children.splice(index<0?parent.children.length:index,0,node);
    }
  }
  const {borderWidth,borderColor,effect,grayscale,threshold,brightness,contrast,transparency,reflection,softEdge}=changes;
  const value=(n: number)=>blip.name.namespaceUri===OOXML_NAMESPACE.strictDrawingml?n+'%':Math.round(n*1000);
  const range=(n: number,max: number)=>{
    if (!Number.isFinite(n)||n<0||n>max) throw new RangeError('Invalid drawing effect value');
    return n;
  };
  const points=(n: number)=>Math.round(range(n,96)*12700);
  if (transparency!==undefined) {
    if (!Number.isFinite(transparency)||transparency<0||transparency>100) throw new RangeError('Invalid picture transparency');
    const remaining=100_000-Math.round(transparency*1000);
    const amt=blip.name.namespaceUri===OOXML_NAMESPACE.strictDrawingml ? remaining/1000+'%' : remaining;
    replace(blip,'alphaModFix',remaining===100_000?undefined:draw('alphaModFix',{amt}),['extLst']);
  }
  if (borderWidth!==undefined) {
    if (!Number.isFinite(borderWidth)||borderWidth<0||borderWidth>96||borderWidth && (!borderColor || !/^[a-f0-9]{6}$/iu.test(borderColor)))
      throw new Error('Invalid DOCX picture border');
    const line=borderWidth && borderColor?draw('ln',{w:Math.round(borderWidth*12700)},[draw('solidFill',{},[draw('srgbClr',{val:borderColor})])]):undefined;
    replace(props,'ln',line,['effectLst','effectDag','scene3d','sp3d','extLst']);
  }
  if (changes.camera!==undefined) {
    const scene=drawingChild(props,'scene3d');
    if (scene && !readWordPictureStyle(target)?.camera) throw new TypeError('Cannot replace a custom scene camera');
    const camera=changes.camera;
    if (camera===null) {
      if (scene&&(drawingChild(scene,'backdrop')||drawingChild(props,'sp3d'))) throw new TypeError('Cannot remove a custom 3D scene');
      replace(props,'scene3d');
    } else {
      if (!['orthographicFront','perspectiveFront'].includes(camera.preset)) throw new TypeError('Invalid camera preset');
      const angle=(n: number)=>Math.round((range((n??0)+180,360)+180)*60000)%21600000;
      const lens=draw('camera',{prst:camera.preset},[draw('rot',{
        lat:angle(camera.latitude),lon:angle(camera.longitude),rev:angle(camera.revolution),
      })]);
      if (scene) replace(scene,'camera',lens,['lightRig']);
      else replace(props,'scene3d',draw('scene3d',{},[lens,draw('lightRig',{rig:'threePt',dir:'t'})]),['sp3d','extLst']);
    }
  }
  if (effect!==undefined||reflection!==undefined||softEdge!==undefined) {
    if (effect!==undefined&&!['none','shadow','glow','both'].includes(effect)) throw new Error('Invalid picture effect');
    let effects=drawingChild(props,'effectLst');
    if (drawingChild(props,'effectDag')) throw new Error('This picture contains a custom effects graph');
    if (!effects) {
      effects=draw('effectLst');
      replace(props,'effectLst',effects,['scene3d','sp3d','extLst']);
    }
    if (effect!==undefined) {
      const shade=(val: string,alpha: number)=>{
        if (!/^[a-f0-9]{6}$/iu.test(val)) throw new TypeError('Invalid effect color');
        return draw('srgbClr',{val},[draw('alpha',{val:value(alpha)})]);
      };
      if (!changes.preserveGlow) replace(effects,'glow',effect==='glow'||effect==='both'?draw('glow',{rad:points(changes.glowRadius??6)},[shade(changes.glowColor??'6495ED',65)]):undefined,
        ['innerShdw','outerShdw','prstShdw','reflection','softEdge']);
      if (!changes.preserveShadow) replace(effects,'outerShdw',effect==='shadow'||effect==='both'?draw('outerShdw',{
        blurRad:points(changes.shadowBlur??4),dist:points(changes.shadowDistance??Math.sqrt(18)),
        dir:Math.round(range(changes.shadowAngle??45,360)*60000)%21600000,algn:'ctr',
        rotWithShape:changes.rotateShadow===false?'0':'1'},[shade('000000',35)]):undefined,['prstShdw','reflection','softEdge']);
    }
    if (reflection!==undefined) replace(effects,'reflection',reflection===null?undefined:draw('reflection',{
      dist:points(reflection),dir:5400000,fadeDir:5400000,sy:value(-100),algn:'bl',rotWithShape:'1',
      stA:value(range(changes.reflectionOpacity??45,100)),endA:value(0),endPos:value(range(changes.reflectionLength??55,100)),
    }),['softEdge']);
    if (softEdge!==undefined) replace(effects,'softEdge',softEdge===0?undefined:draw('softEdge',{rad:points(softEdge)}));
    if (!childOoxmlElements(effects).length) replace(props,'effectLst');
  }
  if (threshold!==undefined || grayscale!==undefined) {
    if (grayscale&&threshold!=null) throw new TypeError('Choose one picture color mode');
    replace(blip,'grayscl',grayscale?draw('grayscl'):undefined,['lum','extLst']);
    replace(blip,'biLevel',threshold==null?undefined:draw('biLevel',{thresh:value(range(threshold,100))}),['lum','extLst']);
  }
  if (brightness!==undefined||contrast!==undefined) {
    if (brightness===undefined || contrast===undefined || ![brightness,contrast].every(n=>Number.isFinite(n)&&Math.abs(n)<=100)) throw new Error('Invalid picture adjustments');
    replace(blip,'lum',brightness||contrast?draw('lum',{bright:value(brightness),contrast:value(contrast)}):undefined,['extLst']);
  }
}

export function readWordPictureCrop(fill: OoxmlXmlElement|undefined): PictureCrop|undefined {
  const source = directChild(fill, 'srcRect', drawingNamespaces);
  if (!source) return undefined;
  function offset(localName: string) {
    const token = getOoxmlAttribute(source, '', localName)?.trim() ?? '';
    const value = /^-?[0-9]+$/u.test(token) ? Number(token) / 1000
      : /^-?(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)%$/u.test(token) ? Number(token.slice(0, -1)) : 0;
    return Number.isFinite(value) ? value : 0;
  }
  return {left: offset('l'), top: offset('t'), right: offset('r'), bottom: offset('b')};
}

export function writeWordPictureCrop({ fill, blip }: PictureTarget, crop: PictureCrop) {
  if (!crop || typeof crop !== 'object' || isList(crop)) throw new TypeError('Invalid DOCX picture crop');
  function offset(side: keyof PictureCrop) {
    const value = crop[side];
    if (!Number.isFinite(value) || value < -100 || value > 100) throw new TypeError(`Invalid DOCX picture crop ${side}`);
    return Math.round(value * 1000);
  }
  const offsets = {l:offset('left'), t:offset('top'), r:offset('right'), b:offset('bottom')};
  if (offsets.l + offsets.r >= 100_000 || offsets.t + offsets.b >= 100_000) {
    throw new RangeError('The DOCX picture crop must leave a visible area');
  }
  let source = directChild(fill, 'srcRect', drawingNamespaces);
  if (!source) {
    source = ooxmlElement(ooxmlName(blip.name.prefix, 'srcRect', blip.name.namespaceUri));
    fill.children.splice(fill.children.indexOf(blip) + 1, 0, source);
  }
  for (const [localName, value] of Object.entries(offsets)) {
    setOoxmlAttribute(source, ooxmlName('', localName, ''), source.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml
      ? String(value / 1000) + '%' : String(value));
  }
}
