// @ts-nocheck
import { hasDrawingShapePreset } from '@mokrew/document/drawing/shape-geometry-core';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

const sides = { left: 'l', top: 't', right: 'r', bottom: 'b' };
const drawingNamespaces = new Set([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const pictureNamespaces = new Set([OOXML_NAMESPACE.picture, OOXML_NAMESPACE.strictPicture]);
const directChild = (parent, name, namespaces) => parent && childOoxmlElements(parent)
  .find(node => node.name.localName === name && namespaces.has(node.name.namespaceUri));

export function wordPicturePart(placement) {
  const graphic = directChild(placement, 'graphic', drawingNamespaces);
  const data = directChild(graphic, 'graphicData', drawingNamespaces);
  const picture = directChild(data, 'pic', pictureNamespaces);
  const fill = directChild(picture, 'blipFill', pictureNamespaces);
  const blip = directChild(fill, 'blip', drawingNamespaces);
  if (picture && fill && blip) return { picture, fill, blip, placement };
}

const drawingChild = (parent, name) => directChild(parent,name,drawingNamespaces);
const shape = target => directChild(target.picture,'spPr',pictureNamespaces);
const frameNamespaces = new Set([OOXML_NAMESPACE.wordprocessingDrawing,OOXML_NAMESPACE.strictWordprocessingDrawing]);
function pictureLocks(target) {
  const frame=directChild(target.placement,'cNvGraphicFramePr',frameNamespaces);
  const nonvisual=directChild(target.picture,'nvPicPr',pictureNamespaces);
  const picture=directChild(nonvisual,'cNvPicPr',pictureNamespaces);
  return {frame,picture,locks:[drawingChild(frame,'graphicFrameLocks'),drawingChild(picture,'picLocks')].filter(Boolean)};
}
export function readWordAspectLock(target) {
  return pictureLocks(target).locks.some(lock=>['1','true','on'].includes(getOoxmlAttribute(lock,'','noChangeAspect')));
}

// Both frame locks and picture locks are authored by desktop editors. Avoid a
// second, conflicting value on unlock and preserve all unrelated lock flags.
function writeAspectLock(target,locked) {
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
export function wordPictureMask(target) {
  const preset=drawingChild(shape(target),'prstGeom');
  const name=preset && getOoxmlAttribute(preset,'','prst');
  if (!name || name==='rect' || !hasDrawingShapePreset(name)) return;
  const adjustments=childOoxmlElements(drawingChild(preset,'avLst')??preset)
    .filter(node=>drawingNamespaces.has(node.name.namespaceUri)&&node.name.localName==='gd')
    .map(node=>({name:getOoxmlAttribute(node,'','name'),formula:getOoxmlAttribute(node,'','fmla')}))
    .filter(g=>g.name&&g.formula);
  return {cropShape:name,...(adjustments.length?{cropAdjustments:adjustments}:{})};
}

export function writeWordPictureGeometry(target,command) {
  if(command.lockAspect!==undefined)writeAspectLock(target,command.lockAspect);
  if(command.cropShape===undefined && command.flipH===undefined && command.flipV===undefined)return;
  const props=shape(target);
  if(!props)throw new Error('Select a DrawingML picture with shape properties');
  for (const key of ['flipH','flipV']) if(command[key]!==undefined){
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

function percentage(node,key) {
  const raw=node && getOoxmlAttribute(node,'',key);
  return !raw ? 0 : raw.endsWith('%') ? Number(raw.slice(0,-1)) : Number(raw)/1000;
}
export function readWordPictureStyle(target) {
  const properties=shape(target);
  const line=drawingChild(properties,'ln');
  const color=drawingChild(drawingChild(line,'solidFill'),'srgbClr');
  const effects=drawingChild(properties,'effectLst');
  const light=drawingChild(target.blip,'lum');
  const alpha=drawingChild(target.blip,'alphaModFix');
  const result={};
  // DrawingML stores the remaining opacity. An absent amount defaults to 100%.
  if (alpha && getOoxmlAttribute(alpha,'','amt') !== undefined) {
    const amount=percentage(alpha,'amt');
    if (Number.isFinite(amount) && amount>=0 && amount<=100)
      result.transparency=Math.round((100-amount)*1000)/1000;
  }
  if (color) {
    result.borderColor=getOoxmlAttribute(color,'','val');
    result.borderWidth=Number(getOoxmlAttribute(line,'','w')??12700)/12700;
  }
  if (drawingChild(effects,'outerShdw')) result.effect='shadow';
  else if (drawingChild(effects,'glow')) result.effect='glow';
  if (drawingChild(target.blip,'grayscl')) result.grayscale=true;
  if (light) {
    result.brightness=percentage(light,'bright');
    result.contrast=percentage(light,'contrast');
  }
  return Object.keys(result).length ? result : undefined;
}

// Only touch the selected DrawingML properties. Keep embedded media, relationships and unrelated effects.
export function writeWordPictureStyle(target,changes) {
  const props=shape(target);
  if (!props || !changes || typeof changes!=='object') throw new Error('Cannot style this picture');
  const {blip}=target;
  const draw=(name,attrs={},children=[])=>{
    const node=ooxmlElement(ooxmlName(blip.name.prefix,name,blip.name.namespaceUri));
    for (const [attr,value] of Object.entries(attrs)) setOoxmlAttribute(node,ooxmlName('',attr,''),String(value));
    node.children.push(...children);
    return node;
  };
  function replace(parent,name,node,successors=[]) {
    const current=drawingChild(parent,name);
    if (current) parent.children.splice(parent.children.indexOf(current),1,...(node?[node]:[]));
    else if (node) {
      const index=parent.children.findIndex(item=>item.kind==='element' && successors.includes(item.name.localName));
      parent.children.splice(index<0?parent.children.length:index,0,node);
    }
  }
  const {borderWidth,borderColor,effect,grayscale,brightness,contrast,transparency}=changes;
  if (transparency!==undefined) {
    if (!Number.isFinite(transparency)||transparency<0||transparency>100) throw new RangeError('Invalid picture transparency');
    const remaining=100_000-Math.round(transparency*1000);
    const amt=blip.name.namespaceUri===OOXML_NAMESPACE.strictDrawingml ? remaining/1000+'%' : remaining;
    replace(blip,'alphaModFix',remaining===100_000?undefined:draw('alphaModFix',{amt}),['extLst']);
  }
  if (borderWidth!==undefined) {
    if (!Number.isFinite(borderWidth)||borderWidth<0||borderWidth>96||borderWidth && !/^[a-f0-9]{6}$/iu.test(borderColor))
      throw new Error('Invalid DOCX picture border');
    const line=borderWidth?draw('ln',{w:Math.round(borderWidth*12700)},[draw('solidFill',{},[draw('srgbClr',{val:borderColor})])]):undefined;
    replace(props,'ln',line,['effectLst','effectDag','scene3d','sp3d','extLst']);
  }
  if (effect!==undefined) {
    if (!['none','shadow','glow'].includes(effect)) throw new Error('Invalid picture effect');
    let effects=drawingChild(props,'effectLst');
    if (drawingChild(props,'effectDag')) throw new Error('This picture contains a custom effects graph');
    if (!effects && effect!=='none') {
      effects=draw('effectLst');
      replace(props,'effectLst',effects,['scene3d','sp3d','extLst']);
    }
    if (effects) {
      const shade=(val,alpha)=>draw('srgbClr',{val},[draw('alpha',{val:alpha})]);
      replace(effects,'glow',effect==='glow'?draw('glow',{rad:76200},[shade('6495ED',65000)]):undefined,
        ['innerShdw','outerShdw','prstShdw','reflection','softEdge']);
      replace(effects,'outerShdw',effect==='shadow'?draw('outerShdw',{blurRad:50800,dist:53882,dir:2700000,algn:'ctr',rotWithShape:'0'},
        [shade('000000',35000)]):undefined,['prstShdw','reflection','softEdge']);
      if (!childOoxmlElements(effects).length) replace(props,'effectLst');
    }
  }
  if (grayscale!==undefined) replace(blip,'grayscl',grayscale?draw('grayscl'):undefined,['lum','extLst']);
  if (brightness!==undefined||contrast!==undefined) {
    if (![brightness,contrast].every(n=>Number.isFinite(n)&&Math.abs(n)<=100)) throw new Error('Invalid picture adjustments');
    const value=n=>blip.name.namespaceUri===OOXML_NAMESPACE.strictDrawingml?n+'%':Math.round(n*1000);
    replace(blip,'lum',brightness||contrast?draw('lum',{bright:value(brightness),contrast:value(contrast)}):undefined,['extLst']);
  }
}

export function readWordPictureCrop(fill) {
  const source = directChild(fill, 'srcRect', drawingNamespaces);
  if (!source) return undefined;
  return Object.fromEntries(Object.entries(sides).map(([side, localName]) => {
    const token = getOoxmlAttribute(source, '', localName)?.trim() ?? '';
    const value = /^-?[0-9]+$/u.test(token) ? Number(token) / 1000
      : /^-?(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)%$/u.test(token) ? Number(token.slice(0, -1)) : 0;
    return [side, Number.isFinite(value) ? value : 0];
  }));
}

export function writeWordPictureCrop({ fill, blip }, crop) {
  if (!crop || typeof crop !== 'object' || Array.isArray(crop)) throw new TypeError('Invalid DOCX picture crop');
  const entries = Object.entries(sides).map(([side, localName]) => {
    const value = crop[side];
    if (!Number.isFinite(value) || value < -100 || value > 100) throw new TypeError(`Invalid DOCX picture crop ${side}`);
    return [localName, Math.round(value * 1000)];
  });
  const offsets = Object.fromEntries(entries);
  if (offsets.l + offsets.r >= 100_000 || offsets.t + offsets.b >= 100_000) {
    throw new RangeError('The DOCX picture crop must leave a visible area');
  }
  let source = directChild(fill, 'srcRect', drawingNamespaces);
  if (!source) {
    source = ooxmlElement(ooxmlName(blip.name.prefix, 'srcRect', blip.name.namespaceUri));
    fill.children.splice(fill.children.indexOf(blip) + 1, 0, source);
  }
  for (const [localName, value] of entries) {
    setOoxmlAttribute(source, ooxmlName('', localName, ''), source.name.namespaceUri === OOXML_NAMESPACE.strictDrawingml
      ? String(value / 1000) + '%' : String(value));
  }
}
