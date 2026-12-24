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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import { resolveShapeStyle,textBodyStyle,type DrawingTheme } from './drawingTheme.js';
import { readDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

import type {OoxmlXmlElement as Element} from '@mokrew/document/opc/ooxml/index';
const supported = new Set(['sp', 'cxnSp', 'pic', 'graphicFrame', 'grpSp']);
const drawingml = new Set(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main']);
const ratio = 9525;

function children(owner: Element | undefined, namespace?: string, local?: string): Element[] {
  return owner ? childOoxmlElements(owner, namespace, local) : [];
}
function child(owner: Element | undefined, local: string): Element | undefined {
  if (owner?.name.localName==='lockedCanvas')return art(owner,local);
  return owner && firstOoxmlElement(owner, owner.name.namespaceUri, local);
}
function art(owner: Element | undefined, local: string) {
  return children(owner).find(child => child.name.localName === local && drawingml.has(child.name.namespaceUri));
}
function attr(owner: Element | undefined, key: string): string | undefined { return getOoxmlAttribute(owner, '', key) }
function integer(value: string | undefined) {
  if (value === undefined || !/^[+-]?\d+$/u.test(value)) return;
  const number = Number(value);
  if (Number.isSafeInteger(number)) return number;
  return undefined;
}
function text(element?: Element) { return element?.children.map(child => child.kind === 'text' || child.kind === 'cdata' ? child.value : '').join('') }
function emu(value: number | undefined) { return value === undefined ? undefined : value / ratio }
function on(value: string | undefined) { return value === '1' || value === 'true' || value === 'on' }
function percentage(value: string | undefined) {
  if (!value) return 0;
  const scaled = value.endsWith('%') ? Number(value.slice(0, -1)) / 100 : Number(value) / 100000;
  return Number.isFinite(scaled) ? scaled : 0;
}

export function worksheetDrawingObject(owner: Element): Element | undefined {
  return children(owner, owner.name.namespaceUri).find(item => supported.has(item.name.localName));
}
export function drawingObjectProperties(object: Element): Element | undefined {
  const container = children(object).find(item => /^nv(?:Sp|Pic|CxnSp|GrpSp|GraphicFrame)Pr$/u.test(item.name.localName));
  return child(container, 'cNvPr');
}

// ECMA-376 Part 1 §20.5.2, CT_Marker and a:ST_Coordinate. Keep the
// source offsets in EMU for the AST and derive display pixels from them once.
const unitEmu = new Map([['mm',36000], ['cm',360000], ['in',914400], ['pt',12700], ['pc',152400], ['pi',152400]]);
export function anchorNumber(raw: string | undefined, kind: 'index' | 'extent' | 'offset', field: string) {
  const token = raw?.trim() ?? '';
  const number = integer(token);
  if (number !== undefined) {
    const min = kind === 'offset' ? -27273042329600 : 0;
    if (number >= min && number <= (kind === 'index' ? 2147483647 : 27273042316900)) return number;
  }
  if (kind === 'offset') {
    const measure = /^(-?\d+(?:\.\d+)?)(mm|cm|in|pt|pc|pi)$/u.exec(token);
    if (measure) {
      const emu = Number(measure[1]) * (unitEmu.get(measure[2]??'')??NaN);
      if (Number.isFinite(emu) && Math.abs(emu) <= Number.MAX_SAFE_INTEGER) return emu;
    }
  }
  throw new Error('XLSX drawing ' + field + ' is missing or invalid');
}

export function readWorksheetAnchorSource(anchor: Element) {
  const name = anchor.name.localName;
  const ns = anchor.name.namespaceUri;
  const declared = attr(anchor, 'editAs')?.trim();
  if (declared !== undefined && (name !== 'twoCellAnchor' || !['twoCell','oneCell','absolute'].includes(declared)))
    throw new Error('XLSX drawing editAs is invalid');
  const editAs = declared ?? (name === 'absoluteAnchor' ? 'absolute' : name === 'oneCellAnchor' ? 'oneCell' : 'twoCell');
  const layout = name === 'twoCellAnchor' ? ['from','to'] : name === 'oneCellAnchor' ? ['from','ext'] : ['pos','ext'];
  const parts = children(anchor);
  if (parts.length !== 4 || [...layout, undefined, 'clientData'].some((field,i) => field !== undefined
      && (parts[i]?.name.localName !== field || parts[i]?.name.namespaceUri !== ns))) {
    throw new Error('XLSX drawing anchor structure is invalid');
  }
  const marker = (local: string) => {
    const target = child(anchor, local);
    if (!target) return;
    const fields = children(target);
    if (fields.length !== 4 || ['col','colOff','row','rowOff'].some((key,i) => fields[i]?.name.localName !== key
        || fields[i]?.name.namespaceUri !== ns || children(fields[i]).length))
      throw new Error('XLSX drawing marker fields are invalid');
    return { row: anchorNumber(text(fields[2]),'index','row'), column: anchorNumber(text(fields[0]),'index','column'),
      rowOffsetEmu: anchorNumber(text(fields[3]),'offset','rowOff'), columnOffsetEmu: anchorNumber(text(fields[1]),'offset','colOff') };
  };
  const position = child(anchor, 'pos'), extent = child(anchor, 'ext'), client = child(anchor, 'clientData');
  const flag = (key: string) => {
    const value = attr(client,key)?.trim();
    if (value === undefined || value === '1' || value === 'true') return true;
    if (value === '0' || value === 'false') return false;
    throw new Error('XLSX drawing ' + key + ' is invalid');
  };
  return { editAs, moveWithCells: editAs !== 'absolute', resizeWithCells: editAs === 'twoCell', ...optionalField('from', marker('from')), ...optionalField('to', marker('to')),
    xEmu: position && anchorNumber(attr(position,'x'),'offset','x'), yEmu: position && anchorNumber(attr(position,'y'),'offset','y'),
    widthEmu: extent && anchorNumber(attr(extent,'cx'),'extent','cx'), heightEmu: extent && anchorNumber(attr(extent,'cy'),'extent','cy'),
    locksWithSheet: flag('fLocksWithSheet'), printsWithSheet: flag('fPrintsWithSheet') };
}

function fill(shape: Element | undefined) {
  const color = art(art(shape, 'solidFill'), 'srgbClr');
  const rgb = attr(color, 'val');
  return rgb && /^[\da-f]{6}$/iu.test(rgb) ? '#' + rgb : undefined;
}

function transform(body: Element | undefined) {
  const xfrm = art(body, 'xfrm');
  if (!xfrm) return;
  const offset = art(xfrm, 'off'), extent = art(xfrm, 'ext'), childOffset = art(xfrm, 'chOff'), childExtent = art(xfrm, 'chExt');
  const offsetValue=(owner:Element|undefined,key:string)=>{
    const raw=attr(owner,key);
    return raw===undefined?undefined:anchorNumber(raw,'offset',key);
  };
  const original = { x: offsetValue(offset,'x'), y: offsetValue(offset,'y'), width: integer(attr(extent, 'cx')),
    height: integer(attr(extent, 'cy')), childX: offsetValue(childOffset,'x'), childY: offsetValue(childOffset,'y'),
    childWidth: integer(attr(childExtent, 'cx')), childHeight: integer(attr(childExtent, 'cy')), rotation: integer(attr(xfrm, 'rot')) };
  return { x:emu(original.x), y:emu(original.y), width:emu(original.width), height:emu(original.height),
    childX:emu(original.childX), childY:emu(original.childY), childWidth:emu(original.childWidth), childHeight:emu(original.childHeight),
    rotation:(original.rotation ?? 0) / 60000,
    flipX: on(attr(xfrm, 'flipH')), flipY: on(attr(xfrm, 'flipV')), emu: original };
}

type Affine=[number,number,number,number,number,number];
function compose([a,b,c,d,e,f]:Affine,[g,h,i,j,k,l]:Affine):Affine{
  return [a*g+c*h,b*g+d*h,a*i+c*j,b*i+d*j,a*k+c*l+e,b*k+d*l+f];
}
// A group maps its child's coordinate system into ext, then flips about
// the centre and rotates clockwise. Keep native EMUs separately for writes.
function resolvedTransform(value:ReturnType<typeof transform>,parent:Affine):Affine{
  if(!value)return parent;
  const box=value.emu;
  const w=emu(box.width)??0,h=emu(box.height)??0;
  const rotation=(box.rotation??0)*Math.PI/10800000;
  const c=Math.cos(rotation),s=Math.sin(rotation);
  const fx=value.flipX?-1:1,fy=value.flipY?-1:1;
  const x=emu(box.x)??0,y=emu(box.y)??0;
  const sx=box.childWidth?w/(box.childWidth/ratio):1,sy=box.childHeight?h/(box.childHeight/ratio):1;
  return compose(compose(parent,[c*fx,s*fx,-s*fy,c*fy,x+w/2,y+h/2]),
    [sx,0,0,sy,-w/2-sx*(emu(box.childX)??0),-h/2-sy*(emu(box.childY)??0)]);
}

export function readWorksheetCrop(picture: Element | undefined) {
  const rectangle = art(child(picture, 'blipFill'), 'srcRect');
  if (!rectangle) return;
  return { left: percentage(attr(rectangle, 'l')), right: percentage(attr(rectangle, 'r')),
    top: percentage(attr(rectangle, 't')), bottom: percentage(attr(rectangle, 'b')) };
}

export function readWorksheetDrawingRotation(object:Element|undefined): number|undefined {
  const xfrm = object?.name.localName==='graphicFrame' ? child(object,'xfrm') : art(child(object,'grpSpPr') ?? child(object,'spPr'),'xfrm');
  const units = integer(attr(xfrm,'rot'));
  return units===undefined ? undefined : units/60000;
}

function effects(node?:Element){
  const list=art(node,'effectLst');
  const rotation=attr(art(art(node,'scene3d'),'camera'),'prst');
  const values=children(list).flatMap(n=>{
    const kind=n.name.localName;
    if(!['outerShdw','glow','reflection','softEdge'].includes(kind))return [];
    const amount=emu(integer(attr(n,kind==='reflection'||kind==='outerShdw'?'dist':'rad')))??4;
    const rgb=attr(art(n,'srgbClr'),'val');
    return [{kind,amount,...(rgb&&/^[a-f0-9]{6}$/iu.test(rgb)?{color:'#'+rgb}:{})}];
  });
  return {...(values.length?{effects:values}:{}),...(rotation?{rotation3d:rotation}:{})};
}
type Lookup=(id:string)=>string|undefined;
function paintSource(node:Element|undefined,lookup?:Lookup) {
  const gradient=art(node,'gradFill'),pattern=art(node,'pattFill'),image=art(node,'blipFill');
  const rgb=(n:Element|undefined)=>{const val=attr(art(n,'srgbClr'),'val');return val&&/^[a-f0-9]{6}$/iu.test(val)?'#'+val:undefined};
  if(gradient){
    const stops=children(art(gradient,'gsLst')).filter(n=>n.name.localName==='gs');
    return {kind:'gradient',color:rgb(stops[0]),end:rgb(stops.at(-1)),angle:(integer(attr(art(gradient,'lin'),'ang'))??0)/60000};
  }
  if(pattern)return {kind:'pattern',pattern:attr(pattern,'prst'),color:rgb(art(pattern,'fgClr')),end:rgb(art(pattern,'bgClr'))};
  if(image){
    const blip=art(image,'blip');
    const id=blip&&['http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships'].map(ns=>getOoxmlAttribute(blip,ns,'embed')).find(Boolean);
    return {kind:'image',tile:!!art(image,'tile'),embed:id,src:id?lookup?.(id):undefined};
  }
  if(art(node,'noFill'))return {kind:'none'};
  return undefined;
}
export function textParagraphs(contents: Element,lookup?:Lookup,resolve?:ReturnType<typeof resolveShapeStyle>) {
  return children(contents).filter(item => item.name.localName === 'p' && drawingml.has(item.name.namespaceUri)).map(part => {
    const runs = children(part,part.name.namespaceUri).flatMap(item => {
      if (item.name.localName === 'br') return [{ text:'\n' }];
      if (!['r','fld'].includes(item.name.localName)) return [];
      const value = text(art(item,'t'));
      const properties = art(item,'rPr');
      const size = integer(attr(properties,'sz'));
      const paint=paintSource(properties,lookup);
      const resolved=resolve?.run(properties,art(art(part,'pPr'),'defRPr'));
      return [{...effects(properties),...(paint?{paint}:{}),text:value ?? '', fontFamily:resolved?.fontFamily??attr(art(properties,'latin'),'typeface'),
        noProof:resolved?.noProof??false,opacity:resolved?.opacity,
        fontSize:size === undefined ? undefined : size / 100, color:resolved?.color??fill(properties),
        bold:on(attr(properties,'b')), italic:on(attr(properties,'i')),
        underline:['sng','dbl'].includes(attr(properties,'u')??''),strike:['sngStrike','dblStrike'].includes(attr(properties,'strike')??''),
        outline:fill(art(properties,'ln')),outlineWidth:emu(integer(attr(art(properties,'ln'),'w'))),
        outlineDash:attr(art(art(properties,'ln'),'prstDash'),'val') }];
    });
    return { text:runs.map(run=>run.text).join(''), alignment:attr(art(part,'pPr'),'algn'),indent:emu(integer(attr(art(part,'pPr'),'marL'))), runs };
  });
}

function readPictureSettings(owner:Element){
  const blip=art(child(owner,'blipFill'),'blip');
  if(!blip)return;
  const settings:{mode?:'grayscale'|'mono'|'wash';threshold?:number;brightness?:number;contrast?:number;transparent?:string}={};
  for(const operation of children(blip)){
    if(!drawingml.has(operation.name.namespaceUri))continue;
    switch(operation.name.localName){
      case 'grayscl':settings.mode='grayscale';break;
      case 'biLevel':settings.mode='mono';settings.threshold=percentage(attr(operation,'thresh'));break;
      case 'lum':{
        const brightness=percentage(attr(operation,'bright')),contrast=percentage(attr(operation,'contrast'));
        if(brightness===0.7 && contrast===-0.7) settings.mode='wash';
        else { settings.brightness=brightness;settings.contrast=contrast }
        break;
      }
      case 'clrChange':{
        const from=attr(art(art(operation,'clrFrom'),'srgbClr'),'val');
        const to=art(art(operation,'clrTo'),'srgbClr');
        const alpha=attr(art(to,'alpha'),'val');
        if(from&&/^[a-f0-9]{6}$/iu.test(from)&&alpha!==undefined&&percentage(alpha)===0)
          settings.transparent='#'+from.toUpperCase();
        break;
      }
    }
  }
  return Object.keys(settings).length?settings:undefined;
}

export type DrawingSourceTree = {
  image?:ReturnType<typeof import('./spreadsheetDrawing.js').imageResource> & {crop?:ReturnType<typeof readWorksheetCrop>};
  picture?:ReturnType<typeof readPictureSettings>;id?: string; name?: string; alt?: string; title?: string; storage: string;
  appearance?:ReturnType<typeof resolveShapeStyle>['fmt'];body?:ReturnType<typeof textBodyStyle>;
  adjustments?:{name:string;formula:string}[];matrix?:Affine;
  transform?: ReturnType<typeof transform>; shape?: string; fill?: string; stroke?: string; text?: string;
  custom?:ReturnType<typeof readDrawingShapeGeometry>;emptyGeometry?:boolean;marker?:string;vertical?:boolean; hidden?:boolean;
  effects?:ReturnType<typeof effects>['effects'];rotation3d?:string;textRotation3d?:string;
  lineWidth?:number; opacity?:number; dash?:string; valign?:string;
  textBox?: boolean; wordArtPreset?: string; paragraphs?: ReturnType<typeof textParagraphs>;
  children?: DrawingSourceTree[] };

export function readWorksheetShapeTree(object: Element,lookup?:Lookup,theme?:DrawingTheme,
    parent:Affine=[1,0,0,1,0,0]): DrawingSourceTree {
  const properties = drawingObjectProperties(object);
  const style = child(object, 'grpSpPr') ?? child(object, 'spPr');
  const contents = child(object, 'txBody')??art(art(object,'txSp'),'txBody');
  const local=transform(style);
  const matrix=resolvedTransform(local,parent);
  const resolved=resolveShapeStyle(style,child(object,'style'),theme);
  const paragraphs=contents?textParagraphs(contents,lookup,resolved):undefined;
  const appearance=resolved.finish();
  const adjustments=children(art(art(style,'prstGeom'),'avLst')).flatMap(g=>{
    const name=attr(g,'name'),formula=attr(g,'fmla');
    return g.name.localName==='gd'&&name&&formula?[{name,formula}]:[];
  });
  const preset = attr(art(art(contents,'bodyPr'),'prstTxWarp'),'prst');
  // An explicit empty path list has no painted surface. Keep the object,
  // its anchor and its original visibility for the object pane and editor.
  // A text body, preset, or unfamiliar path payload still needs rendering.
  const paths=art(art(style,'custGeom'),'pathLst');
  const emptyGeometry=object.name.localName==='sp' && !contents && !art(style,'prstGeom') &&
    paths && paths.children.every(n=>n.kind==='text' && !n.value?.trim());
  const textBox = on(attr(child(child(object,'nvSpPr'),'cNvSpPr'),'txBox'));

  return omitUndefined({ id: attr(properties, 'id'), name: attr(properties, 'name'), alt: attr(properties, 'descr'), title: attr(properties, 'title'),
    ...(object.name.localName==='pic'&&{picture:readPictureSettings(object)}),
    ...effects(style),textRotation3d:effects(art(contents,'bodyPr')).rotation3d,
    storage: object.name.localName==='lockedCanvas'?'grpSp':object.name.localName, transform: local, matrix, appearance,
    ...(appearance.effects.length?{effects:appearance.effects}:{}),
    shape: attr(art(style, 'prstGeom'), 'prst'),...(adjustments.length?{adjustments}:{}),
    ...(contents?{body:textBodyStyle(art(contents,'bodyPr'))}:{}),
    ...(art(style,'custGeom') && {custom:readDrawingShapeGeometry(style,100,100)}),
    ...(emptyGeometry && {emptyGeometry:true}),
    ...(on(attr(properties,'hidden')) && {hidden:true}),
    ...(attr(art(contents,'bodyPr'),'vert')==='eaVert' && {vertical:true}),
    valign:attr(art(contents,'bodyPr'),'anchor'),
    lineWidth:appearance.line?.width,
    opacity:appearance.fill?.color?.opacity,
    dash:appearance.line?.dash,
    ...(appearance.line?.tail&&appearance.line.tail.type!=='none'&&
      {marker:appearance.line.head&&appearance.line.head.type!=='none'?'double':'arrow'}),
    fill: appearance.fill?.color?.rgb??fill(style), stroke: appearance.line?.color?.rgb??fill(art(style,'ln')),
    text:paragraphs?.map(p=>p.text).join('\n'),
    ...(textBox ? {textBox:true} : {}), ...(preset ? {wordArtPreset:preset} : {}),
    ...(paragraphs ? {paragraphs} : {}),
    ...(object.name.localName === 'grpSp'||object.name.localName==='lockedCanvas' ? {
      children: children(object).filter(item=>(item.name.namespaceUri===object.name.namespaceUri||drawingml.has(item.name.namespaceUri))
        &&(supported.has(item.name.localName)||item.name.localName==='txSp')).map(n=>readWorksheetShapeTree(n,lookup,theme,matrix)),
    } : {}) });
}
