import { readDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Element = { kind: 'element'; name: { namespaceUri: string; localName: string }; children: { kind: string; value?: string }[] };
const supported = new Set(['sp', 'cxnSp', 'pic', 'graphicFrame', 'grpSp']);
const drawingml = new Set(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main']);
const ratio = 9525;

function children(owner: Element | undefined, namespace?: string, local?: string): Element[] {
  return owner ? childOoxmlElements(owner, namespace, local) as Element[] : [];
}
function child(owner: Element | undefined, local: string): Element | undefined {
  return owner && firstOoxmlElement(owner, owner.name.namespaceUri, local) as Element | undefined;
}
function art(owner: Element | undefined, local: string) {
  return children(owner).find(child => child.name.localName === local && drawingml.has(child.name.namespaceUri));
}
function attr(owner: Element | undefined, key: string): string | undefined { return getOoxmlAttribute(owner, '', key) }
function integer(value: string | undefined) {
  if (value === undefined || !/^[+-]?\d+$/u.test(value)) return;
  const number = Number(value);
  if (Number.isSafeInteger(number)) return number;
}
function text(element?: Element) { return element?.children.map(child => child.kind === 'text' ? child.value : '').join('') }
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

export function readWorksheetAnchorSource(anchor: Element) {
  const name = anchor.name.localName;
  const declared = attr(anchor, 'editAs');
  const editAs = declared === 'oneCell' || declared === 'absolute' || declared === 'twoCell' ? declared
    : name === 'absoluteAnchor' ? 'absolute' : name === 'oneCellAnchor' ? 'oneCell' : 'twoCell';
  const marker = (local: string) => {
    const target = child(anchor, local);
    if (!target) return;
    return { row: integer(text(child(target, 'row'))), column: integer(text(child(target, 'col'))),
      rowOffsetEmu: integer(text(child(target, 'rowOff'))), columnOffsetEmu: integer(text(child(target, 'colOff'))) };
  };
  const position = child(anchor, 'pos'), extent = child(anchor, 'ext'), client = child(anchor, 'clientData');
  return { editAs, moveWithCells: editAs !== 'absolute', resizeWithCells: editAs === 'twoCell', from: marker('from'), to: marker('to'),
    xEmu: integer(attr(position, 'x')), yEmu: integer(attr(position, 'y')),
    widthEmu: integer(attr(extent, 'cx')), heightEmu: integer(attr(extent, 'cy')),
    locksWithSheet: attr(client, 'fLocksWithSheet') === undefined || on(attr(client, 'fLocksWithSheet')),
    printsWithSheet: attr(client, 'fPrintsWithSheet') === undefined || on(attr(client, 'fPrintsWithSheet')) };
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
  const original = { x: integer(attr(offset, 'x')), y: integer(attr(offset, 'y')), width: integer(attr(extent, 'cx')),
    height: integer(attr(extent, 'cy')), childX: integer(attr(childOffset, 'x')), childY: integer(attr(childOffset, 'y')),
    childWidth: integer(attr(childExtent, 'cx')), childHeight: integer(attr(childExtent, 'cy')), rotation: integer(attr(xfrm, 'rot')) };
  return { ...Object.fromEntries(Object.entries(original).map(([key, value]) => [key, key === 'rotation' ? (value ?? 0) / 60000 : emu(value)])),
    flipX: on(attr(xfrm, 'flipH')), flipY: on(attr(xfrm, 'flipV')), emu: original };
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
}
export function textParagraphs(contents: Element,lookup?:Lookup) {
  return children(contents).filter(item => item.name.localName === 'p' && drawingml.has(item.name.namespaceUri)).map(part => {
    const runs = children(part,part.name.namespaceUri).flatMap(item => {
      if (item.name.localName === 'br') return [{ text:'\n' }];
      if (!['r','fld'].includes(item.name.localName)) return [];
      const value = text(art(item,'t'));
      const properties = art(item,'rPr');
      const size = integer(attr(properties,'sz'));
      const paint=paintSource(properties,lookup);
      return [{...effects(properties),...(paint?{paint}:{}),text:value ?? '', fontFamily:attr(art(properties,'latin'),'typeface'),
        fontSize:size === undefined ? undefined : size / 100, color:fill(properties),
        bold:on(attr(properties,'b')), italic:on(attr(properties,'i')),
        underline:['sng','dbl'].includes(attr(properties,'u')??''),strike:['sngStrike','dblStrike'].includes(attr(properties,'strike')??''),
        outline:fill(art(properties,'ln')),outlineWidth:emu(integer(attr(art(properties,'ln'),'w'))),
        outlineDash:attr(art(art(properties,'ln'),'prstDash'),'val') }];
    });
    return { text:runs.map(run=>run.text).join(''), alignment:attr(art(part,'pPr'),'algn'),indent:emu(integer(attr(art(part,'pPr'),'marL'))), runs };
  });
}

export type DrawingSourceTree = { id?: string; name?: string; alt?: string; title?: string; storage: string;
  transform?: ReturnType<typeof transform>; shape?: string; fill?: string; stroke?: string; text?: string;
  custom?:ReturnType<typeof readDrawingShapeGeometry>;marker?:string;vertical?:boolean; hidden?:boolean;
  effects?:ReturnType<typeof effects>['effects'];rotation3d?:string;textRotation3d?:string;
  lineWidth?:number; opacity?:number; dash?:string; valign?:string;
  textBox?: boolean; wordArtPreset?: string; paragraphs?: ReturnType<typeof textParagraphs>;
  children?: DrawingSourceTree[] };

export function readWorksheetShapeTree(object: Element,lookup?:Lookup): DrawingSourceTree {
  const properties = drawingObjectProperties(object);
  const style = child(object, 'grpSpPr') ?? child(object, 'spPr');
  const contents = child(object, 'txBody');
  const preset = attr(art(art(contents,'bodyPr'),'prstTxWarp'),'prst');
  const textBox = on(attr(child(child(object,'nvSpPr'),'cNvSpPr'),'txBox'));

  return { id: attr(properties, 'id'), name: attr(properties, 'name'), alt: attr(properties, 'descr'), title: attr(properties, 'title'),
    ...effects(style),textRotation3d:effects(art(contents,'bodyPr')).rotation3d,
    storage: object.name.localName, transform: transform(style), shape: attr(art(style, 'prstGeom'), 'prst'),
    ...(art(style,'custGeom') && {custom:readDrawingShapeGeometry(style,100,100)}),
    ...(on(attr(properties,'hidden')) && {hidden:true}),
    ...(attr(art(contents,'bodyPr'),'vert')==='eaVert' && {vertical:true}),
    valign:attr(art(contents,'bodyPr'),'anchor'),
    lineWidth:emu(integer(attr(art(style,'ln'),'w'))),
    opacity:integer(attr(art(art(art(style,'solidFill'),'srgbClr'),'alpha'),'val')),
    dash:attr(art(art(style,'ln'),'prstDash'),'val'),
    ...(art(art(style,'ln'),'tailEnd') && {marker:art(art(style,'ln'),'headEnd')?'double':'arrow'}),
    fill: fill(style), stroke: fill(art(style, 'ln')),
    text: contents && [...drawingml].flatMap(namespace => findOoxmlElements(contents, namespace, 't') as Element[]).map(text).join(''),
    ...(textBox ? {textBox:true} : {}), ...(preset ? {wordArtPreset:preset} : {}),
    ...(contents ? {paragraphs:textParagraphs(contents,lookup)} : {}),
    ...(object.name.localName === 'grpSp' ? {
      children: children(object, object.name.namespaceUri).filter(item => supported.has(item.name.localName)).map(n=>readWorksheetShapeTree(n,lookup)),
    } : {}) };
}
