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
import { optionalField } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

export type WordWatermarkXmlElement = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
export type WordWatermarkNode = { host: WordWatermarkXmlElement; owner: WordWatermarkXmlElement; model: WordWatermarkXmlElement;
  variant: 'drawing' | 'vml'; relationshipId?: string };
type Axis = { relative: string; align?: string; offset?: number };
type Watermark = {
  kind: 'text' | 'picture'; text?: string; resourceId?: string; name: string; width: number; height: number;
  opacity: number; washout?:boolean; rotation: number; behind: boolean; bold?: boolean; color?: string; font?: string; fontSize?: number; x: Axis; y: Axis;
};
type Relation = { target: string; targetMode?: string; type: string };

const wordNS = new Set<string>([OOXML_NAMESPACE.wordprocessingml,OOXML_NAMESPACE.strictWordprocessingml]);
const drawingNS = new Set([OOXML_NAMESPACE.wordprocessingDrawing,OOXML_NAMESPACE.strictWordprocessingDrawing]);
const relationNS = new Set<string>([OOXML_NAMESPACE.relationshipAttributes,OOXML_NAMESPACE.strictRelationshipAttributes]);
const standardId = /^(?:MokrewWatermark|PowerPlusWaterMarkObject|WordPictureWatermark)/iu;
const attribute = (node: WordWatermarkXmlElement | undefined, name: string): string | undefined => getOoxmlAttribute(node,'',name);
const children = (node: WordWatermarkXmlElement): WordWatermarkXmlElement[] =>
  node.children.filter((child): child is WordWatermarkXmlElement => child.kind === 'element');
const text = (node: WordWatermarkXmlElement | undefined): string => node?.children.map(child =>
  child.kind === 'element' ? text(child) : child.kind === 'text' || child.kind === 'cdata' ? child.value : '').join('') ?? '';

function descend(node: WordWatermarkXmlElement, name: string, namespaces?: ReadonlySet<string>): WordWatermarkXmlElement[] {
  return children(node).flatMap(child =>
    child.name.localName === name && (!namespaces || namespaces.has(child.name.namespaceUri)) ? [child] : descend(child,name,namespaces));
}
function relationId(node: WordWatermarkXmlElement | undefined): string | undefined {
  return node?.attributes.find(item => relationNS.has(item.name.namespaceUri) && ['embed','id'].includes(item.name.localName))?.value;
}

export function wordWatermarkNodes(root: WordWatermarkXmlElement): WordWatermarkNode[] {
  const found: WordWatermarkNode[] = [];
  const visit = (owner: WordWatermarkXmlElement) => {
    for (const host of children(owner)) {
      if (wordNS.has(host.name.namespaceUri) && host.name.localName === 'drawing') {
        const anchor = descend(host,'anchor',drawingNS)[0];
        const info = anchor && descend(anchor,'docPr',drawingNS)[0];
        if (anchor && standardId.test(attribute(info,'name') ?? '')) {
          found.push({host,owner,model:anchor,variant:'drawing',...optionalField('relationshipId', relationId(descend(anchor,'blip')[0]))});
          continue;
        }
      }
      if (wordNS.has(host.name.namespaceUri) && host.name.localName==='pict') {
        const shape = descend(host,'shape',new Set([OOXML_NAMESPACE.vml])).find(node =>
          standardId.test(attribute(node,'id') ?? '') || standardId.test(attribute(node,'title') ?? ''));
        if (shape) {
          found.push({host,owner,model:shape,variant:'vml',...optionalField('relationshipId', relationId(descend(shape,'imagedata')[0]))});
          continue;
        }
      }
      visit(host);
    }
  };
  visit(root);
  return found;
}

const value = (value: string | undefined) => Number(value) || 0;
const fixed = (value: string | undefined, scale: number) => Number(value) / scale;
const limit = (amount: number,min: number,max: number) => Math.min(max,Math.max(min,amount));
const opacity = (value: string | undefined, fallback: number, unit = 1) => {
  if (!value) return fallback;
  const amount = Number.parseFloat(value);
  if (!Number.isFinite(amount)) return fallback;
  return limit(amount / (value.endsWith('f') ? 65536 : value.endsWith('%') ? 100 : unit),0,1);
};
const length = (value: string | undefined) => {
  const measure=/^(-?(?:\d+\.?\d*|\.\d+))(pt|in|cm|mm|px)?$/iu.exec(value ?? '');
  const factor: Record<string,number> = {pt:1,in:72,cm:72/2.54,mm:72/25.4,px:.75};
  return measure ? Number(measure[1]) * (factor[measure[2]?.toLowerCase() ?? "pt"] ?? 1) : undefined;
};
function vmlStyles(value: string | undefined): Map<string,string> {
  return new Map((value ?? '').split(';').flatMap(item => {
    const at=item.indexOf(':');
    return at > 0 ? [[item.slice(0,at).trim().toLowerCase(),item.slice(at+1).trim()]] : [];
  }));
}

function drawingMark(mark: WordWatermarkNode): Omit<Watermark,'kind'|'resourceId'> {
  const anchor = mark.model;
  const extent=descend(anchor,'extent',drawingNS)[0];
  const info=descend(anchor,'docPr',drawingNS)[0];
  const transform = descend(anchor,'xfrm')[0];
  const rotation=fixed(attribute(transform,'rot'),60000) || 0;
  const content = descend(anchor,'txbxContent',wordNS)[0];
  const writes=content ? descend(content,'t',wordNS).map(text).join('') : '';
  const ink = content ? descend(content,'color',wordNS)[0] : undefined;
  const font = content ? descend(content,'rFonts',wordNS)[0] : undefined;
  const size = content ? descend(content,'sz',wordNS)[0] : undefined;
  const lum=descend(anchor,'lum')[0];
  const filter = descend(anchor,'alphaModFix')[0] ?? descend(anchor,'alpha')[0];
  const axis = (name: 'positionH'|'positionV'): Axis => {
    const item = descend(anchor,name,drawingNS)[0];
    const align = item && text(descend(item,'align',drawingNS)[0]);
    const offset = item && text(descend(item,'posOffset',drawingNS)[0]);
    return {relative:attribute(item,'relativeFrom') || 'page', ...(align ? {align} : offset
      ? {offset:fixed(offset,12700)} : {align:'center'})};
  };
  return {
    text:writes, name:attribute(info,'name') ?? 'Drawing watermark',
    width:fixed(attribute(extent,'cx'),12700) || 360, height:fixed(attribute(extent,'cy'),12700) || 105,
    ...(lum && attribute(lum,'bright')==='70000' && attribute(lum,'contrast')==='-70000'?{washout:true}:{}),
    opacity:opacity(filter && (attribute(filter,'amt') ?? getOoxmlAttribute(filter,undefined,'val')), mark.relationshipId ? .27 : .2,100000),
    rotation:rotation > 180 ? rotation - 360 : rotation,
    ...optionalField('color', ink && getOoxmlAttribute(ink,ink.name.namespaceUri,'val')),
    ...optionalField('font', font && getOoxmlAttribute(font,font.name.namespaceUri,'ascii')),
    ...optionalField('fontSize', size && fixed(getOoxmlAttribute(size,size.name.namespaceUri,'val'),2)),
    bold:Boolean(content && descend(content,'b',wordNS).length),
    behind:['1','true','on'].includes(attribute(anchor,'behindDoc') ?? ''),
    x:axis('positionH'), y:axis('positionV'),
  };
}

function vmlMark(mark: WordWatermarkNode): Omit<Watermark,'kind'|'resourceId'> {
  const shape=mark.model;
  const style=vmlStyles(attribute(shape,'style'));
  const fill=descend(shape,'fill')[0];
  const label=descend(shape,'textpath')[0];
  const font=vmlStyles(attribute(label,'style'));
  const axis=(direction:'horizontal'|'vertical', side:'left'|'top'): Axis => {
    const align=style.get('mso-position-'+direction);
    const offset=length(style.get('margin-'+side) ?? style.get(side));
    return {relative:style.get('mso-position-'+direction+'-relative') ?? 'page',
      ...(align && align !== 'absolute' ? {align} : offset === undefined ? {align:'center'} : {offset}) };
  };
  return { ...optionalField('text', attribute(label,'string')), name:attribute(shape,'id') ?? 'Legacy watermark',
    width:length(style.get('width')) ?? 380, height:length(style.get('height')) ?? 112,
    rotation:value(style.get('rotation')), opacity:opacity(attribute(fill,'opacity') ?? style.get('opacity'),.23),
    ...optionalField('color', attribute(shape,'fillcolor') ?? attribute(fill,'color')),
    ...optionalField('font', font.get('font-family')?.replace(/^['"]|['"]$/gu,'')),
    ...optionalField('fontSize', length(font.get('font-size'))), bold:font.get('font-weight')==='bold', behind:value(style.get('z-index'))<=0, x:axis('horizontal','left'), y:axis('vertical','top') };
}

export function readWordWatermarks(nodes: readonly WordWatermarkNode[], relations: ReadonlyMap<string,Relation>,
  addResource: (part: string) => string | undefined): Watermark[] {
  return nodes.flatMap<Watermark>(node => {
    const mark=node.variant==='drawing' ? drawingMark(node) : vmlMark(node);
    const relation=node.relationshipId && relations.get(node.relationshipId);
    if (relation && relation.targetMode!=='External' && relation.type.endsWith('/image')) {
      const resourceId=addResource(relation.target);
      return resourceId ? [{...mark,kind:'picture',resourceId}] : [];
    }
    return mark.text?.trim() ? [{...mark,kind:'text'}] : [];
  });
}

export function removeWordWatermarkNodes(root: WordWatermarkXmlElement,nodes: readonly WordWatermarkNode[]): void {
  if (!nodes.length) return;
  const removed=new Set(nodes.map(node=>node.host));
  const changed = (element: WordWatermarkXmlElement): boolean => {
    let pruned=false;
    element.children=element.children.filter(child=>{
      if (child.kind!=='element') return true;
      if (removed.has(child)) { pruned=true; return false }
      if (!changed(child)) return true;
      pruned=true;
      const body=children(child);
      if (wordNS.has(child.name.namespaceUri)) {
        if (child.name.localName==='r' && body.every(item=>wordNS.has(item.name.namespaceUri)&&item.name.localName==='rPr')) return false;
        if (child.name.localName==='p' && body.every(item=>wordNS.has(item.name.namespaceUri)&&item.name.localName==='pPr')) return false;
      }
      if (child.name.namespaceUri===OOXML_NAMESPACE.markupCompatibility
        && ['AlternateContent','Choice','Fallback'].includes(child.name.localName) && !body.length) return false;
      return true;
    });
    return pruned;
  };
  changed(root);
}
