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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlDraftEntries } from '@mokrew/document/opc/ooxml/index';
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import { OOXML_NAMESPACE, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import { addWordImage, patchWordImageProperties } from './wordDocumentEditor.part07.js';
import { wordNodes } from '../../ast/wordNodes.js';
import { removeRelationshipAndUnusedPart } from './wordDocumentEditor.part08.js';
import { removeWordWatermarkNodes, wordWatermarkNodes } from '../../wordWatermarks.js';
import type { WordWatermarkXmlElement } from '../../wordWatermarks.js';

type Commands = WordCommand<'word.setSectionWatermark'>;
type Options = { type: 'remove' } | { type: 'text'; text: string; color: string; rotation: number; opacity: number }
  | { type: 'picture'; fileName: string; base64: string; mimeType: import('../../wordCommandInputs.js').ImageData['mimeType']; width: number; height: number; opacity: number; washout:boolean };
type StoryContext = WordAstContext;
const raw = (name: string) => ooxmlName('',name,'');
const childElements = (node: WordWatermarkXmlElement): WordWatermarkXmlElement[] =>
  node.children.filter((child): child is WordWatermarkXmlElement => child.kind === 'element');
const within = (node: WordWatermarkXmlElement,name: string): WordWatermarkXmlElement[] =>
  childElements(node).flatMap(child=>child.name.localName===name ? [child] : within(child,name));
const make = (kind: ReturnType<typeof ooxmlName>): WordWatermarkXmlElement =>
  ooxmlElement(kind);

export function wordWatermarkRequest(command: Commands): Options {
  if (command.watermark === 'remove') return {type:'remove'};
  const opacity = command.opacity;
  if (typeof opacity !== 'number' || !Number.isFinite(opacity) || opacity < 1 || opacity > 100) {
    throw new TypeError('DOCX watermark opacity must be 1 to 100 percent');
  }
  if (command.watermark === 'text') {
    const text=typeof command.text==='string' ? command.text.trim() : '';
    const rotation=command.rotation;
    const color=typeof command.color==='string' ? command.color.replace(/^#/u,'') : '';
    if (!text || Array.from(text).length > 90 || /[\u0000-\u001f]/u.test(text)
      || !/^[0-9a-f]{6}$/iu.test(color) || typeof rotation!=='number'
      || !Number.isFinite(rotation) || rotation < -180 || rotation > 180) {
      throw new TypeError('DOCX text watermarks need 1 to 90 characters, an RGB color, and a valid angle');
    }
    return {type:'text',text,color:color.toUpperCase(),rotation,opacity};
  }
  if (command.watermark === 'picture') {
    const {fileName,base64,mimeType,width,height}=command;
    if (typeof fileName!=='string' || typeof base64!=='string' || typeof mimeType!=='string'
      || typeof width!=='number' || typeof height!=='number' || !Number.isFinite(width) || !Number.isFinite(height)
      || width <= 0 || height <= 0 || width > 720 || height > 720) throw new TypeError('Invalid DOCX picture watermark');
    return {type:'picture',fileName,base64,mimeType,width,height,opacity,washout:command.washout===true};
  }
  throw new TypeError('Invalid DOCX watermark operation');
}

function textShape(context: StoryContext, option: Extract<Options,{type:'text'}>): WordWatermarkXmlElement {
  const strict=context.wordNamespace===OOXML_NAMESPACE.strictWordprocessingml;
  const drawing = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const placement = strict ? OOXML_NAMESPACE.strictWordprocessingDrawing : OOXML_NAMESPACE.wordprocessingDrawing;
  const wsh = OOXML_NAMESPACE.wordprocessingShape;
  const wp14=OOXML_NAMESPACE.word2010;
  const mc=OOXML_NAMESPACE.markupCompatibility;
  const width=380, height=100;
  const cx=width*12700, cy=height*12700;
  const glyphUnits = Array.from(option.text).reduce((units,glyph)=>units+(/[\p{Script=Han}\p{Script=Katakana}\p{Script=Hiragana}]/u.test(glyph) ? 1 : .69),0);
  const size=Math.min(44,Math.max(2,Math.trunc(width*.7/glyphUnits)));
  const angle=Math.round((option.rotation + 360) % 360 * 60000);
  const alpha=Math.round(option.opacity*1000);
  const ink=option.color;
  const occupied = new Set(within(context.root,'docPr').map(node=>getOoxmlAttribute(node,'','id')));
  let id=1;
  while (occupied.has(String(id))) id++;
  const {node, declarations}=wordNodes({w:context.wordNamespace,wp:placement,a:drawing,wsh,w14:wp14,mc});
  const text = (value:string) => ({kind:'text' as const,value});
  const align = (axis:string) => node('wp:position'+axis,{relativeFrom:'page'},[node('wp:align',{},[text('center')])]);
  const font = node('w:rPr',{},[
    node('w:rFonts',{'w:ascii':'Arial','w:hAnsi':'Arial'}),node('w:b'),node('w:color',{'w:val':ink}),
    node('w:sz',{'w:val':size*2}),
    node('w14:textFill',{},[node('w14:solidFill',{},[
      node('w14:srgbClr',{'w14:val':ink},[node('w14:alpha',{'w14:val':alpha})]),
    ])]),
  ]);
  const contents = node('w:txbxContent',{},[node('w:p',{},[
    node('w:pPr',{},[node('w:spacing',{'w:before':0,'w:after':0}),node('w:jc',{'w:val':'center'})]),
    node('w:r',{},[font,node('w:t',{'xml:space':'preserve'},[text(option.text)])]),
  ])]);
  const shape = node('wsh:wsp',{},[
    node('wsh:cNvSpPr',{txBox:1}),
    node('wsh:spPr',{},[
      node('a:xfrm',{rot:angle},[node('a:off',{x:0,y:0}),node('a:ext',{cx,cy})]),
      node('a:prstGeom',{prst:'rect'},[node('a:avLst')]),node('a:noFill'),node('a:ln',{},[node('a:noFill')]),
    ]),
    node('wsh:txbx',{},[contents]),
    node('wsh:bodyPr',{anchor:'ctr',wrap:'none',lIns:0,tIns:0,rIns:0,bIns:0}),
  ]);
  const anchor = node('wp:anchor',{distT:0,distB:0,distL:0,distR:0,simplePos:0,relativeHeight:0,
    behindDoc:1,locked:0,layoutInCell:0,allowOverlap:1},[
    node('wp:simplePos',{x:0,y:0}),align('H'),align('V'),node('wp:extent',{cx,cy}),node('wp:wrapNone'),
    node('wp:docPr',{id,name:'MokrewWatermarkText'}),node('wp:cNvGraphicFramePr'),
    node('a:graphic',{},[node('a:graphicData',{uri:wsh},[shape])]),
  ]);
  return node('w:p',{...declarations,'mc:Ignorable':'wsh w14'},[node('w:r',{},[node('w:drawing',{},[anchor])])]);
}

function pictureShape(entries: OoxmlDraftEntries,path: string,context: StoryContext,
  option: Extract<Options,{type:'picture'}>): void {
  const paragraph = addWordImage(entries,path,context,{...option,alt:'Picture watermark'});
  context.root.children.push(paragraph);
  const info=itemAt(within(paragraph,'docPr'), 0);
  setOoxmlAttribute(info,raw('name'),'MokrewWatermarkPicture');
  const drawingId = getOoxmlAttribute(info, '', 'id');
  if (!drawingId) throw new Error('Missing DOCX watermark drawing id');
  patchWordImageProperties(entries,path,context,{
    drawingId, placement:'floating',wrap:'none',behindText:true,
  });
  const anchor=itemAt(within(paragraph,'anchor'), 0);
  for (const name of ['positionH','positionV']) {
    const position=itemAt(within(anchor,name), 0);
    setOoxmlAttribute(position,raw('relativeFrom'),'page');
    const alignment=make(ooxmlName(position.name.prefix,'align',position.name.namespaceUri));
    alignment.children.push({kind:'text',value:'center'});
    position.children=[alignment];
  }
  const image=itemAt(within(paragraph,'blip'), 0);
  const alpha=make(ooxmlName(image.name.prefix,'alphaModFix',image.name.namespaceUri));
  setOoxmlAttribute(alpha,raw('amt'),String(Math.round(option.opacity*1000)));
  image.children.unshift(alpha);
  if (option.washout) {
    const lum=make(ooxmlName(image.name.prefix,'lum',image.name.namespaceUri));
    setOoxmlAttribute(lum,raw('bright'),'70000');
    setOoxmlAttribute(lum,raw('contrast'),'-70000');
    image.children.unshift(lum);
  }
}

export function updateWordHeaderWatermark(entries: OoxmlDraftEntries,path: string,context: StoryContext, option: Options): string[] {
  const marks=wordWatermarkNodes(context.root);
  removeWordWatermarkNodes(context.root,marks);
  if (option.type==='text') context.root.children.push(textShape(context,option));
  else if (option.type==='picture') pictureShape(entries,path,context,option);
  return [...new Set(marks.flatMap(mark=>mark.relationshipId ? [mark.relationshipId] : []))];
}

export function cleanUnusedWatermarkParts(partChanges: OoxmlPartDrafts & { delete(path: string): boolean },path: string,
  root: WordWatermarkXmlElement, relationships: readonly string[]): void {
  if (!relationships.length) return;
  const used=new Set<string>();
  const scan=(node: WordWatermarkXmlElement) => {
    for (const {name,value} of node.attributes) {
      if ([OOXML_NAMESPACE.relationshipAttributes,OOXML_NAMESPACE.strictRelationshipAttributes].some(uri=>uri===name.namespaceUri)) used.add(value);
    }
    childElements(node).forEach(scan);
  };
  scan(root);
  for (const id of relationships) if (!used.has(id)) removeRelationshipAndUnusedPart(partChanges, path, id);
}
