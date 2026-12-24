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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { wordShapeTextNode } from './shapeLabel.js';
import { wordPartNamespaces } from './wordMarkup.js';
import type { NativeElement as Element } from './wordNodes.js';
import type { DocxXmlPart } from './xmlPart.js';

type Decision = {selected:number|'fallback'|null; choices:readonly {requires:readonly {namespace:string | undefined}[]}[]};
const elements:(node:Element, uri?:string, local?:string)=>Element[] = childOoxmlElements;
function only(node:Element|undefined, uri:string, local?:string) {
  if (!node) return;
  const [item,extra] = elements(node);
  if (item && !extra && item.name.namespaceUri===uri && (!local || item.name.localName===local)) return item;
  return undefined;
}

// Restrict edits to a single direct shape, outside nested choices and opaque wrappers.
function activeGraphic(choice:Element) {
  const drawing = elements(choice)[0];
  const w = drawing?.name.namespaceUri;
  if (w!==ns.wordprocessingml && w!==ns.strictWordprocessingml || !only(choice,w,'drawing')) return;
  const wp = w===ns.wordprocessingml ? ns.wordprocessingDrawing : ns.strictWordprocessingDrawing;
  const a = w===ns.wordprocessingml ? ns.drawingml : ns.strictDrawingml;
  const anchor = only(drawing,wp);
  if (!anchor || !['anchor','inline'].includes(anchor.name.localName)) return;
  const [graphic,extra] = elements(anchor,a,'graphic');
  const data = only(graphic,a,'graphicData');
  if (extra || !data) return;
  return {anchor,data,w,wp,a};
}

function activeShape(active:NonNullable<ReturnType<typeof activeGraphic>>) {
  const {data,w,a}=active;
  const shape=only(data,ns.wordprocessingShape,'wsp');
  if (!shape || getOoxmlAttribute(data,'','uri')!==ns.wordprocessingShape) return;
  return {shape,w,a};
}

// Record the exact active attribute, never an id found by searching the
// whole wrapper. An inactive choice may also reference that same payload.
function activeInk(active:NonNullable<ReturnType<typeof activeGraphic>>, ink:WeakMap<object,string>) {
  const {anchor,data,wp}=active;
  if (getOoxmlAttribute(data,'','uri')!=='http://schemas.microsoft.com/office/word/2010/wordprocessingInk') return;
  const content=only(data,ns.word2010,'contentPart');
  const [identity,duplicate]=elements(anchor,wp,'docPr');
  const drawingId=getOoxmlAttribute(identity,'','id');
  if (!content || !drawingId || duplicate) return;
  const [link,other]=content.attributes.filter(attr=>attr.name.localName==='id' &&
    (attr.name.namespaceUri===ns.relationshipAttributes || attr.name.namespaceUri===ns.strictRelationshipAttributes));
  if (link && !other) ink.set(link,drawingId);
}

function simpleLineFill(node: Element, a: string) {
  if (node.attributes.length) return false;
  const whitespace = (child: Element['children'][number]) =>
    child.kind === 'text' && /^[\t\n\r ]*$/u.test(child.value);
  if (node.name.localName === 'noFill') return node.children.every(whitespace);
  if (node.name.localName !== 'solidFill') return false;
  const color = only(node, a, 'srgbClr');
  if (!color || color.attributes.length !== 1 || !color.children.every(whitespace)
    || !node.children.every(child => child === color || whitespace(child))) return false;
  const rgb = getOoxmlAttribute(color, '', 'val');
  return rgb !== undefined && /^[0-9a-f]{6}$/iu.test(rgb);
}

// Skip only the width and simple fill managed by setWordShapeOutline. An
// inherited outline and a new line containing only these fields must compare
// equal. Keep custom effects, markers, dash patterns and other markup pinned.
function projectOutline(shape: Element, a: string, projected: WeakMap<object, object>) {
  const [properties, extra] = elements(shape, ns.wordprocessingShape, 'spPr');
  if (!properties || extra) return;
  const [line, duplicate] = elements(properties, a, 'ln');
  if (!line || duplicate) return;

  const attributes = line.attributes.filter(attr => attr.name.namespaceUri || attr.name.localName !== 'w'
    || !/^\d+$/u.test(attr.value) || Number(attr.value) > 1584 * 12700);
  const fills = elements(line, a).filter(node =>
    ['noFill', 'solidFill', 'gradFill', 'pattFill'].includes(node.name.localName));
  const fill = fills.length === 1 && fills[0] && simpleLineFill(fills[0], a) ? fills[0] : undefined;
  const children = fill ? line.children.filter(child => child !== fill) : line.children;
  if (attributes.length || children.length) {
    projected.set(line, { ...line, attributes, children });
  } else {
    projected.set(properties, { ...properties, children: properties.children.filter(child => child !== line) });
  }
}

function simpleLabel(shape:Element,w:string) {
  const [story,other] = elements(shape,ns.wordprocessingShape,'txbx');
  const paragraph = only(only(story,w,'txbxContent'),w,'p');
  const label = wordShapeTextNode(shape);
  if (other || !paragraph || !label || label.children.length!==1 || label.children[0]?.kind!=='text') return;
  return {paragraph,label};
}

// A mixed AlternateContent also protects the complete inactive branches. For
// a recognized active shape retain the entire wrapper, the label's formatting,
// unknown attributes, identity and relationships. Only its text, preservation
// of spaces and native text revision are managed by the label editor.
export function labelProjection(part:DocxXmlPart, protectedChoices:ReadonlySet<object>, ink:WeakMap<object,string>) {
  const projected = new WeakMap<object,object>();
  try {
    // Use the full reader profile. An earlier choice requiring an optional
    // codec makes selection uncertain, so leave the whole alternative pinned.
    processMarkupCompatibility(part.tree,wordPartNamespaces(),{validateOrder:true,
      onAlternate({selected,choices}:Decision, node:Element) {
        if (!protectedChoices.has(node)) return;
        projected.set(node,{...node,requirements:choices.map(choice=>choice.requires)});
        if (typeof selected!=='number') return;
        const required = choices[selected]?.requires;
        const choice = elements(node,ns.markupCompatibility,'Choice')[selected];
        if (!choice || required?.length!==1) return;
        const graphic=activeGraphic(choice);
        if (!graphic) return;
        if (required[0]?.namespace===ns.word2010) return activeInk(graphic,ink);
        if (required[0]?.namespace!==ns.wordprocessingShape) return;
        const active = activeShape(graphic);
        if (!active) return;
        projectOutline(active.shape,active.a,projected);
        const slot = simpleLabel(active.shape,active.w);
        if (!slot) return;
        const {label,paragraph} = slot;
        projected.set(label,{...label,children:[],attributes:label.attributes.filter(a=>
          a.name.namespaceUri!==ns.xml || a.name.localName!=='space' || a.value!=='preserve')});
        if (getOoxmlAttribute(paragraph,ns.word2010,'paraId')) {
          for (const a of paragraph.attributes) if (a.name.namespaceUri===ns.word2010 &&
            a.name.localName==='textId' && /^[0-9a-f]{8}$/iu.test(a.value)) projected.set(a,{...a,value:''});
        }
      },
    });
    return projected;
  } catch {
    // A malformed or unsupported part is still retained verbatim.
    return;
  }
}
