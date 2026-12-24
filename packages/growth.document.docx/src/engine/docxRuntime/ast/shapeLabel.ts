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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { isDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { hasDrawingShapePreset } from '@mokrew/document/drawing/shape-geometry-core';
import type { NativeElement as Element } from './wordNodes.js';

type Shape = {name:{namespaceUri:string}; children:readonly unknown[]};
const wsh = ns.wordprocessingShape;
const word = new Set<string>([ns.wordprocessingml,ns.strictWordprocessingml]);
const drawing = new Set<string>([ns.drawingml,ns.strictDrawingml]);
const namespace = (node:Element, families:ReadonlySet<string>) => families.has(node.name.namespaceUri);
const children = (node?:Element, name?:string):Element[] => node ? childOoxmlElements(node,undefined,name) : [];
const pick = (node:Element|undefined, families:ReadonlySet<string>, name:string) =>
    children(node,name).find(item=>namespace(item,families));
const wsp = (node:Shape, name:string):Element|undefined => childOoxmlElements(node,wsh,name)[0] as Element;
const prop = (node:Element|undefined, key:string) => getOoxmlAttribute(node,undefined,key);

// Leave linked stories, rich paragraphs and text-box shapes with the story editor.
export function wordShapeTextNode(shape:Shape) {
    if (shape?.name.namespaceUri !== wsh || wsp(shape,'linkedTxbx') || prop(wsp(shape,'txbx'),'id') !== undefined) return;
    const [properties, duplicate] = childOoxmlElements(shape, wsh, 'cNvSpPr');
    if (!properties || duplicate) return;
    // CT_NonVisualDrawingShapeProps defaults txBox to false. Only infer a
    // label from a known preset when the document omits the flag.
    const box = prop(properties,'txBox');
    if (box === undefined) {
        const preset = prop(pick(wsp(shape,'spPr'),drawing,'prstGeom'),'prst');
        if (!preset || !hasDrawingShapePreset(preset) || isDrawingLinePreset(preset)) return;
    } else if (!['0','false'].includes(box)) return;
    const body = wsp(shape,'bodyPr');
    if (prop(body,'anchor') !== 'ctr' || (prop(body,'vert') ?? 'horz') !== 'horz' || pick(body,drawing,'prstTxWarp')) return;
    const paragraph = pick(pick(wsp(shape,'txbx'),word,'txbxContent'),word,'p');
    const style = pick(paragraph,word,'pPr');
    if (prop(pick(style,word,'jc'),'val') !== 'center' || pick(style,word,'numPr')) return;
    return singleTextNode(shape);
}

export function singleTextNode(shape:Shape) {
    const initial = wsp(shape, 'txbx');
    const contents = pick(initial, word, 'txbxContent');
    const items = children(contents);
    if (items.length !== 1 || !items[0] || !namespace(items[0], word) || items[0].name.localName !== 'p') return undefined;
    const p = children(items[0]);
    const [run, extra] = p.filter(item => item.name.localName === 'r' && namespace(item, word));
    if (!run || extra || p.some(item => item !== run && (!namespace(item, word) || item.name.localName !== 'pPr'))) return undefined;
    const runChildren = children(run);
    const [stringNode, extraText] = runChildren.filter(item => item.name.localName === 't' && namespace(item, word));
    return stringNode && !extraText && runChildren.every(item =>
        item === stringNode || namespace(item, word) && item.name.localName === 'rPr') ? stringNode : undefined;
}
