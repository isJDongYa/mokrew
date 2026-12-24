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
import { freePaths, worksheetShapePresets, worksheetWordArt } from '@mokrew/xlsx-shared/worksheet-shapes';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { prefix: string; namespace: string };
import type {OoxmlXmlElement as Node} from '@mokrew/document/opc/ooxml/index';
import { isList } from './array.js';
const makeElement = ooxmlElement;
type ShapeEdit = {
    flipH?: boolean; flipV?: boolean;
    kind: string; name?: unknown; geometry?: unknown; fill?: unknown; stroke?: unknown;
    text?: unknown; color?: unknown; preset?: unknown; marker?:unknown; points?:unknown; vertical?:boolean;
};
const wordArtPresets = new Set(worksheetWordArt);

export function createShapeGeometry(prefix:string,namespace:string,geometry:string,points?:unknown) {
    const a=(key:string,values:Record<string,string>={},children:Node[]=[])=>makeElement(ooxmlName(prefix,key,namespace),
        Object.entries(values).map(([k,v])=>({name:ooxmlName('',k,''),value:v})),children);
    if (!worksheetShapePresets.has(geometry)) throw new TypeError('Choose a supported worksheet shape');
    if (!Object.hasOwn(freePaths,geometry)) return a('prstGeom',{prst:geometry},[a('avLst')]);
    const vertices=points??freePaths[geometry];
    if (!isList(vertices) || vertices.length<2 || vertices.length>1024) throw new Error('Invalid number of vertices');
    const commands=vertices.map((pt,i)=>{
        if (!pt || typeof pt!=='object' || !('x' in pt) || !('y' in pt) || typeof pt.x!=='number' || typeof pt.y!=='number' || ![pt.x,pt.y].every(n=>Number.isFinite(n)&&n>=0&&n<=100)) throw new Error('Invalid shape vertex');
        return a(i?'lnTo':'moveTo',{},[a('pt',{x:String(Math.round(pt.x*100)),y:String(Math.round(pt.y*100))})]);
    });
    if (geometry==='curve' && commands.length===4) commands.splice(1,3,a('cubicBezTo',{},commands.slice(1).flatMap(c=>c.children.filter(child=>child.kind==='element'))));
    if (geometry==='freeform') commands.push(a('close'));
    return a('custGeom',{},[a('avLst'),a('gdLst'),a('ahLst'),a('cxnLst'),a('rect',{l:'l',t:'t',r:'r',b:'b'}),
        a('pathLst',{},[a('path',{w:'10000',h:'10000',fill:geometry==='freeform'?'norm':'none'},commands)])]);
}

function color(value: unknown, fallback: string): string {
    const rgb = typeof value === 'string' ? value.replace(/^#/u,'') : fallback;
    if (!/^[0-9a-f]{6}$/iu.test(rgb)) throw new TypeError('The drawing color must contain six hexadecimal digits');
    return rgb.toUpperCase();
}
function title(value: unknown, fallback: string): string {
    if (value === undefined) return fallback;
    if (typeof value !== 'string' || !value.trim() || value.length > 255 || /[\x00-\x1f]/u.test(value)) {
        throw new TypeError('Enter a valid worksheet drawing name');
    }
    return value.trim();
}

export function createWorksheetShape(edit: ShapeEdit, id: string, drawing: Name, art: Name, caption?:'legend'|'label') {
    const box=edit.geometry==='textBox'||edit.geometry==='verticalTextBox';
    const connector=/^(?:straight|curved|bent)Connector/u.test(String(edit.geometry));
    const plain = edit.kind === 'sheet.addShape'&&!box, wordArt = edit.kind === 'sheet.addWordArt';
    const geometry = plain ? String(edit.geometry ?? 'rect') : 'rect';
    if (edit.marker!==undefined && !['line','arrow','double'].includes(String(edit.marker))) throw new TypeError('Invalid connector marker');
    const preset = String(edit.preset ?? 'textArchUp');
    if (wordArt && !wordArtPresets.has(preset)) throw new TypeError('Choose a supported WordArt preset');
    const text = edit.text === undefined && (plain||box) ? '' : edit.text;
    if (typeof text !== 'string' || (!plain && !box && !text.trim()) || text.length > (wordArt ? 160 : 4096)
        || /[\x00-\x08\x0B\x0C\x0E-\x1F]/u.test(text) || wordArt && /[\r\n\t]/u.test(text)) {
        throw new TypeError(wordArt ? 'Enter one line of WordArt text' : 'Enter valid worksheet drawing text');
    }
    const name = title(edit.name,(plain ? 'Shape ' : wordArt ? 'WordArt ' : 'Text Box ') + id);
    const make = ({prefix,namespace}: Name) =>
        (name: string, fields: Record<string,string> = {}, children: Node[] = []) =>
            makeElement(ooxmlName(prefix,name,namespace),Object.entries(fields).map(([name,value])=>({name:ooxmlName('',name,''),value})),children);
    const xdr = make(drawing), a = make(art);
    const solid = (value: unknown, fallback: string) => a('solidFill',{},[a('srgbClr',{val:color(value,fallback)})]);
    const style = xdr('spPr',{},[
        ...(connector && (edit.flipH||edit.flipV) ? [a('xfrm',{flipH:edit.flipH?'1':'0',flipV:edit.flipV?'1':'0'})] : []),
        createShapeGeometry(art.prefix,art.namespace,geometry,edit.points),
        wordArt || connector || geometry==='curve' || geometry==='scribble' ? a('noFill') : solid(edit.fill,plain ? 'BFDBEC' : 'FFFFFF'),
        a('ln',{w:'12700'},[wordArt ? a('noFill') : solid(edit.stroke,plain ? '487991' : '717C86'),
            ...(edit.marker==='double'?[a('headEnd',{type:'triangle'})]:[]),
            ...(edit.marker==='double'||edit.marker==='arrow'?[a('tailEnd',{type:'triangle'})]:[])]),
    ]);
    const children = [xdr('nvSpPr',{},[xdr('cNvPr',{id,name}),xdr('cNvSpPr',plain ? {} : {txBox:'1'})]),style];
    if (connector) return xdr('cxnSp',{},[xdr('nvCxnSpPr',{},[xdr('cNvPr',{id,name}),xdr('cNvCxnSpPr')]),style]);
    if (text || box) {
        const properties = wordArt ? a('bodyPr',{wrap:'none',anchor:'ctr',fromWordArt:'1',lIns:'0',tIns:'0',rIns:'0',bIns:'0'},[
            a('prstTxWarp',{prst:preset},[a('avLst')]),a('noAutofit'),
        ]) : a('bodyPr',{wrap:'square',anchor:plain && caption!=='legend' ? 'ctr':'t',...((edit.vertical || edit.geometry==='verticalTextBox')?{vert:'eaVert'}:{})},[a('noAutofit')]);
        const paragraphs = text.split(/\r\n?|\n/u).map(line => {
            const style = a('rPr',{sz:wordArt ? '2800':'1350',...(wordArt ? {b:'1'} : {})},[
                solid(edit.color,wordArt ? '125A7C':'243845'),a('latin',{typeface:'Arial'}),
            ]);
            const value = a('t');
            value.children.push({kind:'text',value:line});
            return a('p',{},[a('pPr',{algn:(plain && !caption)||wordArt ? 'ctr':'l'}),a('r',{},[style,value])]);
        });
        children.push(xdr('txBody',{},[properties,a('lstStyle'),...paragraphs]));
    }
    return xdr('sp',{},children);
}
