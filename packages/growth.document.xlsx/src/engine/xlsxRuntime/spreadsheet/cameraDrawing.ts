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
import { childOoxmlElements,firstOoxmlElement,getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';

export const cameraExtensionUri = '{84589F7E-364E-4c9e-8A38-B11213B215E9}';

type Worksheet = {name:string;id:string;kind?:string};
type QName = { localName:string; namespaceUri:string };
type Element = { kind:'element'; name:QName; children: unknown[] };

export function readWorksheetCamera(picture:Element) {
    const ns=picture.name.namespaceUri;
    const art=ns===OOXML_NAMESPACE.spreadsheetDrawing ? OOXML_NAMESPACE.drawingml : OOXML_NAMESPACE.strictDrawingml;
    const visual=firstOoxmlElement(picture,ns,'nvPicPr');
    const nonvisual=visual && firstOoxmlElement(visual,ns,'cNvPicPr');
    const extensions=nonvisual && firstOoxmlElement(nonvisual,art,'extLst');
    for (const item of extensions?.children ?? []) {
        if(item.kind!=='element' || item.name.namespaceUri!==art || item.name.localName!=='ext') continue;
        const uri=getOoxmlAttribute(item,'','uri')?.replaceAll(/[{}]/gu,'').toUpperCase();
        if(uri!==cameraExtensionUri.slice(1,-1).toUpperCase()) continue;
        const camera=firstOoxmlElement(item,OOXML_NAMESPACE.drawing2010,'cameraTool');
        // External stores the formula marker in DrawingML but omits it from the
        // matching VML FmlaPict. Keep both original spellings in source XML.
        const source=getOoxmlAttribute(camera,'','cellRange')?.replace(/^=/u,'');
        if (source && (sheetRange(source) || source==='#REF!')) {
            return {source,legacyShapeId:getOoxmlAttribute(camera,'','spid')??'0',...(source==='#REF!' && {broken:true})};
        }
    }
    return undefined;
}

// External wraps the entire anchor, unlike the AlternateContent inside an
// ordinary anchor. Select only the supported first branch. For structural
// writes, never discard a competing choice or a populated fallback.
export function cameraChoice(root:Element,owner:Element,editing=false) {
    const mc=OOXML_NAMESPACE.markupCompatibility;
    if(owner.name.namespaceUri!==mc || owner.name.localName!=='AlternateContent')return;
    const branches=childOoxmlElements(owner,undefined,undefined);
    const [choice,fallback]=branches;
    if(choice?.name.namespaceUri!==mc||choice.name.localName!=='Choice')return;
    const requires=getOoxmlAttribute(choice,'','Requires')?.trim();
    if(!requires||/\s/u.test(requires))return;
    const ns=[choice,owner,root].map(node=>getOoxmlAttribute(node,OOXML_NAMESPACE.xmlns,requires)).find(value=>value!==undefined);
    if(ns!==OOXML_NAMESPACE.drawing2010)return;
    const anchors=childOoxmlElements(choice,undefined,undefined);
    const anchor=anchors[0];
    if(anchors.length!==1||anchor?.name.namespaceUri!==root.name.namespaceUri)return;
    const picture=firstOoxmlElement(anchor,root.name.namespaceUri,'pic');
    if(!picture||!readWorksheetCamera(picture))return;
    if(editing && (branches.length>2 || fallback && (fallback.name.namespaceUri!==mc||
        fallback.name.localName!=='Fallback'||childOoxmlElements(fallback,undefined,undefined).length)))
        throw new Error('照相机存在其他兼容分支，不能安全更改。');
    return {choice,anchor};
}

export function cameraSourceRange(sheets:readonly Worksheet[], destination:Worksheet, value:unknown) {
    if(typeof value!=='string') throw new Error('Enter a local worksheet rectangle for the camera');
    const range=sheetRange(value);
    const sheet=range?.sheet===undefined ? destination : sheets.find(item=>item.name.toLowerCase()===range.sheet?.toLowerCase());
    if(!range || sheet?.kind!=='worksheet') throw new Error('The camera source must be in this workbook');
    const rows=range.end.row-range.start.row+1, columns=range.end.column-range.start.column+1;
    if(rows*columns>4_096) throw new RangeError('The camera selection is limited to 4,096 cells');
    const point=(row:number,column:number)=>'$'+sheetColumn(column)+'$'+row;
    const coordinates=point(range.start.row,range.start.column)+':'+point(range.end.row,range.end.column);
    const qualifier=sheet.id===destination.id ? '' : "'" + sheet.name.replaceAll("'","''") + "'!";
    return {sheet,range,coordinates,source:qualifier+coordinates};
}
