import { firstOoxmlElement,getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';

export const cameraExtensionUri = '{84589F7E-364E-4c9e-8A38-B11213B215E9}';

type Worksheet = {name:string;id:string;kind?:string};
type QName = { localName:string; namespaceUri:string };
type Element = { kind:'element'; name:QName; children: unknown[] };

export function readWorksheetCamera(picture:Element) {
    const ns=picture.name.namespaceUri;
    const art=ns===OOXML_NAMESPACE.spreadsheetDrawing ? OOXML_NAMESPACE.drawingml : OOXML_NAMESPACE.strictDrawingml;
    const nonvisual=firstOoxmlElement(firstOoxmlElement(picture,ns,'nvPicPr'),ns,'cNvPicPr');
    const extensions=firstOoxmlElement(nonvisual,art,'extLst');
    for (const item of (extensions?.children ?? []) as Element[]) {
        if(item.kind!=='element' || item.name.namespaceUri!==art || item.name.localName!=='ext') continue;
        const uri=getOoxmlAttribute(item,'','uri')?.replaceAll(/[{}]/gu,'').toUpperCase();
        if(uri!==cameraExtensionUri.slice(1,-1).toUpperCase()) continue;
        const camera=firstOoxmlElement(item,OOXML_NAMESPACE.drawing2010,'cameraTool');
        const source=getOoxmlAttribute(camera,'','cellRange');
        if(source && sheetRange(source)) return {source,legacyShapeId:getOoxmlAttribute(camera,'','spid')??'0'};
    }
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
