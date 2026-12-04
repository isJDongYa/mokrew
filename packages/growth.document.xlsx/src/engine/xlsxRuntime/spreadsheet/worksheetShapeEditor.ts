import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { prefix: string; namespace: string };
type QName = ReturnType<typeof ooxmlName>;
type Attribute = { name: QName; value: string };
type Node = {kind:'element'; name:QName; attributes:Attribute[]; children: (Node | {kind:'text'; value:string})[]};
const makeElement = ooxmlElement as unknown as (name:QName, fields: Attribute[], children:Node[]) => Node;
type ShapeEdit = {
    kind: string; name?: unknown; geometry?: unknown; fill?: unknown; stroke?: unknown;
    text?: unknown; color?: unknown; preset?: unknown;
};
const geometries = new Set(['rect','roundRect','ellipse','triangle','diamond','rightArrow']);
const wordArtPresets = new Set(['textArchUp','textArchDown','textWave1']);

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

export function createWorksheetShape(edit: ShapeEdit, id: string, drawing: Name, art: Name) {
    const plain = edit.kind === 'sheet.addShape', wordArt = edit.kind === 'sheet.addWordArt';
    const geometry = plain ? String(edit.geometry ?? 'rect') : 'rect';
    if (!geometries.has(geometry)) throw new TypeError('Choose a supported worksheet shape');
    const preset = String(edit.preset ?? 'textArchUp');
    if (wordArt && !wordArtPresets.has(preset)) throw new TypeError('Choose a supported WordArt preset');
    const text = edit.text === undefined && plain ? '' : edit.text;
    if (typeof text !== 'string' || (!plain && !text.trim()) || text.length > (wordArt ? 160 : 4096)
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
        a('prstGeom',{prst:geometry},[a('avLst')]),
        wordArt ? a('noFill') : solid(edit.fill,plain ? 'BFDBEC' : 'FFFFFF'),
        a('ln',{w:'12700'},[wordArt ? a('noFill') : solid(edit.stroke,plain ? '487991' : '717C86')]),
    ]);
    const children = [xdr('nvSpPr',{},[xdr('cNvPr',{id,name}),xdr('cNvSpPr',plain ? {} : {txBox:'1'})]),style];
    if (text) {
        const properties = wordArt ? a('bodyPr',{wrap:'none',anchor:'ctr',fromWordArt:'1',lIns:'0',tIns:'0',rIns:'0',bIns:'0'},[
            a('prstTxWarp',{prst:preset},[a('avLst')]),a('noAutofit'),
        ]) : a('bodyPr',{wrap:'square',anchor:plain ? 'ctr':'t'},[a('noAutofit')]);
        const paragraphs = text.split(/\r\n?|\n/u).map(line => {
            const style = a('rPr',{sz:wordArt ? '2800':'1350',...(wordArt ? {b:'1'} : {})},[
                solid(edit.color,wordArt ? '125A7C':'243845'),a('latin',{typeface:'Arial'}),
            ]);
            const value = a('t');
            value.children.push({kind:'text',value:line});
            return a('p',{},[a('pPr',{algn:plain||wordArt ? 'ctr':'l'}),a('r',{},[style,value])]);
        });
        children.push(xdr('txBody',{},[properties,a('lstStyle'),...paragraphs]));
    }
    return xdr('sp',{},children);
}
