import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { cffFontForDefinition, trueTypeFontForDefinition } from './pdfEmbeddedFonts.js';
import { descendantFontForFont, pdfFontDescriptorForFont } from './pdfFontDescriptors.js';
import { glyphNameToUnicode, parsePdfToUnicodeCMap } from './pdfTextEncoding.js';

const latin=(value:string|undefined)=>value && /\p{Script=Latin}/u.test(value);
type Source='char-proc'|'sfnt'|'cid-cmap';
type Repertoire={source:Source; character:string; glyph:number|string};
type Problem={field:string;reason:string};
const ranges=[[65,90],[97,122],[0xc0,0x24f],[0x1e00,0x1eff],[0x2c60,0x2c7f],
    [0xa720,0xa7ff],[0xab30,0xab6f],[0xfb00,0xfb06],[0xff21,0xff5a]] as const;

// Use the actual font program and the PDF mapping. A declared font name,
// a script hint or a fallback font is not evidence of a Latin glyph.
function latinGlyph(model:PdfDocumentModel,font:any,role:string):Repertoire|undefined {
    const resolve=(v:any)=>model.resolve(v);
    if (role==='Type3') {
        const names=resolve((resolve(font.entries.Encoding) as { entries: Record<string, any> })?.entries?.Differences);
        const procs=resolve(font.entries.CharProcs);
        if (!Array.isArray(names) || !isPdfDict(procs)) return;
        for (const value of names) {
            const glyph=(resolve(value) as { value: any })?.value;
            if (typeof glyph!=='string') continue;
            const character=glyphNameToUnicode(glyph);
            if (character && latin(character) && isPdfStream(resolve(procs.entries[glyph])))
                return {character,glyph,source:'char-proc'};
        }
    } else if (role==='TrueType' || role==='CIDFontType2') {
        const sfnt=trueTypeFontForDefinition(model.objects,font);
        if (!sfnt) return;
        for (const [first,last] of ranges) for (let point:number=first;point<=last;point++) {
            const glyph=sfnt.glyphIndexForCodePoint(point);
            if (glyph!>0 && latin(String.fromCodePoint(point))) return {character:String.fromCodePoint(point),glyph:glyph!,source:'sfnt'};
        }
    } else if (role==='CIDFontType0') {
        if (!['Identity-H','Identity-V'].includes((resolve(font.entries.Encoding) as { value: any })?.value)) return;
        const cff=cffFontForDefinition(model.objects,font);
        const cmap=parsePdfToUnicodeCMap(resolve(font.entries.ToUnicode) as Parameters<typeof parsePdfToUnicodeCMap>[0],model.objects);
        if (!cff || !cmap) return;
        for (let cid=0;cid<=0xffff;cid++) {
            const character=cmap.get(cid.toString(16).padStart(4,'0').toUpperCase());
            if (!latin(character)) continue;
            const glyph=cff.lookupCollectionCid!(cid);
            if (glyph>0 && cff.glyphPath(glyph)?.length) return {character,glyph,source:'cid-cmap'};
        }
    }
}

export function inspectPdfFontFields(model:PdfDocumentModel,fontRef:unknown) {
    const read=(v:unknown)=>model.resolve(v);
    const font=read(fontRef);
    if (!isPdfDict(font) || (read(font.entries.Type) as { value: any })?.value!=='Font') throw new TypeError('Expected a PDF font');
    const owner=descendantFontForFont(model.objects,font)??font;
    const role=(read(owner.entries.Subtype) as { value: any })?.value;
    const descriptor=pdfFontDescriptorForFont(model.objects,font);
    const fields=descriptor?.entries??{};
    const version=Number(effectivePdfVersion(model));
    const issues:Problem[]=[];
    const fail=(field:string,reason:string)=>issues.push({field,reason});
    const cid=role==='CIDFontType0'||role==='CIDFontType2';
    if ((cid || role==='TrueType') && fields.FontFile!=null) fail('FontFile','invalid-context');
    if (role==='CIDFontType2') {
        const raw=owner.entries.CIDToGIDMap;
        const map=read(raw);
        if (map==null) {
            if (version>=2 && fields.FontFile2!=null) fail('CIDToGIDMap','missing-required');
        } else if (isPdfStream(map)) {
            if (!isPdfRef(raw)) fail('CIDToGIDMap','indirect');
            const binary=decodePdfEmbeddedStreamData(model.objects,map);
            if (!binary.length || binary.length%2 || binary.length>131072) fail('CIDToGIDMap','word-count');
        } else if ((map as { kind: string }).kind!=='name' || (map as { value: any }).value!=='Identity') fail('CIDToGIDMap','identity');
    }
    if (fields.FontFile2!=null) {
        const file=read(fields.FontFile2);
        if (!isPdfRef(fields.FontFile2) || !isPdfStream(file)) fail('FontFile2','stream');
        else {
            const length=read(file.dict.entries.Length1);
            if (length==null) {
                if (role==='TrueType') fail('Length1','missing-required');
            } else if (!Number.isSafeInteger(length) || (length as number)<0 ||
                length!==decodePdfEmbeddedStreamData(model.objects,file).byteLength) fail('Length1','decoded-length');
        }
    }
    const glyph=latinGlyph(model,font,role);
    const cap=read(fields.CapHeight);
    if (cap!=null && !Number.isFinite(cap)) fail('CapHeight','type');
    else if (glyph && descriptor && cap==null) fail('CapHeight','missing-required');
    const charSet=read(fields.CharSet);
    if (charSet!=null && typeof charSet!=='string') fail('CharSet','type');
    return {role,version,descriptor:owner.entries.FontDescriptor,glyph,cap,
        ...(role==='Type1' && typeof charSet==='string'?{charSet,deprecated:version>=2}:{}),issues};
}

export function checkPdfFontFields(model:PdfDocumentModel,refs:readonly unknown[]) {
    for (const owner of refs) {
        const [problem]=inspectPdfFontFields(model,owner).issues;
        if (problem) throw Object.assign(new Error('Invalid PDF font field /'+problem.field),
            {code:'pdf-font.'+problem.reason,detail:{owner,...problem}});
    }
}
