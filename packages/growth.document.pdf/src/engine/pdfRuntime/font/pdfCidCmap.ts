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
import type { PdfIndirectObject, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { readFileSync } from 'node:fs';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfNumericValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

const hexPair=/<([0-9A-Fa-f\x00\x09\x0a\x0c\x0d\x20]+)>/gu;
export function pdfCmapSourceHex(hex: string) {
    const digits=hex.replace(/[\x00\x09\x0a\x0c\x0d\x20]+/gu,'').toUpperCase();
    return digits.length>0 && digits.length<=8 && digits.length%2===0 ? digits : null;
}
function codeRange(low: string | undefined,high: string | undefined) {
    if (!low || !high) return null;
    const first=pdfCmapSourceHex(low);
    const last=pdfCmapSourceHex(high);
    if (!first || first.length!==last?.length) return null;
    const min=Number.parseInt(first,16);
    const max=Number.parseInt(last,16);
    return min<=max ? { bytes:first.length/2,min,max } : null;
}
export function pdfCmapCodeSpaces(text: string) {
    const spaces: { bytes: number; min: number; max: number; }[]=[];
    for(const block of text.matchAll(/begincodespacerange\b([\s\S]*?)\bendcodespacerange/gu)){
        const values=Array.from((block[1]??'').matchAll(hexPair),token=>token[1]);
        for(let i=0; i+1<values.length; i+=2){
            const parsed=codeRange(values[i],values[i+1]);
            if (parsed) spaces.push(parsed);
        }
    }
    return spaces;
}
export function readPdfCmapCode(spaces: ReturnType<typeof pdfCmapCodeSpaces>,bytes: number[],offset: number){
    let code=0;
    for(let length=1;length<=4 && offset+length<=bytes.length;length++){
        const byte=bytes[offset+length-1];
        if(byte===undefined) return null;
        code=code*256+byte;
        if (spaces.some(range=>range.bytes===length && code>=range.min && code<=range.max)) {
            return { code,codeBytes:bytes.slice(offset,offset+length),consumed:length };
        }
    }
    return null;
}
function inlineCmap(text: string) {
    const mappings: { cid: number; increment: boolean; notdef: boolean; bytes: number; min: number; max: number; }[]=[];
    for(const block of text.matchAll(/begin(cidchar|cidrange|notdefchar|notdefrange)\b([\s\S]*?)\bend\1/gu)){
        const kind=block[1];
        if (!kind) continue;
        const isRange=kind.endsWith('range');
        const pattern=isRange
            ? /<([0-9A-Fa-f\s]+)>\s*<([0-9A-Fa-f\s]+)>\s*(\d+)/gu
            : /<([0-9A-Fa-f\s]+)>\s*(\d+)/gu;
        for(const record of (block[2]??'').matchAll(pattern)){
            const range=codeRange(record[1],isRange?record[2]:record[1]);
            const cid=Number(record.at(-1));
            const notdef=kind.startsWith('notdef');
            const increment=isRange && !notdef;
            if (range && Number.isSafeInteger(cid) && cid+(increment ? range.max-range.min : 0)<=65535) {
                mappings.push({...range,cid,increment,notdef});
            }
        }
    }
    return mappings;
}
export interface CidCmap {
    name?: string;
    spaces: ReturnType<typeof pdfCmapCodeSpaces>;
    writingMode: 0 | 1;
    map(code: number, length: number): number | undefined;
}
const namedCidCmaps = new Map<string, CidCmap>();
function predefinedCidCmap(name: string | undefined): CidCmap | undefined {
    if (name!=='UniGB-UCS2-H' && name!=='UniGB-UCS2-V') return;
    if (namedCidCmaps.has(name)) return namedCidCmaps.get(name);
    const asset = new URL('../../../../assets/adobe-pdf-cid/'+name,import.meta.url);
    const content = readFileSync(asset,'latin1').replace(/%[^\r\n]*/gu,'');
    const parent = name.endsWith('-V') ? predefinedCidCmap('UniGB-UCS2-H') : undefined;
    const codes = new Int32Array(65536).fill(-1);
    const mappings = inlineCmap(content);
    for (const {bytes,min,max,cid,increment,notdef} of mappings) {
        if (bytes!==2 || notdef) continue;
        for (let code=min;code<=max;code++) codes[code]=cid+(increment ? code-min : 0);
    }
    const spaces = parent?.spaces ?? pdfCmapCodeSpaces(content);
    const fallback = mappings.filter(entry=>entry.notdef).reverse();
    const cmap: CidCmap = {
        name, spaces, writingMode:parent ? 1 : 0,
        map(code: number,length: number) {
            if (length!==2 || code<0 || code>=codes.length) return;
            const cid=codes[code];
            if (cid!==undefined && cid>=0) return cid;
            return parent?.map(code,length) ?? fallback.find(range=>code>=range.min && code<=range.max)?.cid;
        },
    };
    namedCidCmaps.set(name,cmap);
    return cmap;
}
export function parsePdfCidCmap(objects: Map<string, PdfIndirectObject> | null,value: PdfValue | undefined,active=new Set<PdfStreamValue>()): CidCmap | null {
    if (!objects) return null;
    const stream=resolvePdfValue(objects,value);
    if (isPdfName(stream)) return predefinedCidCmap(stream.value) ?? null;
    if(!isPdfStream(stream) || active.has(stream) || active.size>=12) return null;
    active.add(stream);
    try{
        const content=decodePdfEmbeddedStreamData(objects,stream).toString('latin1').replace(/%[^\r\n]*/gu,'');
        const inheritedValue=stream.dict.entries.UseCMap;
        const inherited=resolvePdfValue(objects,inheritedValue);
        const baseName=isPdfName(inherited) ? inherited.value
            : content.match(/\/([^\s]+)\s+usecmap\b/u)?.[1];
        const parent=parsePdfCidCmap(objects,inherited,active) ?? predefinedCidCmap(baseName);
        const declared=pdfNumericValue(resolvePdfValue(objects,stream.dict.entries.WMode))
            ?? Number(content.match(/\/WMode\s+([01])\s+def\b/u)?.[1]);
        const writingMode=declared===0 || declared===1 ? declared
            : parent?.writingMode ?? (baseName?.endsWith('-V')?1:0);
        const localSpaces=pdfCmapCodeSpaces(content);
        const spaces=localSpaces.length ? localSpaces : (parent?.spaces ?? (baseName?.startsWith('Identity-') ? [{bytes:2,min:0,max:65535}] : []));
        const mappings=inlineCmap(content);
        const ordinary=mappings.filter(entry=>!entry.notdef).reverse();
        const missing=mappings.filter(entry=>entry.notdef).reverse();
        const locate=(entries: typeof mappings,code: number,length: number)=>entries.find(range=>range.bytes===length && code>=range.min && code<=range.max);
        return {
            writingMode,spaces,...optionalField('name', content.match(/\/CMapName\s+\/([^\s]+)\s+def\b/u)?.[1]),
            map(code: number,length: number){
                const match=locate(ordinary,code,length);
                if(match) return match.cid+(match.increment?code-match.min:0);
                const fallback=parent?.map(code,length) ?? (baseName?.startsWith('Identity-') && length===2 ? code : undefined);
                if(fallback!==undefined) return fallback;
                return locate(missing,code,length)?.cid;
            },
        };
    }
    finally{
        active.delete(stream);
    }
}
