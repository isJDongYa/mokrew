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
import type { PdfToUnicodeMap } from '../pdfTypes.js';
import type { PdfIndirectObject, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
// PDF ToUnicode maps character bytes independently from the CID used for painting.
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfUnicodeFromUtf16BeHex } from './pdfUnicodeHex.js';
import { pdfCmapCodeSpaces, pdfCmapSourceHex } from './pdfCidCmap.js';
export function parsePdfToUnicodeCMap(stream: PdfStreamValue | null, objects?: ReadonlyMap<string, PdfIndirectObject>, resolveNamed: ((name: string) => PdfToUnicodeMap | null | undefined) | undefined = undefined) {
    return parseToUnicode(stream,objects,resolveNamed,new Set<PdfStreamValue>());
}
function parseToUnicode(stream: PdfValue | undefined,objects: ReadonlyMap<string, PdfIndirectObject> | undefined,resolveNamed: Parameters<typeof parsePdfToUnicodeCMap>[2],active: Set<PdfStreamValue>): PdfToUnicodeMap | null {
    if (!isPdfStream(stream) || active.has(stream) || active.size>=12) return null;
    active.add(stream);
    try {
        const text=decodePdfEmbeddedStreamData(objects,stream).toString('latin1').replace(/%[^\r\n]*/gu,'');
        const useCMap=stream.dict.entries.UseCMap;
        const parent=useCMap===undefined ? undefined : resolvePdfValue(objects ?? new Map<string, PdfIndirectObject>(),useCMap);
        const base=isPdfName(parent) ? resolveNamed?.(parent.value) : parseToUnicode(parent,objects,resolveNamed,active);
        return parseMapping(text,base);
    } finally {
        active.delete(stream);
    }
}
function parseMapping(text: string,base: PdfToUnicodeMap | null | undefined): PdfToUnicodeMap | null {
    const entries=new Map<string,string>();
    const conflicting=new Set<string>();
    const spans: {low:number; high:number; length:number; value:bigint; targetLength:number}[]=[];
    const localSpaces=pdfCmapCodeSpaces(text);
    const spaces=localSpaces.length ? localSpaces : base?.spaces ?? [];
    let maxCodeBytes=Math.max(1,base?.maxCodeBytes ?? 1,...spaces.map(space=>space.bytes));
    const add=(source: string,target: string)=>{
        const hex=pdfCmapSourceHex(source);
        if(!hex) return;
        const text=pdfUnicodeFromUtf16BeHex(target);
        if(entries.has(hex) && entries.get(hex)!==text) conflicting.add(hex);
        entries.set(hex,text);
        maxCodeBytes=Math.max(maxCodeBytes,hex.length/2);
    };
    for(const block of text.matchAll(/beginbfchar\b([\s\S]*?)\bendbfchar/gu)){
        for(const record of (block[1]??'').matchAll(/<([0-9A-Fa-f\s]+)>\s*<([0-9A-Fa-f\s]*)>/gu)) add(record[1]??'',record[2]??'');
    }
    for(const block of text.matchAll(/beginbfrange\b([\s\S]*?)\bendbfrange/gu)){
        const pattern=/<([0-9A-Fa-f\s]+)>\s*<([0-9A-Fa-f\s]+)>\s*(?:<([0-9A-Fa-f\s]+)>|\[([^\]]*)\])/gu;
        for(const record of (block[1]??'').matchAll(pattern)){
            const first=pdfCmapSourceHex(record[1]??'');
            const last=pdfCmapSourceHex(record[2]??'');
            if(!first || first.length!==last?.length) continue;
            const low=Number.parseInt(first,16);
            const high=Number.parseInt(last,16);
            if(high<low) continue;
            if(record[3]){
                const target=record[3].replace(/\s+/gu,'');
                if(target.length%4===0 && target.length<=512) {
                    spans.push({low,high,length:first.length,value:BigInt('0x'+target),targetLength:target.length});
                    maxCodeBytes=Math.max(maxCodeBytes,first.length/2);
                }
            }
            else{
                const targets=Array.from((record[4]??'').matchAll(/<([0-9A-Fa-f\s]*)>/gu),match=>match[1]);
                for(let i=0;i<targets.length && low+i<=high;i++) {
                    add((low+i).toString(16).padStart(first.length,'0'),targets[i]??'');
                }
            }
        }
    }
    if(!entries.size && !spans.length) return base ?? null;
    spans.reverse();
    function localMapping(source: string) {
        if(entries.has(source)) return entries.get(source);
        const code=Number.parseInt(source,16);
        const span=spans.find(item=>item.length===source.length && code>=item.low && code<=item.high);
        if (!span) return undefined;
        const target=(span.value+BigInt(code-span.low)).toString(16);
        return target.length<=span.targetLength ? pdfUnicodeFromUtf16BeHex(target.padStart(span.targetLength,'0')) : undefined;
    }
    const explicit=base?.entries ? new Map([...base.entries].map(([source,value])=>[source,localMapping(source) ?? value])) : entries;
    if (base?.entries) for (const [source,value] of entries) explicit.set(source,value);
    const get=(source: string)=>localMapping(source) ?? base?.get(source);
    // Reverse only the requested value. A single bfrange can describe billions
    // of codes, and a child CMap may shadow individual parent mappings.
    const lengths=new Set([...(base?.rangeLengths ?? []),...spans.map(span=>span.targetLength/4)]);
    function rangeSources(value: string) {
        if (!value || !lengths.has(value.length)) return [];
        const target=BigInt('0x'+Buffer.from(value,'utf16le').swap16().toString('hex'));
        const candidates: string[]=[];
        for (const span of spans) {
            if (span.targetLength!==value.length*4) continue;
            const delta=target-span.value;
            if (delta<0n || delta>BigInt(span.high-span.low)) continue;
            const source=(span.low+Number(delta)).toString(16).padStart(span.length,'0').toUpperCase();
            if (get(source)===value) candidates.push(source);
        }
        for (const source of base?.rangeSources?.(value) ?? []) if (get(source)===value) candidates.push(source);
        return candidates;
    }
    // Distinguish conflicting local definitions from a legitimate /UseCMap
    // override. Check only queried codes, never expand a variable-width range.
    const cached=new Map<string,boolean>();
    const conflict=(source: string)=>{
        if (conflicting.has(source)) return true;
        if (!spans.length && (!base || entries.has(source))) return false;
        const known = cached.get(source);
        if (known !== undefined) return known;
        const code=Number.parseInt(source,16);
        let assigned=entries.get(source);
        let result=false;
        for (const span of spans) {
            if (source.length!==span.length || code<span.low || code>span.high) continue;
            const value=(span.value+BigInt(code-span.low)).toString(16);
            if (value.length>span.targetLength) { result=true; break; }
            const decoded=pdfUnicodeFromUtf16BeHex(value.padStart(span.targetLength,'0'));
            if (assigned!==undefined && assigned!==decoded) { result=true; break; }
            assigned=decoded;
        }
        if (!result && assigned===undefined) result=base?.conflict?.(source)===true;
        if (cached.size<4096) cached.set(source,result);
        return result;
    };
    return { maxCodeBytes, spaces, entries:explicit, get, conflict, rangeSources,rangeLengths:[...lengths] };
}
