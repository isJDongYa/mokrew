// @ts-nocheck
// PDF ToUnicode maps character bytes independently from the CID used for painting.
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { resolvePdfValue } from '../syntax/pdfValueAccessors.js';
import { isPdfName, isPdfStream } from '../syntax/pdfValues.js';
import { pdfUnicodeFromUtf16BeHex } from './pdfUnicodeHex.js';
import { pdfCmapCodeSpaces, pdfCmapSourceHex } from './pdfCidCmap.js';
export function parsePdfToUnicodeCMap(stream, objects = undefined, resolveNamed = undefined) {
    return parseToUnicode(stream,objects,resolveNamed,new Set());
}
function parseToUnicode(stream,objects,resolveNamed,active) {
    if (!isPdfStream(stream) || active.has(stream) || active.size>=12) return null;
    active.add(stream);
    try {
        const text=decodePdfEmbeddedStreamData(objects,stream).toString('latin1').replace(/%[^\r\n]*/gu,'');
        const useCMap=stream.dict.entries.UseCMap;
        const parent=useCMap===undefined ? undefined : resolvePdfValue(objects ?? new Map(),useCMap);
        const base=isPdfName(parent) ? resolveNamed?.(parent.value) : parseToUnicode(parent,objects,resolveNamed,active);
        return parseMapping(text,base);
    } finally {
        active.delete(stream);
    }
}
function parseMapping(text,base) {
    const entries=new Map();
    const spans=[];
    const localSpaces=pdfCmapCodeSpaces(text);
    const spaces=localSpaces.length ? localSpaces : base?.spaces ?? [];
    let maxCodeBytes=Math.max(1,base?.maxCodeBytes ?? 1,...spaces.map(space=>space.bytes));
    const add=(source,target)=>{
        const hex=pdfCmapSourceHex(source);
        if(!hex) return;
        entries.set(hex,pdfUnicodeFromUtf16BeHex(target));
        maxCodeBytes=Math.max(maxCodeBytes,hex.length/2);
    };
    for(const block of text.matchAll(/beginbfchar\b([\s\S]*?)\bendbfchar/gu)){
        for(const record of block[1].matchAll(/<([0-9A-Fa-f\s]+)>\s*<([0-9A-Fa-f\s]*)>/gu)) add(record[1],record[2]);
    }
    for(const block of text.matchAll(/beginbfrange\b([\s\S]*?)\bendbfrange/gu)){
        const pattern=/<([0-9A-Fa-f\s]+)>\s*<([0-9A-Fa-f\s]+)>\s*(?:<([0-9A-Fa-f\s]+)>|\[([^\]]*)\])/gu;
        for(const record of block[1].matchAll(pattern)){
            const first=pdfCmapSourceHex(record[1]);
            const last=pdfCmapSourceHex(record[2]);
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
                const targets=Array.from(record[4].matchAll(/<([0-9A-Fa-f\s]*)>/gu),match=>match[1]);
                for(let i=0;i<targets.length && low+i<=high;i++) {
                    add((low+i).toString(16).padStart(first.length,'0'),targets[i]);
                }
            }
        }
    }
    if(!entries.size && !spans.length) return base ?? null;
    spans.reverse();
    function localMapping(source) {
        if(entries.has(source)) return entries.get(source);
        const code=Number.parseInt(source,16);
        const span=spans.find(item=>item.length===source.length && code>=item.low && code<=item.high);
        if (!span) return undefined;
        const target=(span.value+BigInt(code-span.low)).toString(16);
        return target.length<=span.targetLength ? pdfUnicodeFromUtf16BeHex(target.padStart(span.targetLength,'0')) : undefined;
    }
    const explicit=base?.entries ? new Map([...base.entries].map(([source,value])=>[source,localMapping(source) ?? value])) : entries;
    if (base?.entries) for (const [source,value] of entries) explicit.set(source,value);
    return { maxCodeBytes, spaces, entries:explicit, get:source=>localMapping(source) ?? base?.get(source) };
}
