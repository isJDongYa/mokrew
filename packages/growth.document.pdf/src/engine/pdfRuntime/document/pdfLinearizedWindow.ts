import { parsePdfDocumentHeader } from './pdfDocumentHeader.js';
import { parsePdfIndirectObjectAt } from '../syntax/objectParser/pdfIndirectObjectParser.js';
import { skipPdfTrivia } from '../syntax/objectParser/pdfStreamBoundaries.js';
import { isPdfDict,objectKey } from '../syntax/pdfValues.js';
import { PdfParseBudget } from './pdfParseBudget.js';
import { parseXrefSection } from './xref/parser.js';
import { mergePdfXrefEntries } from './xref/revisions.js';
import { indexPdfObjectReferences, parsePdfObjectGraphFromXref } from './pdfObjectGraph.js';
import { readLinearizedHints } from './pdfLinearization.js';

const positive=(n:number)=>Number.isSafeInteger(n)&&n>0;
const fallback=(reason:string)=>({kind:'full-file' as const,reason});

// A range result describes provisional dependencies, never a live revision.
// Only a complete parse can establish the newest xref, permissions and edits.
export function planPdfLinearizedFirstWindow(prefix:Buffer,totalLength:number,
    options:{signal?:Pick<AbortSignal,'throwIfAborted'>}={}) {
    if (!positive(totalLength) || prefix.length>totalLength) return fallback('length');
    const request=(end:number)=>({kind:'range' as const,start:prefix.length,end});
    if (prefix.length<Math.min(totalLength,1024)) return request(Math.min(totalLength,1024));
    try {
        const budget=new PdfParseBudget(prefix.length,options);
        const header=parsePdfDocumentHeader(prefix);
        if (!header.span || Number(header.version)<1.2) return fallback('header');
        const parameter=parsePdfIndirectObjectAt(prefix,skipPdfTrivia(prefix,header.span.endOffset));
        if (!parameter || !isPdfDict(parameter.value) || parameter.duplicateKeys?.length) return fallback('parameters');
        const {Linearized,L,H,O,E,N,T,P=0}=parameter.value.entries;
        if (!Number.isFinite(Linearized) || Math.floor(Linearized)!==1 || L!==totalLength ||
            ![O,E,N,T].every(positive) || !Number.isSafeInteger(P) || P<0 || P>=N ||
            E>=L || E>T || T>=L || N>1_000_000 || E>64*1024*1024 ||
            !Array.isArray(H) || H.length!==2 || !H.every(positive) || H[0]+H[1]>E)
            return fallback('parameters');
        if (prefix.length<E) return request(E);
        const bytes=prefix.subarray(0,E);
        const start=skipPdfTrivia(bytes,parameter.endOffset);
        const first=parseXrefSection(bytes,start,{kind:'linearized'},{parseBudget:budget});
        if (!first || first.trailer.entries.Encrypt || first.trailer.entries.XRefStm) return fallback('xref');
        const {Size,Prev}=first.trailer.entries;
        if (!positive(Size)|| Size>2_000_000 || !positive(Prev)|| Prev<E || Prev>L) return fallback('xref');
        const entries=mergePdfXrefEntries([first],[{index:0,sections:[first]}]);
        for (const e of entries.values()) {
            if (e.kind==='compressed' || e.kind==='in-use' && !(e.offset>0 && e.offset<E)) return fallback('out-of-window');
        }
        const graph=parsePdfObjectGraphFromXref(bytes,{entries},budget);
        const byOffset=new Map<number,any>();
        let pageKey:string|undefined;
        for (const [key,source] of graph.objectSources) {
            if (source.duplicateKeys?.length || byOffset.has(source.offset)) return fallback('ambiguous');
            byOffset.set(source.offset,source);
            if (source.objectNumber===O) pageKey=key;
        }
        if (!pageKey || graph.objects.get(pageKey)?.value?.entries?.Type?.value!=='Page') return fallback('page');
        const hints=readLinearizedHints({...graph,originalBytes:bytes},byOffset,H,N,Size);
        const pageOffset=graph.objectSources.get(pageKey).offset;
        const size=hints.pageHints.pages[0]?.byteLength;
        if (hints.pageHints.firstPageOffset!==pageOffset || !size || pageOffset+size!==E)
            return fallback('first-page-boundary');
        const index=indexPdfObjectReferences(graph.objects,first.trailer);
        const queue=[pageKey],seen=new Set(queue);
        const dependencies=[];
        for (const key of queue) {
            budget.check('linearization',key);
            const node=graph.objects.get(key),source=graph.objectSources.get(key);
            if (!node || !source || source.objectSpan.endOffset>E) return fallback('dependency');
            dependencies.push({objectRef:objectKey(node.objectNumber,node.generationNumber).replace(' ',':'),
                start:source.offset,end:source.objectSpan.endOffset});
            for (const edge of index.outgoing.get(key)??[]) {
                if (key===pageKey && edge.path[0]==='Parent') continue;
                if (!seen.has(edge.toKey)) {seen.add(edge.toKey);queue.push(edge.toKey);}
            }
        }
        return {kind:'first-page' as const,provisional:true,length:L,mainXrefOffset:T,firstPageIndex:P,
            pageCount:N,firstPageObject:O,end:E,hintRange:hints.streams[0],dependencies};
    } catch (e) {
        options.signal?.throwIfAborted();
        return fallback(e instanceof Error?e.message:'incomplete');
    }
}
