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
import { isPair } from '@mokrew/contracts/pdf-values';
import { isList } from '@mokrew/contracts/field-values';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { parsePdfDocumentHeader } from '@mokrew/document/pdf/document/pdfVersion';
import { parsePdfIndirectObjectAt } from '@mokrew/document/pdf/syntax/objectParser/pdfIndirectObjectParser';
import { skipPdfTrivia } from '@mokrew/document/pdf/syntax/objectParser/pdfStreamBoundaries';
import { isPdfDict,objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { PdfParseBudget } from '@mokrew/document/pdf/document/pdfParseBudget';
import { parseXrefSection } from './xref/parser.js';
import { mergePdfXrefEntries } from '@mokrew/document/pdf/document/xref/revisions';
import { indexPdfObjectReferences, parsePdfObjectGraphFromXref } from '@mokrew/document/pdf/document/pdfObjectGraph';
import { readLinearizedHints } from './pdfLinearization.js';

const positive=(n:unknown): n is number=>typeof n==='number' && Number.isSafeInteger(n) && n>0;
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
        if (typeof Linearized!=='number' || !Number.isFinite(Linearized) || Math.floor(Linearized)!==1 || L!==totalLength ||
            !positive(O) || !positive(E) || !positive(N) || !positive(T) || typeof P!=='number' || !Number.isSafeInteger(P) || P<0 || P>=N ||
            E>=L || E>T || T>=L || N>1_000_000 || E>64*1024*1024 ||
            !isPair(H) || !H.every(positive) || H[0]+H[1]>E)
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
        const byOffset=new Map<number,import('@mokrew/document/pdf/syntax/pdfValues').PdfInUseObjectSource>();
        let pageKey:string|undefined;
        for (const [key,source] of graph.objectSources) {
            if (source.duplicateKeys?.length || byOffset.has(source.offset)) return fallback('ambiguous');
            byOffset.set(source.offset,source);
            if (source.objectNumber===O) pageKey=key;
        }
        const page = pageKey ? graph.objects.get(pageKey)?.value : undefined;
        if (!pageKey || !isPdfDict(page) || pdfNameValue(page.entries.Type)!=='Page') return fallback('page');
        const hints=readLinearizedHints({...graph,originalBytes:bytes},byOffset,H,N,Size);
        const pageOffset=graph.objectSources.get(pageKey)?.offset;
        if (pageOffset === undefined) return fallback('page');
        const size=hints.pageHints.pages[0]?.byteLength;
        if (hints.pageHints.firstPageOffset!==pageOffset || !size || pageOffset+size!==E)
            return fallback('first-page-boundary');
        const index=indexPdfObjectReferences(graph.objects,first.trailer);
        // Later page sections start at object 1, then at cumulative object counts.
        // Only known navigation and structure pointers may be deferred. A missing
        // content stream, resource or appearance still requires the complete file.
        const laterPages=new Set<string>();
        let number=1;
        for(const page of hints.pageHints.pages.slice(1)){
            if (page.objectCount===undefined || !positive(page.objectCount) || number+page.objectCount>(O)) return fallback('page-numbers');
            laterPages.add(objectKey(number,0));
            number+=page.objectCount;
        }
        const pagePointer=(from:string,path:string[])=>{
            const value=graph.objects.get(from)?.value;
            const entry=isPdfDict(value) ? value.entries : undefined;
            const type=pdfNameValue(entry?.Type);
            if(type==='DPart' && path.length===1 && (path[0]==='Start'||path[0]==='End'))return true;
            if(type==='StructElem' && path.at(-1)==='Pg' && (path.length===1||path[0]==='K'))return true;
            if(path.at(-1)!=='0')return false;
            if(pdfNameValue(entry?.Subtype)==='Link'){
                if(path.length===2 && path[0]==='Dest')return true;
                if(path.length===3 && path[0]==='A' && path[1]==='D' && isPdfDict(entry?.A) && pdfNameValue(entry.A.entries.S)==='GoTo')return true;
            }
            if(path.length===2 && path[0]==='D' && pdfNameValue(entry?.S)==='GoTo')return true;
            if(!isList(value)||path.length!==1)return false;
            const owners=index.incoming.get(from)??[];
            if(!owners.length)return false;
            for(const owner of owners){
                if(owner.fromKey===null)return false;
                const parent=graph.objects.get(owner.fromKey)?.value;
                const dict=isPdfDict(parent) ? parent.entries : undefined;
                if(owner.path.length!==1 || !(owner.path[0]==='D' && pdfNameValue(dict?.S)==='GoTo' ||
                    owner.path[0]==='Dest' && pdfNameValue(dict?.Subtype)==='Link'))return false;
            }
            return true;
        };
        const queue=[pageKey],seen=new Set(queue);
        const dependencies: { objectRef:string; start:number; end:number }[]=[];
        for (const key of queue) {
            budget.check('linearization',key);
            const node=graph.objects.get(key),source=graph.objectSources.get(key);
            if (!node || !source || source.objectSpan.endOffset>(E)) return fallback('dependency');
            dependencies.push({objectRef:objectKey(node.objectNumber,node.generationNumber).replace(' ',':'),
                start:source.offset,end:source.objectSpan.endOffset});
            for (const edge of index.outgoing.get(key)??[]) {
                if (key===pageKey && edge.path[0]==='Parent') continue;
                if (!graph.objects.has(edge.toKey) && laterPages.has(edge.toKey) && pagePointer(key,edge.path))continue;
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
