import { parsePdfDocumentHeader } from '@mokrew/document/pdf/document/pdfVersion';
import { parsePdfIndirectObjectAt } from '@mokrew/document/pdf/syntax/objectParser/pdfIndirectObjectParser';
import { skipPdfTrivia } from '@mokrew/document/pdf/syntax/objectParser/pdfStreamBoundaries';
import { isPdfDict,objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { PdfParseBudget } from '@mokrew/document/pdf/document/pdfParseBudget';
import { parseXrefSection } from './xref/parser.js';
import { mergePdfXrefEntries } from '@mokrew/document/pdf/document/xref/revisions';
import { indexPdfObjectReferences, parsePdfObjectGraphFromXref } from '@mokrew/document/pdf/document/pdfObjectGraph';
import { readLinearizedHints } from './pdfLinearization.js';

const positive=(n:unknown): n is number=>Number.isSafeInteger(n)&&(n as number)>0;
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
        if (!Number.isFinite(Linearized) || Math.floor(Linearized as number)!==1 || L!==totalLength ||
            ![O,E,N,T].every(positive) || !Number.isSafeInteger(P) || (P! as number)<0 || P!>=N! ||
            (E! as number)>=L || E!>T! || (T! as number)>=L || (N! as number)>1_000_000 || (E! as number)>64*1024*1024 ||
            !Array.isArray(H) || H.length!==2 || !H.every(positive) || (H[0]!)+(H[1]!)>(E as number))
            return fallback('parameters');
        if (prefix.length<(E! as number)) return request(E as number);
        const bytes=prefix.subarray(0,E as number);
        const start=skipPdfTrivia(bytes,parameter.endOffset);
        const first=parseXrefSection(bytes,start,{kind:'linearized'},{parseBudget:budget});
        if (!first || first.trailer.entries.Encrypt || first.trailer.entries.XRefStm) return fallback('xref');
        const {Size,Prev}=first.trailer.entries;
        if (!positive(Size as number)|| (Size! as number)>2_000_000 || !positive(Prev as number)|| Prev!<E! || (Prev! as number)>L) return fallback('xref');
        const entries=mergePdfXrefEntries([first],[{index:0,sections:[first]}] as Parameters<typeof mergePdfXrefEntries>[1]);
        for (const e of entries.values()) {
            if (e.kind==='compressed' || e.kind==='in-use' && !(e.offset>0 && e.offset<E!)) return fallback('out-of-window');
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
        const hints=readLinearizedHints({...graph,originalBytes:bytes} as Parameters<typeof readLinearizedHints>[0],byOffset,H,N,Size as number);
        const pageOffset=graph.objectSources.get(pageKey).offset;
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
            if (page.objectCount===undefined || !positive(page.objectCount) || number+page.objectCount>(O as number)) return fallback('page-numbers');
            laterPages.add(objectKey(number,0));
            number+=page.objectCount;
        }
        const pagePointer=(from:string,path:string[])=>{
            const value=graph.objects.get(from)?.value;
            const entry=value?.entries;
            const type=entry?.Type?.value;
            if(type==='DPart' && path.length===1 && (path[0]==='Start'||path[0]==='End'))return true;
            if(type==='StructElem' && path.at(-1)==='Pg' && (path.length===1||path[0]==='K'))return true;
            if(path.at(-1)!=='0')return false;
            if(entry?.Subtype?.value==='Link'){
                if(path.length===2 && path[0]==='Dest')return true;
                if(path.length===3 && path[0]==='A' && path[1]==='D' && entry.A?.entries?.S?.value==='GoTo')return true;
            }
            if(path.length===2 && path[0]==='D' && entry?.S?.value==='GoTo')return true;
            if(!Array.isArray(value)||path.length!==1)return false;
            const owners=index.incoming.get(from)??[];
            if(!owners.length)return false;
            for(const owner of owners){
                const dict=graph.objects.get(owner.fromKey)?.value?.entries;
                if(owner.path.length!==1 || !(owner.path[0]==='D' && dict?.S?.value==='GoTo' ||
                    owner.path[0]==='Dest' && dict?.Subtype?.value==='Link'))return false;
            }
            return true;
        };
        const queue=[pageKey],seen=new Set(queue);
        const dependencies=[];
        for (const key of queue) {
            budget.check('linearization',key);
            const node=graph.objects.get(key),source=graph.objectSources.get(key);
            if (!node || !source || source.objectSpan.endOffset>(E as number)) return fallback('dependency');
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
