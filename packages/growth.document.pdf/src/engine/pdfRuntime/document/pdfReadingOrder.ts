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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfLogicalStructureSnapshot, PdfStructureElementSnapshot, PdfTextItemSnapshot } from '../pdfTypes.js';
import type { PdfPageModel } from '@mokrew/document/pdf/syntax/pdfValues';
import { assignedBreaks, verifyReadingTags } from './pdfReadingEvidence.js';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { substitutePdfTextItems } from '../content/pdfMarkedText.js';

type OrderedItem=PdfTextItemSnapshot & {readingLine:number};
interface PageOrder {
    items:OrderedItem[];
    confidence:'low'|'inferred'|'high';
    mixedWriting?:boolean;
    columns?:2|3;
}

function ocrWordSpacing(items: OrderedItem[]) {
    return items.map((item,index)=>{
        const prior=items[index-1];
        if (!prior || prior.readingLine!==item.readingLine || prior.source!=='ocr' && item.source!=='ocr'
            || !/[\p{L}\p{N}\p{M}]$/u.test(prior.text) || !/^[\p{L}\p{N}]/u.test(item.text)) return item;
        const unspaced=/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}]/u;
        if (unspaced.test([...prior.text].at(-1) ?? '') && unspaced.test([...item.text][0] ?? '')) return item;
        return {...item,spaceBefore:true};
    });
}

function inferLineOrder(items: PdfTextItemSnapshot[]): PageOrder {
    // Keep vertical runs in their own writing direction. A narrow secondary
    // strip does not interrupt the sequence of horizontal text columns.
    const vertical=items.filter(item=>item.writingMode===1);
    if (vertical.length) {
        const horizontal=items.filter(item=>item.writingMode!==1);
        const main=inferLineOrder(horizontal);
        const low=vertical.reduce((bottom,item)=>Math.min(bottom,item.y-item.height),Infinity);
        const body=main.items.filter((item)=>item.y>=low);
        const tail=main.items.filter((item)=>item.y<low);
        let next=body.reduce((line,item)=>Math.max(line,item.readingLine+1),0);
        const columns=vertical.slice().sort((a,b)=>b.x-a.x || b.y-a.y).map(item=>({...item,
            readingLine:next++,readingRegion:'vertical' as const}));
        return {...main,items:[...body,...columns,...tail.map((item)=>({...item,readingLine:next+item.readingLine}))],
            confidence:horizontal.length?'low':'inferred',mixedWriting:!!horizontal.length};
    }
    if(items.length<2) return { items:items.map(item=>({...item,readingLine:0})), confidence:'high' };
    const dirs=new Map<number,number>();
    for(const item of items){
        const [a=1,b=0]=item.transform ?? [];
        const quadrant = (Math.round(Math.atan2(b,a)*2/Math.PI)+4)%4;
        dirs.set(quadrant,(dirs.get(quadrant)??0)+item.text.length);
    }
    const orientation=itemAt([...dirs].sort((left,right)=>right[1]-left[1]), 0)[0];
    const angle=orientation*Math.PI/2;
    const along=Math.cos(angle);
    const across=Math.sin(angle);
    const entries=items.map((item,index)=>({
        item,index,x:(item.readingBaseline?.[0]??item.x)*along+(item.readingBaseline?.[1]??item.y)*across,
        y:(item.readingBaseline?.[1]??item.y)*along-(item.readingBaseline?.[0]??item.x)*across,
    })).sort((a,b)=>b.y-a.y || a.index-b.index);
    const lines: { y: number; size: number; entries: typeof entries }[]=[];
    for(const entry of entries){
        const prior=lines.at(-1);
        const size=Math.abs(entry.item.fontSize ?? 0);
        if(prior && Math.abs(entry.y-prior.y)<=Math.max(1.5,Math.min(prior.size,size)*.36)) {
            prior.entries.push(entry);
        }
        else {
            lines.push({y:entry.y,size,entries:[entry]});
        }
    }
    let ambiguous=dirs.size>1;
    const ordered=lines.flatMap((line,index)=>{
        line.entries.sort((a,b)=>a.x-b.x || a.index-b.index);
        for(let i=1;i<line.entries.length;i++){
            const previous=line.entries[i-1];
            const current=line.entries[i];
            if (!previous || !current) continue;
            const gap=current.x-previous.x-previous.item.width;
            if(gap>Math.max(30,line.size*5)) ambiguous=true;
            if(gap < -Math.max(2,Math.min(previous.item.width,current.item.width)*.4)) {
                previous.item={...previous.item,groupingConflict:'overlap'};
                current.item={...current.item,groupingConflict:'overlap'};
                ambiguous=true;
            }
        }
        return line.entries.map((entry)=>({...entry.item,readingLine:index}));
    });
    // A common vertical gutter needs evidence across at least three baselines.
    // Isolated prices, forms and numeric tables retain their individual rows.
    if (ambiguous && dirs.size===1 && !items.some(item=>item.writingMode===1)) {
        const splits=lines.map(line=>{
            const cells=line.entries;
            const gutters: { left: number; right: number; index: number; }[]=[];
            for (let i=1;i<cells.length;i++) {
                const prior=cells[i-1],cell=cells[i];
                if (!prior || !cell) continue;
                const left=prior.x+prior.item.width;
                if (cell.x-left>Math.max(40,line.size*5)) gutters.push({left,right:cell.x,index:i});
            }
            if (gutters.length<1 || gutters.length>2) return;
            if (gutters.length===2) {
                const one=itemAt(gutters,0),two=itemAt(gutters,1);
                const a=cells.slice(0,one.index),b=cells.slice(one.index,two.index),side=cells.slice(two.index);
                if (![a,b,side].every(column=>column.some((entry)=>/\p{L}/u.test(entry.item.text))))return;
                return {left:one.left,right:one.right,a,b,side,sideLeft:two.left,sideRight:two.right};
            }
            const gap=gutters[0];
            if(!gap) return;
            const {left,right,index}=gap;
            const a=cells.slice(0,index),b=cells.slice(index);
            if (![a,b].every(column=>column.some((entry)=>/\p{L}/u.test(entry.item.text)))) return;
            return {left,right,a,b};
        });
        const cols:OrderedItem[]=[];
        let row=0;
        for(let i=0;i<lines.length;) {
            let stop=i,min=Infinity,max=-Infinity,sideMin=Infinity,sideMax=-Infinity;
            while(stop<lines.length) {
                const gap=splits[stop];
                if (!gap) break;
                const lo=Math.max(max,gap.left),hi=Math.min(min,gap.right);
                if (gap.side) {
                    const right=Math.min(sideMin,gap.sideRight),left=Math.max(sideMax,gap.sideLeft);
                    if (left+Math.max(20,itemAt(lines, stop).size*2)>right)break;
                    sideMin=right;sideMax=left;
                }
                if (lo+Math.max(20,itemAt(lines, stop).size*2)>hi) break;
                min=hi;max=lo;stop++;
            }
            if (stop-i<3) {
                for (const entry of itemAt(lines, i++).entries) cols.push({...entry.item,readingLine:row});
                row++;
                continue;
            }
            for (const [column,key] of (['a','b','side'] as const).entries()) {
                for(let k=i;k<stop;k++) {
                    const columnEntries=splits[k]?.[key];
                    if(!columnEntries)continue;
                    for(const entry of columnEntries) cols.push({...entry.item,readingLine:row,readingColumn:column+1,
                        ...(key==='side'?{readingRegion:'side-column'}:{})});
                    row++;
                }
            }
            i=stop;
        }
        if(cols.some(item=>item.readingColumn)) return {items:cols,confidence:'inferred',columns:cols.some(item=>item.readingColumn===3)?3:2};
    }
    return { items:ordered, confidence:ambiguous ? 'low' : 'high' };
}

interface ReadingResult {
    items:OrderedItem[];
    readingOrder:{
        source:'geometry'|'structure';
        confidence:PageOrder['confidence']|'partial'|'authored';
        reason?:'conflicting-tags'|'requested-geometry'|'unresolved-tags'|'repeated-gutter';
        mixedWriting?:boolean;
        columns?:number;
        issues?:ReturnType<typeof verifyReadingTags>;
    };
}

export function orderPdfPageText(page: PdfPageModel, source: PdfTextItemSnapshot[], structure: PdfLogicalStructureSnapshot | undefined, operations:Parameters<typeof verifyReadingTags>[3]=[],geometryOnly=false):ReadingResult {
    const text=assignedBreaks(source,operations).filter(item=>item.text && !item.semanticTag?.artifact);
    const pageRef=isPdfRef(page.pageRef) ? [page.pageRef.objectNumber,page.pageRef.generationNumber].join(':') : undefined;
    const issues=operations.length ? verifyReadingTags(pageRef,page.dict?.entries?.StructParents,structure,operations):[];
    if (issues.some(i=>['duplicate-mcid','multiple-owners','parent-mismatch','duplicate-parent'].includes(i.code))) {
        const inferred=inferLineOrder(text);
        return {items:ocrWordSpacing(inferred.items),readingOrder:{source:'geometry',confidence:'low',reason:'conflicting-tags',
            ...(inferred.columns?{columns:inferred.columns}:{}),issues}};
    }
    if(geometryOnly) {
        const inferred=inferLineOrder(text);
        return {items:ocrWordSpacing(inferred.items),readingOrder:{source:'geometry',confidence:inferred.confidence,
            reason:'requested-geometry',...(inferred.columns?{columns:inferred.columns}:{}),...(issues.length?{issues}:{})}};
    }
    const elements=structure?.elements ?? [];
    const byRef=new Map(elements.filter(item=>item.ref).map(item=>[item.ref,item]));
    const inlineChildren=new Map<string,PdfStructureElementSnapshot[]>();
    for(const item of elements){
        if(item.ref || !item.treeParentId) continue;
        const siblings=inlineChildren.get(item.treeParentId) ?? [];
        siblings.push(item);
        inlineChildren.set(item.treeParentId,siblings);
    }
    const tags=new Map<string,PdfTextItemSnapshot[]>();
    for(const item of text){
        const {mcid,streamRef,local}=item.semanticTag ?? {};
        if(mcid===undefined) continue;
        const keys=[...(local ? [':'+mcid] : []),...(streamRef ? [streamRef+':'+mcid] : [])];
        for(const key of keys){
            const tagged=tags.get(key) ?? [];
            tagged.push(item);
            tags.set(key,tagged);
        }
    }
    const selected=new Set<PdfTextItemSnapshot>();
    const visited=new Set<string>();
    function visit(node:PdfStructureElementSnapshot | undefined,depth: number): PdfTextItemSnapshot[]{
        if(!node || depth>80 || visited.has(node.id)) return [];
        visited.add(node.id);
        const items:PdfTextItemSnapshot[]=[];
        let inlineIndex=0;
        for(const kid of node.kids){
            if(kid.kind==='element'){
                const child=kid.ref ? byRef.get(kid.ref) : inlineChildren.get(node.id)?.[inlineIndex++];
                items.push(...visit(child,depth+1));
                continue;
            }
            if(!("mcid" in kid) || kid.mcid===undefined || kid.pageRef && kid.pageRef!==pageRef) continue;
            for(const item of tags.get((kid.streamRef ?? '')+':'+kid.mcid) ?? []){
                if(!selected.has(item)){
                    items.push({...item,structureElementId:node.id,
                        ...(node.alternateDescription?{alternateDescription:node.alternateDescription}:{})});
                    selected.add(item);
                }
            }
        }
        return node.actualText!==undefined && items.length
            ? substitutePdfTextItems(items,node.actualText).map(item=>({...item,structureElementId:node.id,
                ...(node.alternateDescription?{alternateDescription:node.alternateDescription}:{})})) : items;
    }
    const ordered=elements.filter(item=>!item.treeParentId).flatMap(item=>visit(item,0));
    const unmatched=text.filter(item=>!selected.has(item));
    if(selected.size){
        let line=-1;
        let priorTag:string|undefined;
        const tagged=ordered.map((item,index)=>{
            const tag=item.semanticTag;
            const key=tag?.mcid===undefined ? undefined : (tag.streamRef??'')+':'+tag.mcid;
            const previous=ordered[index-1];
            const newBaseline=previous && Math.abs(item.y-previous.y)>Math.max(2,Math.min(previous.height,item.height)*.56);
            if(key===undefined || key!==priorTag || newBaseline) line++;
            priorTag=key;
            return {...item,readingLine:line};
        });
        const leftovers=inferLineOrder(unmatched).items.map((item)=>({...item,readingLine:item.readingLine+line+1}));
        return {
            items:ocrWordSpacing(tagged.concat(leftovers)),
            readingOrder:{source:'structure',confidence:unmatched.length || issues.length ? 'partial' : 'authored',...(issues.length?{issues}:{})},
        };
    }
    const inferred=inferLineOrder(text);
    return {items:ocrWordSpacing(inferred.items),readingOrder:{source:'geometry',confidence:issues.length?'low':inferred.confidence,
        ...(issues.length?{issues,reason:'unresolved-tags'}:{}),
        ...(inferred.mixedWriting?{mixedWriting:true}:{}),
        ...(inferred.columns?{columns:inferred.columns,reason:'repeated-gutter'}:{})}};
}
