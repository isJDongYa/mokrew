// @ts-nocheck
import { isPdfRef } from '../syntax/pdfValues.js';
import { substitutePdfTextItems } from '../content/pdfMarkedText.js';

function ocrWordSpacing(items) {
    return items.map((item,index)=>{
        const prior=items[index-1];
        if (!prior || prior.readingLine!==item.readingLine || prior.source!=='ocr' && item.source!=='ocr'
            || !/[\p{L}\p{N}\p{M}]$/u.test(prior.text) || !/^[\p{L}\p{N}]/u.test(item.text)) return item;
        const unspaced=/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}]/u;
        if (unspaced.test([...prior.text].at(-1)) && unspaced.test([...item.text][0])) return item;
        return {...item,spaceBefore:true};
    });
}

function inferLineOrder(items) {
    if(items.length<2) return { items:items.map(item=>({...item,readingLine:0})), confidence:'high' };
    const dirs=new Map();
    for(const item of items){
        const [a=1,b=0]=item.transform ?? [];
        const quadrant = (Math.round(Math.atan2(b,a)*2/Math.PI)+4)%4;
        dirs.set(quadrant,(dirs.get(quadrant)??0)+item.text.length);
    }
    const orientation=[...dirs].sort((left,right)=>right[1]-left[1])[0][0];
    const angle=orientation*Math.PI/2;
    const along=Math.cos(angle);
    const across=Math.sin(angle);
    const entries=items.map((item,index)=>({
        item,index,x:item.x*along+item.y*across,y:item.y*along-item.x*across,
    })).sort((a,b)=>b.y-a.y || a.index-b.index);
    const lines=[];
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
    let ambiguous=dirs.size>1 || items.some(item=>item.writingMode===1);
    const ordered=lines.flatMap((line,index)=>{
        line.entries.sort((a,b)=>a.x-b.x || a.index-b.index);
        for(let i=1;i<line.entries.length;i++){
            const previous=line.entries[i-1];
            if(line.entries[i].x-previous.x-previous.item.width>Math.max(30,line.size*5)) ambiguous=true;
        }
        return line.entries.map(entry=>({...entry.item,readingLine:index}));
    });
    return { items:ordered, confidence:ambiguous ? 'low' : 'high' };
}

export function orderPdfPageText(page, source, structure) {
    const text=source.filter(item=>item.text && !item.semanticTag?.artifact);
    const pageRef=isPdfRef(page.pageRef) ? [page.pageRef.objectNumber,page.pageRef.generationNumber].join(':') : undefined;
    const elements=structure?.elements ?? [];
    const byRef=new Map(elements.filter(item=>item.ref).map(item=>[item.ref,item]));
    const inlineChildren=new Map();
    for(const item of elements){
        if(item.ref || !item.treeParentId) continue;
        const siblings=inlineChildren.get(item.treeParentId) ?? [];
        siblings.push(item);
        inlineChildren.set(item.treeParentId,siblings);
    }
    const tags=new Map();
    for(const item of text){
        const {mcid,streamRef,local}=item.semanticTag ?? {};
        if(mcid===undefined) continue;
        const keys=[...(local ? [':'+mcid] : []),...(streamRef ? [streamRef+':'+mcid] : [])];
        for(const key of keys){
            if(!tags.has(key)) tags.set(key,[]);
            tags.get(key).push(item);
        }
    }
    const selected=new Set();
    const visited=new Set();
    function visit(node,depth){
        if(!node || depth>80 || visited.has(node.id)) return [];
        visited.add(node.id);
        const items=[];
        let inlineIndex=0;
        for(const kid of node.kids){
            if(kid.kind==='element'){
                const child=kid.ref ? byRef.get(kid.ref) : inlineChildren.get(node.id)?.[inlineIndex++];
                items.push(...visit(child,depth+1));
                continue;
            }
            if(kid.mcid===undefined || kid.pageRef && kid.pageRef!==pageRef) continue;
            for(const item of tags.get((kid.streamRef ?? '')+':'+kid.mcid) ?? []){
                if(!selected.has(item)){
                    items.push({...item,structureElementId:node.id});
                    selected.add(item);
                }
            }
        }
        return node.actualText!==undefined && items.length
            ? substitutePdfTextItems(items,node.actualText).map(item=>({...item,structureElementId:node.id})) : items;
    }
    const ordered=elements.filter(item=>!item.treeParentId).flatMap(item=>visit(item,0));
    const unmatched=text.filter(item=>!selected.has(item));
    if(selected.size){
        let line=-1;
        let priorTag;
        const tagged=ordered.map(item=>{
            const tag=item.semanticTag;
            const key=tag?.mcid===undefined ? undefined : (tag.streamRef??'')+':'+tag.mcid;
            if(key===undefined || key!==priorTag) line++;
            priorTag=key;
            return {...item,readingLine:line};
        });
        const leftovers=inferLineOrder(unmatched).items.map(item=>({...item,readingLine:item.readingLine+line+1}));
        return {
            items:ocrWordSpacing(tagged.concat(leftovers)),
            readingOrder:{source:'structure',confidence:unmatched.length ? 'partial' : 'authored'},
        };
    }
    const inferred=inferLineOrder(text);
    return {items:ocrWordSpacing(inferred.items),readingOrder:{source:'geometry',confidence:inferred.confidence}};
}
