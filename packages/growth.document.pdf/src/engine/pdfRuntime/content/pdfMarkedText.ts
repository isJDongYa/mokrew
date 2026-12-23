import type { PdfMatrix, PdfPageOperationSnapshot, PdfTextItemSnapshot } from '../pdfTypes.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { privateValue } from '../privateEntries.js';
import { pdfShapeMap } from './pdfShapedSpan.js';

// ActualText by itself never grants editability. Only recognise a complete
// native positioned span. The writer checks its raw instructions again.
function attachShapedSpan(item: Record<string, any>,runs: any[],properties: Record<string, unknown>) {
    if(!properties || !runs.length)return;
    const shape=pdfShapeMap(item.text,properties,runs.length);
    const anchor=runs[0],target=anchor.editTarget;
    if(!shape || !target || runs.some((run,i)=>run.nativeEditRestriction!=='shaped-cluster' ||
        !run.paintsVisibleInk || run.fontName!==anchor.fontName || run.sourceCodes?.length!==1 ||
        run.sourceCodes[0].cid!==i+1 || run.editTarget?.operatorIndex!==target.operatorIndex+2*i ||
        run.editTarget.streamObjectNumber!==target.streamObjectNumber ||
        run.editTarget.streamGenerationNumber!==target.streamGenerationNumber)) return;
    const [a,b,c,d,x,y]=anchor.transform;
    const [u,v]=shape.first;
    item.x=x-a*u-c*v;
    item.y=y-b*u-d*v;
    item.width=shape.advance*Math.hypot(a,b);
    item.height=anchor.height;
    item.transform=[a,b,c,d,item.x,item.y];
    item.shaped=true;
    item.clusters=shape.clusters.map(cluster=>{
        const {start,end,glyphStart,glyphEnd}=cluster;
        const glyphs=runs.slice(glyphStart,glyphEnd).map(g=>({
            origin:[g.x,g.y],width:g.width,code:g.sourceCodes[0].hex,
        }));
        return {...cluster,text:item.text.slice(start,end),glyphs};
    });
    item.compoundGlyphRanges=shape.clusters.filter(c=>c.end>c.start+1).map(c=>[c.start,c.end]);
    item.nativeEditRestriction='shaped-cluster';
    item.editTarget=target;
    item.editorAppearance=anchor.editorAppearance;
    if(anchor.style)item.style=anchor.style;
    if(anchor.astSelection)item.astSelection={...anchor.astSelection,start:0,end:item.text.length};
}

const points=(a: number,b: number,c: number,d: number) => [[a,b],[c,b],[a,d],[c,d]];
const transformed=(matrix: number[],x: number,y: number)=>[matrix[0]!*x+matrix[2]!*y+matrix[4]!,matrix[1]!*x+matrix[3]!*y+matrix[5]!];
function expand(box: number[],x: number,y: number){
    return box ? [Math.min(box[0]!,x),Math.min(box[1]!,y),Math.max(box[2]!,x),Math.max(box[3]!,y)] : [x,y,x,y];
}
function coordinatesOfPaint(operator: string, operands: any[]) {
    if(operator==='re'){
        const [x,y,w,h]=operands;
        return points(x,y,x+w,y+h);
    }
    if(operator==='Do' || operator==='BI') return points(0,0,1,1);
    if(['m','l','c','v','y'].includes(operator)){
        return Array.from({length:operands.length/2},(_,i)=>operands.slice(i*2,i*2+2));
    }
    return [];
}
export function substitutePdfTextItems(items: any[], actualText: string, bounds?: any[], provenance?: any) {
    if(actualText==='') return [];
    for(const item of items){
        bounds=expand(bounds!,item.x,item.y);
        bounds=expand(bounds,item.x+item.width,item.y+item.height);
    }
    const [x,y,right,upper]=bounds ?? [0,0,1,1];
    const source=items[0];
    // ActualText is a logical replacement, possibly for many glyph sequences.
    // Retain the painted anchors without granting a single editable text target.
    const nativeSources=items.flatMap(item=>item.nativeSources ??
        (item.astSelection || item.contentSource ? [{selection:item.astSelection,origin:item.contentSource}] : []));
    return [{
        ...(nativeSources.length ? {nativeSources} : {}),
        text:actualText,x,y,width:Math.max(1,right-x),height:Math.max(1,upper-y),
        fontName:source?.fontName??'',fontSize:source?.fontSize??12,
        transform:source?.transform ?? [1,0,0,1,x,y],
        glyphOutlineStatus:source?.glyphOutlineStatus ?? 'not-painted',
        ...(source?.fontSource ? {fontSource: source.fontSource} : {}),
        ...(provenance ?? source?.semanticTag ? {semanticTag:provenance ?? source.semanticTag} : {}),
        actualText,
        ...(source?.language !== undefined ? {language:source.language} : {}),
        ...(items.length && items.every(item=>item.paintsVisibleInk===false) ? {paintsVisibleInk:false} : {}),
        ...(items.length ? {nativeText:items.map(item=>item.nativeText ?? item.text).join('')} : {}),
    }];
}
export function createPdfMarkedTextState(){
    const stack: any[]=[];
    let floor=0;
    return {
        begin(record: PdfPageOperationSnapshot,items: PdfTextItemSnapshot[],visible: boolean,language: string | undefined){
            if(!record) return;
            const mark=record.markedContent;
            const scope=record.scope;
            const source=scope?.contentReference?.join(':');
            const owner=scope?.resources?.at(-1)?.objectNumber;
            const nested=scope?.resources?.at(-1);
            stack.push({
                point:items.length,items,visible,
                actualText:mark?.actualText,
                shape:mark?.tag==='Span' && mark?.properties?.MokrewShape===1 ? mark.properties : undefined,
                language,
                segments:0,
                artifact:mark?.tag==='Artifact',
                editorStyle:Array.isArray(privateValue(mark?.properties, 'MokrewTypography')) ? {
                    underline:mark!.properties.Underline===true, strike:mark!.properties.Strike===true,
                } : undefined,
                mcid:Number.isSafeInteger(mark?.properties?.MCID) ? mark!.properties.MCID : undefined,
                streamRef:source ?? (owner!==undefined ? [owner,nested.generationNumber].join(':') : undefined),
                local:!scope?.resources?.length,
                bounds:null,
            });
        },
        end(){
            if(stack.length<=floor) return;
            const frame=stack.pop();
            if(frame.actualText===undefined || !frame.visible || frame.artifact) return;
            const runs=frame.items.slice(frame.point);
            const tag=frame.mcid===undefined ? runs[0]?.semanticTag : {
                mcid:frame.mcid,streamRef:frame.streamRef,local:frame.local,
            };
            const replacements=substitutePdfTextItems(runs,frame.actualText,frame.bounds,tag);
            for (const item of replacements) {
                if(frame.local)attachShapedSpan(item,runs,frame.shape);
                const language=frame.language ?? stack.findLast(entry=>entry.language!==undefined)?.language;
                if (language!==undefined) item.language=language;
                if (!runs.length && frame.pathPaint) {
                    (item as Record<string, any>).vectorAlternative={nodeId:frame.paintNode,streamRef:frame.streamRef,segments:frame.segments,operatorIndex:frame.paintIndex};
                }
            }
            frame.items.splice(frame.point,runs.length,...replacements);
        },
        observe(operator: string,operands: PdfValue[],matrix: PdfMatrix,operatorIndex?: number,nodeId?: string){
            const active=stack.filter(entry=>entry.visible && entry.actualText!==undefined);
            if(!active.length) return;
            if (['l','v','c','y'].includes(operator)) for (const frame of active) frame.segments++;
            if (['f','F','f*','B','B*','b','b*','S','s'].includes(operator)) for (const frame of active) {
                frame.pathPaint=true;
                frame.paintIndex=operatorIndex;
                frame.paintNode=nodeId;
            }
            for(const [x,y] of coordinatesOfPaint(operator,operands)){
                const [u,v]=(transformed(matrix,x,y)) as [number, number];
                for(const frame of active) frame.bounds=expand(frame.bounds,u,v);
            }
        },
        tag(){
            const artifact=stack.some(entry=>entry.artifact);
            const frame=stack.findLast(entry=>entry.mcid!==undefined);
            const language=stack.findLast(entry=>entry.language!==undefined)?.language;
            if(!frame && !artifact && language===undefined) return undefined;
            return {...(frame ? {mcid:frame.mcid,streamRef:frame.streamRef,local:frame.local} : {}),
                ...(artifact ? {artifact} : {}),...(language!==undefined ? {language} : {})};
        },
        editorStyle(){
            return stack.findLast(entry=>entry.editorStyle)?.editorStyle;
        },
        enterNested(){
            const previous=floor;
            floor=stack.length;
            return ()=>{stack.length=floor;floor=previous;};
        },
    };
}
