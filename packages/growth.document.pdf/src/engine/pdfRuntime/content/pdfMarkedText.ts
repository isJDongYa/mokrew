// @ts-nocheck
const points=(a,b,c,d) => [[a,b],[c,b],[a,d],[c,d]];
const transformed=(matrix,x,y)=>[matrix[0]*x+matrix[2]*y+matrix[4],matrix[1]*x+matrix[3]*y+matrix[5]];
function expand(box,x,y){
    return box ? [Math.min(box[0],x),Math.min(box[1],y),Math.max(box[2],x),Math.max(box[3],y)] : [x,y,x,y];
}
function coordinatesOfPaint(operator, operands) {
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
export function substitutePdfTextItems(items, actualText, bounds, provenance) {
    if(actualText==='') return [];
    for(const item of items){
        bounds=expand(bounds,item.x,item.y);
        bounds=expand(bounds,item.x+item.width,item.y+item.height);
    }
    const [x,y,right,upper]=bounds ?? [0,0,1,1];
    const source=items[0];
    return [{
        text:actualText,x,y,width:Math.max(1,right-x),height:Math.max(1,upper-y),
        fontName:source?.fontName??'',fontSize:source?.fontSize??12,
        transform:source?.transform ?? [1,0,0,1,x,y],
        glyphOutlineStatus:source?.glyphOutlineStatus ?? 'not-painted',
        ...(source?.fontSource ? {fontSource: source.fontSource} : {}),
        ...(provenance ?? source?.semanticTag ? {semanticTag:provenance ?? source.semanticTag} : {}),
        actualText,
        ...(items.length ? {nativeText:items.map(item=>item.nativeText ?? item.text).join('')} : {}),
    }];
}
export function createPdfMarkedTextState(){
    const stack=[];
    let floor=0;
    return {
        begin(record,items,visible){
            if(!record) return;
            const mark=record.markedContent;
            const scope=record.scope;
            const source=scope?.contentReference?.join(':');
            const owner=scope?.resources?.at(-1)?.objectNumber;
            const nested=scope?.resources?.at(-1);
            stack.push({
                point:items.length,items,visible,
                actualText:mark?.actualText,
                artifact:mark?.tag==='Artifact',
                editorStyle:Array.isArray(mark?.properties?.EchoInkTypography) ? {
                    underline:mark.properties.Underline===true, strike:mark.properties.Strike===true,
                } : undefined,
                mcid:Number.isSafeInteger(mark?.properties?.MCID) ? mark.properties.MCID : undefined,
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
            frame.items.splice(frame.point,runs.length,...substitutePdfTextItems(runs,frame.actualText,frame.bounds,tag));
        },
        observe(operator,operands,matrix){
            const active=stack.filter(entry=>entry.visible && entry.actualText!==undefined);
            if(!active.length) return;
            for(const [x,y] of coordinatesOfPaint(operator,operands)){
                const [u,v]=transformed(matrix,x,y);
                for(const frame of active) frame.bounds=expand(frame.bounds,u,v);
            }
        },
        tag(){
            const artifact=stack.some(entry=>entry.artifact);
            const frame=stack.findLast(entry=>entry.mcid!==undefined);
            if(!frame) return artifact ? {artifact} : undefined;
            return {mcid:frame.mcid,streamRef:frame.streamRef,local:frame.local,...(artifact ? {artifact} : {})};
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
