// @ts-nocheck
import { IDENTITY_PDF_MATRIX } from '../geometry/pdfGeometry.js';
import { appendPdfHitPath } from './pdfGlyphHitGeometry.js';

export const pdfVectorShapeKey = 'EchoInkVectorShape';

const pathParts=new Set(['moveTo','lineTo','curveTo','closePath','rectangle']);
const paintOps=new Set(['fill','stroke','fillStroke']);
export function createPdfPathHitCollector() {
    const items=[];
    const stack=[];
    let clips=[];
    let draft;
    let serializedPoints=0;
    const reserveHit = pointCount => {
        if (!clips) return undefined;
        const points = clips.reduce((total, clip) => total + clip.points.length, pointCount);
        if (serializedPoints + points > 320_000) return undefined;
        serializedPoints += points;
        return clips;
    };
    return {
        items,
        reserveHit,
        stack(operator) {
            if (operator==='q') stack.push(clips);
            else if (operator==='Q') clips=stack.length ? stack.pop() : [];
        },
        observe(commands,state,reference,operatorIndex,span,vectorLayer,paintOrder,astSelection) {
            for (const command of commands) {
                if (command.type==='beginPath') {
                    draft={reference,first:operatorIndex,span,matrix:[...state.ctm],points:[],free:false,astSelection};
                    continue;
                }
                if (!draft) continue;
                if (pathParts.has(command.type)) {
                    if (draft.points.length>14_000 || reference!==draft.reference || state.ctm.some((value,index)=>value!==draft.matrix[index])) {
                        draft.invalid=true;
                        continue;
                    }
                    appendPdfHitPath(draft.points,command,IDENTITY_PDF_MATRIX);
                    draft.free ||= command.type==='lineTo' || command.type==='curveTo';
                }
                if (paintOps.has(command.type)) {
                    const supported=draft.free && !draft.invalid && draft.reference && draft.reference===reference && !state.softMask && clips;
                    const fill=command.type!=='stroke' && state.fillAlpha>0 ? command.rule : undefined;
                    const stroke=command.type!=='fill' && state.strokeAlpha>0 ? {
                        width:state.lineWidth,cap:state.lineCap,join:state.lineJoin,miter:state.miterLimit,
                        dash:state.dashArray,phase:state.dashPhase,
                    } : undefined;
                    if (supported && items.length<4000 && (fill || stroke)) {
                        const usedClips = reserveHit(draft.points.length);
                        if (usedClips) {
                            items.push({points:draft.points,matrix:draft.matrix,fill,stroke,clips:usedClips,
                                source:{streamObjectNumber:reference.objectNumber,streamGenerationNumber:reference.generationNumber,
                                    startOperatorIndex:draft.first,operatorIndex,start:draft.span.start,end:span.end,paintOrder,
                                    ...astSelection,
                                    ...(draft.astSelection ? { startNodeId:draft.astSelection.nodeId } : {}),
                                    ...(vectorLayer ? { vectorLayer:true } : {})},
                            });
                        }
                    }
                }
                if (command.type==='clip' && clips) {
                    clips=draft.invalid || clips.length>=64 ? null
                        : [...clips,{points:draft.points,matrix:draft.matrix,rule:command.rule}];
                }
            }
            if (commands.some(command=>paintOps.has(command.type) || command.type==='endPath')) draft=undefined;
        },
    };
}
