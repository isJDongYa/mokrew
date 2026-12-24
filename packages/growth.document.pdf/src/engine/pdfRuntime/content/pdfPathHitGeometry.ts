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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfContentSourceSpan, PdfGraphicsState, PdfGlyphPathCommand, PdfMatrix, PdfHitClip, PdfPathHit, PdfContentOwner, PdfHitSource, PdfRenderOpSnapshot } from '../pdfTypes.js';
import { IDENTITY_PDF_MATRIX } from '../geometry/pdfGeometry.js';
import { appendPdfHitPath } from './pdfGlyphHitGeometry.js';

export const pdfVectorShapeKey = 'MokrewVectorShape';

const pathParts=new Set(['moveTo','lineTo','curveTo','closePath','rectangle']);
const paintOps=new Set(['fill','stroke','fillStroke']);
export function createPdfPathHitCollector(inspectRectangles=false) {
    type Selection = Pick<PdfHitSource, 'nodeId' | 'documentId' | 'revision' | 'formPath' | 'groupId'>;
    interface Draft {
        reference?: PdfContentOwner;
        first:number;
        span:PdfContentSourceSpan;
        matrix:PdfMatrix;
        points:number[];
        free:boolean;
        vertices:boolean;
        invalid?:boolean;
        astSelection?:Selection;
    }
    const items: PdfPathHit[]=[];
    let stack: (PdfHitClip[] | null)[]=[];
    let clips: PdfHitClip[] | null=[];
    let textClip: number[] | null | undefined;
    let draft: Draft | undefined;
    let serializedPoints=0;
    const reserveHit = (pointCount: number) => {
        if (!clips) return undefined;
        const points = clips.reduce((total, clip) => total + clip.points.length, pointCount);
        if (serializedPoints + points > 320_000) return undefined;
        serializedPoints += points;
        return clips;
    };
    return {
        items,
        reserveHit,
        // A form is isolated from its caller, except for inherited clips.
        // Keep one page-wide object and point budget across all invocations.
        enterForm(box?: PdfHitClip) {
            const saved={clips,draft,stack,textClip};
            clips=(clips && box && clips.length<64 ? [...clips,box] : null);
            stack=[];
            draft=undefined;
            textClip=undefined;
            return ()=>{ ({clips,draft,stack,textClip}=saved); };
        },
        beginText() { textClip=[]; },
        glyphClip(path: PdfGlyphPathCommand[],matrix: PdfMatrix) {
            if (!clips || !textClip) return;
            for (const command of path) {
                if (textClip.length>14_000) {
                    textClip=null;
                    return;
                }
                appendPdfHitPath(textClip,command,matrix);
            }
        },
        // Glyph outlines form one nonzero clipping path at ET. Intersecting
        // individual glyphs here would erase text with disjoint letters.
        endText() {
            if (textClip===null) clips=null;
            else if (textClip?.length && clips) clips=(clips.length>=64 ? null
                : [...clips,{points:textClip,matrix:IDENTITY_PDF_MATRIX,rule:'nonzero'}]);
            textClip=undefined;
        },
        stack(operator: string) {
            if (operator==='q') stack.push(clips);
            else if (operator==='Q') clips=stack.length ? stack.pop() ?? null : [];
        },
        observe(commands: PdfRenderOpSnapshot[],state: PdfGraphicsState,reference: PdfContentOwner | undefined,operatorIndex: number,span: PdfContentSourceSpan,vectorLayer: boolean,paintOrder: number,astSelection: Selection | undefined,operator: string) {
            for (const command of commands) {
                if (command.type==='beginPath') {
                    draft={...(reference !== undefined && { reference }),first:operatorIndex,span,matrix:[...state.ctm],points:[],free:false,...(astSelection !== undefined && { astSelection }),vertices:true};
                    continue;
                }
                if (!draft) continue;
                if (pathParts.has(command.type)) {
                    const matrix = draft.matrix;
                    if (draft.points.length>14_000 || reference!==draft.reference || state.ctm.some((value,index)=>value!==matrix[index])) {
                        draft.invalid=true;
                        continue;
                    }
                    if(command.type==='rectangle' || operator==='v' || operator==='y')
                        draft.vertices=false;
                    appendPdfHitPath(draft.points,command,IDENTITY_PDF_MATRIX);
                    draft.free ||= command.type==='lineTo' || command.type==='curveTo'
                        || inspectRectangles && command.type==='rectangle';
                }
                if (command.type==='fill' || command.type==='stroke' || command.type==='fillStroke') {
                    const supported=draft.free && !draft.invalid && draft.reference && draft.reference===reference && !state.softMask && clips;
                    const fill=command.type!=='stroke' && state.fillAlpha>0 ? command.rule : undefined;
                    const stroke=command.type!=='fill' && state.strokeAlpha>0 ? {
                        width:state.lineWidth,cap:state.lineCap,join:state.lineJoin,miter:state.miterLimit,
                        dash:state.dashArray,phase:state.dashPhase,
                    } : undefined;
                    if (reference && supported && items.length<4000 && (fill || stroke)) {
                        const usedClips = reserveHit(draft.points.length);
                        if (usedClips) {
                            items.push({points:draft.points,matrix:draft.matrix,...(fill !== undefined && { fill }),...(stroke !== undefined && { stroke }),clips:usedClips,
                                source:{streamObjectNumber:reference.objectNumber,streamGenerationNumber:reference.generationNumber,
                                    startOperatorIndex:draft.first,operatorIndex,start:draft.span.start,end:span.end,paintOrder,
                                    ...astSelection,
                                    ...(draft.astSelection ? { ...optionalField('startNodeId', draft.astSelection.nodeId) } : {}),
                                    ...(draft.vertices && draft.points.length<=576 && !commands.some(op=>op.type==='clip')
                                        && !astSelection?.formPath ? {vertices:true}:{}),
                                    ...(vectorLayer ? { vectorLayer:true } : {})},
                            });
                        }
                    }
                }
                if (command.type==='clip' && clips) {
                    clips=draft.invalid || clips.length>=64 ? null
                        : [...clips,{points:draft.points,matrix:draft.matrix,rule:command.rule,
                            ...(reference && draft.reference===reference && astSelection?.nodeId && !astSelection.formPath ? {
                                source:{streamObjectNumber:reference.objectNumber,streamGenerationNumber:reference.generationNumber,
                                    startOperatorIndex:draft.first,operatorIndex,start:draft.span.start,end:span.end,
                                    ...astSelection,...optionalField('startNodeId', draft.astSelection?.nodeId),clip:true}
                            }:{})}];
                }
            }
            if (commands.some(command=>paintOps.has(command.type) || command.type==='endPath')) draft=undefined;
        },
    };
}
