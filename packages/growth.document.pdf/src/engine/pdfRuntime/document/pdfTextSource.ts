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
import { isList } from '@mokrew/contracts/field-values';
import type {PdfHitSource} from '../pdfTypes.js';

type RecordData=Record<string,unknown>;

// Geometry can suggest that a path contains outlines, but cannot recover the
// spelling or establish that an author intended a glyph rather than a logo.
export function unlabelledOutlines(item:{points?:number[];fill?:string;source?:PdfHitSource},labels:Set<string>) {
  const {points,source}=item;
  if (!item.fill || !points || !source || !source.nodeId) return;
  const ref=source.streamObjectNumber+':'+source.streamGenerationNumber;
  if(labels.has(ref+'/'+source.operatorIndex)) return;
  let contours=0,closed=0,segments=0,curves=0;
  for(let i=0;i<points.length;) {
    const op=points[i++];
    if(op===3){closed++;continue}
    if(op===0)contours++;
    else if(op===1)segments++;
    else if(op===2){segments++;curves++}
    else return;
    i+=op===2?6:2;
  }
  if(!closed || segments<7 || (!curves && contours<2 && segments<10)) return;
  return {sourceType:'outline-candidate',reason:'unlabelled-vector',textKnown:false,
    evidence:{kind:'geometry-only',contours,closed,segments,curves},
    nodeId:source.nodeId,startNodeId:source.startNodeId,streamRef:ref,operatorIndex:source.operatorIndex};
}

export function nonNativeChoices(reason:string,base:RecordData,rect:unknown) {
  if (reason==='read-only' || !isList(rect) || rect.length!==4 || !rect.every(Number.isFinite)) return [];
  const [x,y]=rect;
  const note={kind:'annotation',changesNativeText:false,output:'pdf-annotation',
    edit:{operation:'addTextAnnotation',...base,x,y,width:20,height:20},required:['text']};
  if (!['image','outline','unlabelled-vector','unmapped','conflicting-map'].includes(reason)) return [note];
  // Recognition requires confirmation. Never offer an immediate write based on
  // a proposed transcript or use the text layer as the native replacement.
  return [note,{kind:'recognition',changesNativeText:false,output:'unconfirmed-candidates',
    preview:{view:'ocr',page:base.pageNumber,region:rect},confirm:{operation:'writeOcrTextLayer',output:'search-layer'}}];
}
