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
import { applyPptxTransaction } from './transaction.js';

import type { PresentationDrawing, PresentationEdit } from '../presentationTypes.js';
export type Draft = import('./transaction.js').TransactionSnapshot;

// The command planner consumes layout observations only. The session owns the
// renderer and supplies the same measurement for preflight and verification.
export type MeasureBoxes = (source: {ast: Draft['ast']; entries: Draft['sourceEntries']; snapshot: string},
  slide: import('../presentationTypes.js').PresentationSlide, signal?: AbortSignal) => readonly {
    shapeId: string; cellId?: string; inherited: boolean; fit: string; scale: number;
    lineSpaceReduction?: number; measured: boolean; limitations: readonly unknown[];
    clippedRanges: readonly unknown[]; overflow: {x: number; y: number};
    fonts: readonly {fallback?: boolean; digest?: string}[];
    lines: readonly {end?: number}[];
  }[];
type Fit = {
  page: number; shapeId: string; slideId: string; scale: number; sizes: number[];
  fontIds: string[]; breaks: number[];
};

// Measure on the current AST. Only include explicit normal AutoFit text.
// Inherited and unfamiliar content must not be converted to guessed styles.
export function planFixedText(draft: Draft, snapshot: string, measure: MeasureBoxes, omitHidden: boolean, signal?: AbortSignal) {
  const source = {ast:draft.ast,entries:draft.sourceEntries,snapshot};
  const commands: PresentationEdit[] = [], changes:Fit[] = [], blockers:string[] = [];
  const pages = draft.ast.presentation.slides;
  for (const [index,slide] of pages.entries()) {
    signal?.throwIfAborted();
    if (omitHidden && slide.hidden) continue;
    const candidates: PresentationDrawing[] = [];
    function visit(node:PresentationDrawing) {
      if (node.textBody?.properties?.overflow==='text-autofit' && node.text) candidates.push(node);
      for (const child of node.children ?? []) visit(child);
    }
    slide.elements.forEach(visit);
    if (!candidates.length) continue;
    const boxes=measure(source,slide,signal);
    for (const shape of candidates) {
      const {id:shapeId}=shape;
      if (!shape.textBody || !shape.text) continue;
      const slideId=slide.id, page=index+1;
      const match=boxes.filter(b=>!b.cellId && !b.inherited && b.shapeId===shapeId);
      const box=match[0];
      const unsafe=()=>blockers.push('无法可靠固定第 '+page+' 页对象 '+shapeId+' 的字号，请保留原始自适应。');
      if (match.length!==1 || !box || box.fit!=='text-autofit' || box.lineSpaceReduction || !box.measured ||
          box.limitations.length || box.clippedRanges.length || box.overflow.x || box.overflow.y ||
          box.fonts.some(f=>f.fallback || !f.digest) || shape.locks?.noTextEdit || shape.locks?.noSelect) {
        unsafe();
        continue;
      }
      const sizes:number[]=[];
      const edits:PresentationEdit[]=[];
      let position=0, invalid=false;
      for (const paragraph of shape.textBody.paragraphs) {
        if (paragraph.bullet || !paragraph.runs.length) invalid=true;
        for (const run of paragraph.runs) {
          const size=Math.floor((run.fontSize ?? NaN)*box.scale*100+1e-7)/100;
          if (!run.text || run.math || run.field || run.fieldId || run.fieldType || run.break || run.hyperlink ||
              run.hoverAction || !Number.isFinite(size) || size<1 || size>4000) { invalid=true; break }
          const start=position;
          position+=run.text.length;
          sizes.push(size);
          if (size!==run.fontSize) edits.push({kind:'presentation.formatTextRange',slideId,shapeId,
            range:{start,end:position},style:{fontSize:size}});
        }
        position++;
      }
      if (invalid || !sizes.length || position-1!==shape.text.length) { unsafe(); continue }
      commands.push(...edits,{kind:'presentation.setTextBoxProperties',slideId,shapeId,properties:{overflow:'none'}});
      changes.push({page,slideId,shapeId,scale:box.scale,sizes,
        fontIds:box.fonts.map(f=>f.digest).filter(digest => digest !== undefined),breaks:box.lines.map(line=>line.end ?? -1)});
    }
  }
  if (!changes.length && !blockers.length) blockers.push('未找到需要固定的自适应文字。');
  if (!blockers.length) {
    try {
      const probe=applyPptxTransaction(draft,{kind:'document.batch',commands},{...optionalField('signal', signal),dryRun:true},draft.revision);
      verifyFixedText(probe,changes,snapshot,measure,signal);
    } catch(error) {
      signal?.throwIfAborted();
      blockers.push(error instanceof Error ? error.message : String(error));
    }
  }
  return {commands,changes,blockers};
}

export function verifyFixedText(draft:Pick<Draft, "ast"|"sourceEntries">, changes:Fit[], snapshot:string, measure:MeasureBoxes, signal?:AbortSignal) {
  if (!changes.length) return;
  const source={ast:draft.ast,entries:draft.sourceEntries,snapshot};
  for (const slideId of new Set(changes.map(c=>c.slideId))) {
    const slide=draft.ast.presentation.slides.find(s=>s.id===slideId);
    if (!slide) throw new Error('固定字号的来源页面已变更。');
    const boxes=measure(source,slide,signal);
    for (const c of changes.filter(item=>item.slideId===slideId)) {
      const b=boxes.find(item=>!item.cellId && !item.inherited && item.shapeId===c.shapeId);
      if (!b || !b.measured || b.scale!==1 || b.fit!=='none' || b.clippedRanges.length || b.overflow.x || b.overflow.y ||
          b.limitations.length || b.fonts.length!==c.fontIds.length || b.fonts.some((f,i)=>f.fallback || f.digest!==c.fontIds[i]) ||
          b.lines.length!==c.breaks.length || b.lines.some((line,i)=>c.breaks[i]!==(line.end ?? -1)))
        throw new Error('固定字号后第 '+c.page+' 页对象 '+c.shapeId+' 的排版发生变化。');
    }
  }
}
