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
import type { CharacterReplacement } from './slide-command.js';
import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

export type ReviewBlock = {
  slideId: string; shapeId: string; cellId?: string; paragraphs: Fields[];
};

export function reviewBlocks(page:Fields, shapes = records(page.elements), cells?:Fields[]):ReviewBlock[] {
  const slideId = stringValue(page.id);
  const seen = new Set<string>();
  const collect = (shape:Fields):ReviewBlock[] => {
    const shapeId = stringValue(shape.id);
    const locks = object(shape.locks);
    if (!shapeId || seen.has(shapeId) || locks.noTextEdit || locks.noSelect || shape.hidden) return [];
    seen.add(shapeId);
    if (shape.type==='table') {
      const targets = cells ?? records(shape.rows).flatMap(row=>records(row.cells));
      return targets.filter(cell=>cell.id && !cell.verticalMerge && !cell.horizontalMerge)
        .map(cell=>({slideId,shapeId,cellId:stringValue(cell.id),paragraphs:records(object(cell.textBody).paragraphs)}));
    }
    const nested = records(shape.children).flatMap(collect);
    const paragraphs = records(object(shape.textBody).paragraphs);
    if (paragraphs.length) nested.unshift({slideId,shapeId,paragraphs});
    return nested;
  };
  return shapes.flatMap(collect);
}

// Field, formula and action runs are preserved. Native character replacements
// count breaks and fields, but omit the separate math nodes.
export function reviewEdits(paragraphs:Fields[], convert:(value:string)=>string, range?:{start:number;end:number}): CharacterReplacement[] {
  const replacements:CharacterReplacement[]=[];
  let offset=0;
  paragraphs.forEach((p,paragraphIndex)=>{
    let nativeIndex=0;
    for(const run of records(p.runs)) {
      const expected=stringValue(run.text);
      const start=range ? Math.max(0,range.start-offset) : 0;
      const end=range ? Math.min(expected.length,range.end-offset) : expected.length;
      offset += run.break ? 1 : expected.length;
      if(run.math)continue;
      const runIndex=nativeIndex++;
      if(start>=end || run.field || run.fieldId || run.fieldType || run.break || run.hyperlink || run.href ||
        run.action || run.clickAction || run.hoverAction)continue;
      const text=expected.slice(0,start)+convert(expected.slice(start,end))+expected.slice(end);
      if(text!==expected)replacements.push({paragraphIndex,runIndex,expected,text});
    }
    offset++;
  });
  return replacements;
}

export function reviewCommand(block:ReviewBlock,replacements:CharacterReplacement[]) {
  const { slideId,shapeId,cellId }=block;
  return {kind:cellId?'presentation.setTableCellCharacters':'presentation.setShapeTextCharacters',
    slideId,shapeId,...(cellId?{cellId}:{}),replacements};
}
