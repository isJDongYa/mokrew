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
import { isList, isObject, object } from '@mokrew/contracts/field-values';
// Assistive reading and copy share this projection. Never sort the drawing
// tree or expose child text twice when a group has a spoken description.
type Fields = Readonly<Record<string, unknown>>;
const records = (v: unknown): Fields[] => isList(v) ? v.filter(isObject) : [];
const value = (v: unknown) => typeof v === 'string' ? v.trim() : '';

function spokenContent(shape: Fields, alternative: string) {
  const languages = new Set<string>();
  const body = (node: Fields) => {
    const source = object(node.textBody);
    for (const p of records(source.paragraphs)) {
      for (const run of records(p.runs)) {
        const language = value(run.language ?? p.language);
        if (language && languages.size < 32) languages.add(language);
      }
    }
    return value(node.text) || value(source.text);
  };
  let text: string;
  if (shape.type === 'table') {
    text = records(shape.rows).map(row => records(row.cells)
      .filter(cell => !cell.horizontalMerge && !cell.verticalMerge).map(body).join('\t'))
      .filter(line => line.trim()).join('\n') || alternative;
  } else if (shape.type === 'group') text = alternative;
  else if (shape.type === 'chart') text = value(shape.title) || body(shape) || alternative;
  else text = body(shape) || alternative;
  return { text, languages:[...languages] };
}

export function pptxReadingOrder(elements: readonly Fields[]) {
  const items: {
    shapeId:string; position:number; groupPath:readonly string[]; order?:number;
    excluded?:string; decorative:boolean; hidden:boolean; text:string; languages:string[];
    alternative?:string; role:string; headerRow?:boolean; headerColumn?:boolean;
  }[] = [];
  let sequence = 0;
  function visit(shapes:readonly Fields[], groupPath:readonly string[], inherited?:string) {
    for (const [position, shape] of shapes.entries()) {
      const shapeId = value(shape.id);
      if (!shapeId) continue;
      const hidden = shape.hidden === true, decorative = shape.decorative === true;
      const alternative = value(shape.description) || value(shape.title);
      const placeholder = value(object(shape.placeholder).type);
      const role = ['title','ctrTitle'].includes(placeholder) ? 'title' : value(shape.type);
      const excluded = inherited ?? (hidden ? 'hidden' : decorative ? 'decorative'
        : shape.type === 'content-part' ? 'content-part' : undefined);
      const content = excluded ? {text:'', languages:[]} : spokenContent(shape, alternative);
      const reason = excluded ?? (!content.text ? (shape.type === 'group' ? 'group-children' : 'empty') : undefined);
      items.push({shapeId, position, groupPath, role, hidden, decorative, ...content,
        ...(reason ? {excluded:reason} : {order:++sequence}),
        ...(!excluded && alternative ? {alternative} : {}),
        ...(shape.type === 'table' ? {headerRow:shape.firstRow === true, headerColumn:shape.firstColumn === true} : {}) });
      if (shape.type === 'group') visit(records(shape.children), [...groupPath, shapeId],
        excluded ? (inherited ?? 'parent-' + excluded) : alternative ? 'parent-description' : undefined);
    }
  }
  visit(elements, []);
  return items;
}

export function pptxReadingText(elements: readonly Fields[]): string {
  return pptxReadingOrder(elements).filter(item => item.order !== undefined).map(item => item.text).join('\n');
}
