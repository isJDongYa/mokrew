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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { isPair } from '@mokrew/contracts/pdf-values';
import { officeAnchor } from '@mokrew/contracts/references';
import { object as fields, records as list, type Fields } from '@mokrew/contracts/field-values';
import { readPdfAgentAst } from './pdfAgentAst.js';

const text = (value: unknown): string => typeof value === 'string' ? value : '';
const unavailable = () => new Error('文档选区已失效，请重新选择');

const pdfGraphemes = new Intl.Segmenter('und',{granularity:'grapheme'});

function pdfBoundary(item:Fields|undefined,offset:number) {
  const value=text(item?.text);
  if (!item || !Number.isSafeInteger(offset) || offset<0 || offset>value.length) throw unavailable();
  if (offset===0 || offset===value.length) return;
  if (pdfGraphemes.segment(value).containing(offset)?.index!==offset ||
      (isList(item.glyphs) && !list(item.glyphs).some(glyph=>glyph.start===offset)) ||
      (isList(item.compoundGlyphRanges) && item.compoundGlyphRanges.some(span=>
        isPair(span) && span[0]<offset && span[1]>offset))) throw unavailable();
}

function pdfTargetIndex(items: Fields[], address: Fields): number {
  return items.findIndex(item => {
    const source = { ...item, ...fields(item.source), ...fields(item.astSelection), ...fields(item.editTarget) };
    if (address.revision !== undefined && address.revision !== source.revision) return false;
    if (address.occurrenceId !== undefined && address.occurrenceId !== source.occurrenceId) return false;
    if (address.nodeId) {
      return address.nodeId === source.nodeId && (!address.documentId || address.documentId === source.documentId)
        && (address.streamIndex === undefined || address.streamIndex === source.streamIndex)
        && (address.textOperandIndex === undefined || address.textOperandIndex === source.textOperandIndex);
    }
    const keys = ['occurrenceId', 'id', 'key', 'objectRef', 'ref', 'name', 'resourceId', 'streamObjectNumber',
      'streamGenerationNumber', 'operatorIndex', 'textOperandIndex', 'paintOrder', 'formName']
      .filter(key => address[key] !== undefined);
    return keys.length > 0 && keys.every(key => isList(address[key])
      ? JSON.stringify(address[key]) === JSON.stringify(source[key]) : address[key] === source[key]);
  });
}

export function readPdfReferenceSelection(
  ast: Parameters<typeof readPdfAgentAst>[0],
  value: unknown,
  options: Parameters<typeof readPdfAgentAst>[2],
): string {
  const anchor = officeAnchor(value);
  if (anchor.format !== 'pdf') throw unavailable();
  const targets = anchor.targets ?? [];
  const starts = targets.filter(item => item.type === 'text-anchor');
  const ends = targets.filter(item => item.type === 'text-focus');
  if (starts.length !== ends.length || starts.length > 1) throw unavailable();
  const [start] = starts, [end] = ends;
  const anchorPage = Number(start?.address.pageNumber ?? anchor.page);
  const focusPage = Number(end?.address.pageNumber ?? anchor.page);
  if (![anchorPage, focusPage].every(n => Number.isSafeInteger(n) && n >= 1 && n <= ast.pages.length)
    || ![anchorPage, focusPage].includes(anchor.page)) throw unavailable();
  const read = (pageNumber: number): { page: Fields; fields: Fields[]; runs: Fields[] } => {
    const nodeId = itemAt(ast.pages, pageNumber - 1).meta.nodeId;
    const snapshot = fields(readPdfAgentAst(ast, { scope: 'selection', page: pageNumber }, options));
    const page = list(snapshot.pages).find(item => item.pageNumber === pageNumber);
    if (!page) throw unavailable();
    return {
      page: { ...page, nodeId, revision: ast.revision, documentId: ast.documentId },
      fields: list(snapshot.formFields), runs: list(page.textItems),
    };
  };
  const { page, fields: formFields, runs } = read(anchor.page);
  if (anchor.rect && (anchor.rect.width < 0 || anchor.rect.height < 0)) throw unavailable();
  const objects: Record<string, Fields[]> = {
    page: [page], annotation: list(page.annotations), field: formFields,
    image: list(page.images), path: list(page.pathHits), form: list(page.formHits),
  };
  for (const item of targets) {
    if (item.type !== 'text-anchor' && item.type !== 'text-focus' && item.address.pageNumber !== undefined
      && item.address.pageNumber !== anchor.page) throw unavailable();
    if (item.address.documentId !== undefined && item.address.documentId !== ast.documentId) throw unavailable();
    if (item.address.revision !== undefined && item.address.revision !== ast.revision) throw unavailable();
    const candidates = objects[item.type];
    if (candidates && Object.keys(item.address).length && pdfTargetIndex(candidates, item.address) < 0) throw unavailable();
  }
  if (start && end) {
    const pages:string[] = [];
    for (let n = Math.min(anchorPage,focusPage); n <= Math.max(anchorPage,focusPage); n++) {
      const items = n === anchor.page ? runs : read(n).runs;
      const point = (address:Fields) => {
        const index = pdfTargetIndex(items,address);
        const offset = Number(address.offset);
        pdfBoundary(items[index],offset);
        return {index,offset};
      };
      const points = [n === anchorPage ? point(start.address) : undefined, n === focusPage ? point(end.address) : undefined];
      if (!items.length) continue;
      const [left,right] = [
        points[0] ?? (anchorPage < n ? {index:0,offset:0} : {index:items.length-1,offset:text(items.at(-1)?.text).length}),
        points[1] ?? (focusPage < n ? {index:0,offset:0} : {index:items.length-1,offset:text(items.at(-1)?.text).length}),
      ].sort((a,b)=>a.index-b.index || a.offset-b.offset);
      if (!left || !right) throw unavailable();
      let excerpt = '';
      for (let i = left.index; i <= right.index; i++) {
        const item = itemAt(items, i);
        if (i !== left.index) excerpt += item.readingLine !== items[i-1]?.readingLine ? '\n' : item.spaceBefore ? ' ' : '';
        excerpt += text(item.text).slice(i === left.index ? left.offset : 0, i === right.index ? right.offset : undefined);
      }
      pages.push(excerpt);
    }
    return pages.join('\n');
  }
  const selected = targets.filter(item => item.type === 'text').map(item => {
    const index = pdfTargetIndex(runs, item.address);
    if (index < 0) throw unavailable();
    return itemAt(runs, index);
  });
  if (!anchor.text) return selected.map(run=>text(run.text)).join('\n');
  if (anchor.text.start>anchor.text.end) throw unavailable();
  pdfBoundary(selected[0],anchor.text.start);
  pdfBoundary(selected[0],anchor.text.end);
  return text(itemAt(selected, 0).text).slice(anchor.text.start, anchor.text.end);
}
