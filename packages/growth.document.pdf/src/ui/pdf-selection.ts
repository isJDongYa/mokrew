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
import { pdfNativeEditNotice } from './pdf-inline-text.js';
import type { PdfObjectPick } from './pdf-object-picks.js';
import { optionalField, object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

export type PdfSelectedWidget = { field: Fields; widget: Fields };
export type PdfSelection = {
  page: number;
  point?: { x: number; y: number };
  box?: { x: number; y: number; width: number; height: number };
  quadPoints?: number[];
  selectedArea?: boolean;
  selectedText?: boolean;
  suggestionQuads?: number[];
  textRange?: { start: number; end: number };
  nativeTextRange?: { anchor:{ item: Fields; offset: number }; focus:{ item: Fields; offset: number } };
  textStyleRanges?: readonly {text:Fields;start:number;end:number}[];
  text?: Fields;
  textBlocks?: readonly Fields[];
  image?: Fields;
  path?: Fields;
  form?: Fields;
  objects?: readonly PdfObjectPick[];
  annotation?: Fields;
  field?: Fields;
  fieldWidgets?: readonly PdfSelectedWidget[];
};

export function pdfNativeTextSelection(pdfTarget: PdfSelection) {
  const range = pdfTarget.textRange;
  const source = text(pdfTarget.text?.text);
  const target = obj(pdfTarget.text?.editTarget);
  return range && range.end > range.start && range.end <= source.length && Object.keys(target).length && !pdfNativeEditNotice(pdfTarget.text)
    ? { range, source, target, pageNumber: pdfTarget.page, selected: source.slice(range.start, range.end),
      blockId: text(pdfTarget.text?.textBlockId) } : undefined;
}

export function pdfSelectionCaption(selection: PdfSelection): Caption | undefined {
  const fields=selection.fieldWidgets?.length ?? 0;
  if (fields>1) return ['已选 '+fields+' 个字段',fields+' fields selected'];
  const blocks=selection.textBlocks?.length ?? 0;
  if (blocks>1) return ['已选 '+blocks+' 个文字块',blocks+' text blocks selected'];
  const count=selection.objects?.length ?? 0;
  if (count>1) return ['已选 ' + count + ' 个对象', count + ' objects selected'];
  if (selection.field) return ['表单字段', 'Form field'];
  if (selection.annotation) {
    if(selection.annotation.subtype==='Link')return ['链接','Link'];
    const flags=number(selection.annotation.flags);
    if (flags & 64) return ['只读批注','Read-only annotation'];
    if (flags & 128) return ['批注已锁定','Locked annotation'];
    if (flags & 512) return ['批注内容已锁定','Annotation contents locked'];
    return ['批注', 'Annotation'];
  }
  if (selection.text) return selection.text.source === 'ocr' ? ['识别文字', 'Recognized text'] : ['原生文字', 'Native text'];
  if (selection.image) return ['图片', 'Image'];
  if (selection.form) return ['复用图形', 'Form XObject'];
  if (selection.path) return ['自由路径','Drawing path'];
  if (selection.selectedArea) return ['区域', 'Area'];
  return undefined;
}

export function samePdfEditorNode(previous: unknown, current: unknown): boolean {
  const left = obj(previous), right = obj(current);
  return typeof left.nodeId === 'string' && left.documentId === right.documentId && left.nodeId === right.nodeId
    && left.streamIndex === right.streamIndex && left.textOperandIndex === right.textOperandIndex;
}

export function restorePdfSelection(prior: PdfSelection, projection: Fields, formFields: unknown): PdfSelection | undefined {
  const { page } = prior;
  if (prior.image) {
    const image = list(projection.images).find(item => samePdfEditorNode(prior.image?.editTarget, item.editTarget)
      || typeof prior.image?.occurrenceId === 'string' && prior.image.occurrenceId === item.occurrenceId);
    if (image) return {page,image};
  } else if (prior.text) {
    const documentId = obj(prior.text.editTarget).documentId;
    const items = list(projection.textItems).filter(item => {
      const id = obj(item.editTarget).documentId;
      return documentId === undefined || id === undefined || documentId === id;
    });
    if (prior.nativeTextRange && prior.textStyleRanges?.length) {
      const locate=({item,offset}: {item:Fields;offset:number})=>{
        if (!Number.isInteger(offset) || offset < 0 || typeof item.text !== 'string' || offset > item.text.length) return;
        const survivor=items.find(text=>samePdfEditorNode(item.editTarget,text.editTarget));
        if (survivor?.text === item.text) return {item:survivor,offset};
        const editedRange=prior.textStyleRanges?.find(range=>samePdfEditorNode(range.text.editTarget,item.editTarget));
        if (survivor && editedRange && survivor.text===String(item.text).slice(editedRange.start,editedRange.end)
          && offset>=editedRange.start && offset<=editedRange.end) {
          return {item:survivor,offset:offset-editedRange.start};
        }
        if (typeof item.textBlockId!=='string' || typeof item.textBlockStart!=='number') return;
        const position=item.textBlockStart+offset;
        const run=items.find(text=>text.textBlockId===item.textBlockId && typeof text.textBlockStart==='number'
          && typeof text.text==='string' && position>=text.textBlockStart && position<=text.textBlockStart+text.text.length);
        if (run) return {item:run,offset:position-number(run.textBlockStart)};
        return undefined;
      };
      const anchor=locate(prior.nativeTextRange.anchor),focus=locate(prior.nativeTextRange.focus);
      if (anchor && focus) {
        const a=items.indexOf(anchor.item),b=items.indexOf(focus.item);
        const [first,last]=a<b || a===b && anchor.offset<=focus.offset ? [anchor,focus] : [focus,anchor];
        const ranges=items.slice(Math.min(a,b),Math.max(a,b)+1).flatMap(text=>{
          if (typeof text.text!=='string') return [];
          const start=text===first.item ? first.offset : 0;
          const end=text===last.item ? last.offset : text.text.length;
          return end>start ? [{text,start,end}] : [];
        });
        if (ranges[0]) {
          return {page,text:ranges[0].text,selectedText:true,textStyleRanges:ranges,nativeTextRange:{anchor,focus}};
        }
      }
    }
    const exact = items.filter(item => item.text === prior.text?.text && item.x === prior.text?.x && item.y === prior.text?.y);
    const run = items.find(item => samePdfEditorNode(prior.text?.editTarget, item.editTarget))
      ?? items.find(item => typeof prior.text?.textBlockId === 'string' && item.textBlockId === prior.text.textBlockId)
      ?? (exact.length === 1 ? exact[0] : undefined);
    if (run) {
      const textRange = run.text === prior.text.text ? prior.textRange : undefined;
      const nativeTextRange = textRange && prior.nativeTextRange
        ? { anchor: { item: run, offset: prior.nativeTextRange.anchor.offset },
            focus: { item: run, offset: prior.nativeTextRange.focus.offset } }
        : undefined;
      const knownBlocks=list(projection.textBlocks);
      const textBlocks=prior.textBlocks?.flatMap(block=>{
        const fresh=knownBlocks.find(item=>item.id===block.id || samePdfEditorNode(block.target,item.target));
        return fresh ? [fresh] : [];
      });
      return {page,text:run,...(textBlocks !== undefined && { textBlocks }),...(textRange ? {textRange,selectedText:true,...optionalField('nativeTextRange', nativeTextRange)} : {})};
    }
  } else if (prior.field) {
    const fields=list(formFields);
    const widgets=list(projection.annotations);
    const field = fields.find(item=>item.id===prior.field?.id);
    const widgetId = obj(prior.field.widget).id;
    const widget=widgets.find(item=>item.id===widgetId);
    const fieldWidgets=prior.fieldWidgets?.flatMap(entry=>{
      const liveField=fields.find(item=>item.id===entry.field.id);
      const liveWidget=widgets.find(item=>item.id===entry.widget.id);
      return liveField && liveWidget ? [{field:liveField,widget:liveWidget}] : [];
    });
    if (field) return {page,...(fieldWidgets !== undefined && { fieldWidgets }),field:{...field,...(widget ? {widget} : {})}};
  } else if (prior.annotation) {
    const annotation = list(projection.annotations).find(item=>item.id===prior.annotation?.id);
    if (annotation) return {page,annotation};
  }
  return undefined;
}

export function pdfTextCarets(selection:PdfSelection, edit:Fields) {
  const run=selection.text;
  // Deleting selected blocks writes several empty runs. It is an object
  // operation, so undo must not collapse the restored group to a caret.
  if (!run || typeof run.text!=='string' || selection.nativeTextRange || (selection.textBlocks?.length ?? 0)>1) return;
  const change=(edit.operation==='batch' ? list(edit.edits) : [edit]).find(item=>
    item.operation==='replaceText' && item.pageNumber===selection.page && samePdfEditorNode(run.editTarget,item.target));
  if (!change) return;
  const first=list(change.replacements)[0];
  if (typeof first?.start==='number' && typeof first.text==='string') {
    return {before:first.start,after:first.start+first.text.length};
  }
  const prior=run.text,next=change.text;
  if (typeof next!=='string' || prior===next) return;
  let start=0,end=prior.length,last=next.length;
  while (start<end && start<last && prior[start]===next[start]) start++;
  while (end>start && last>start && prior[end-1]===next[last-1]) {end--;last--}
  if (start && /[\uDC00-\uDFFF]/u.test(prior.charAt(start))) start--;
  if (last && /[\uDC00-\uDFFF]/u.test(next.charAt(last))) last++;
  return {before:start,after:last};
}
