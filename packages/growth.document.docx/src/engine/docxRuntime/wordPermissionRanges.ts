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
import { isObject, isList } from '@mokrew/contracts/field-values';
import { wordPublicRanges, wordReadOnlyPermission } from '@mokrew/docx-shared/permissions';
import { canStopWordRestriction } from './editRestriction.js';

type Point = { paragraphId: string; offset: number };
type PermissionRange = { id: string; group?: string; editor?: string; colFirst?: number; colLast?: number; start: Point; end: Point };
type Block = { runs?:Array<{fieldId?:string;text?:string}>; type?: string; id?: string; text?: string; rows?: readonly { cells?: readonly { blocks?: readonly Block[] }[] }[] };
type Word = {
  blocks: readonly Block[];
  fields?: Array<{id:string;sourcePartPath:string;paragraphId:string;ordinal:number;result?:string;hiddenByParent?:boolean;nestedFieldIds?:string[]}>;
  contentControls?: Array<{ contentControlId: string; type: string | undefined; lock?: string }>;
  editableRanges?: PermissionRange[];
  settings?: Pick<import('@mokrew/document/opc/ooxml/index').OfficeWordDocumentSettings, 'documentProtection'>;
};
type Command = import('./wordTypes.js').WordDocumentEditCommand;

export function assertWordReadOnlyRangeEdit(word: Word, command: Command): void {
  const protection = word.settings?.documentProtection;
  if (!protection?.enforcement) return;
  const canStop = canStopWordRestriction(protection,command);
  if (!canStop && command.kind === 'word.setDocumentProtection') throw new Error('请先停止文档的编辑保护。');
  if (protection.edit === 'comments' || protection.edit === 'trackedChanges') {
    if (command.kind === 'word.setDocumentProtection' && command.protection === null && canStop) return;
    if (['word.addComment','word.updateComment','word.deleteComment','word.replyComment','word.setCommentResolved'].includes(String(command.kind))) return;
    if (protection.edit === 'comments') throw new Error('此文档仅允许添加、修改和管理批注。');
    if (!('materializeDirect' in command) || command.materializeDirect !== true) {
      if (command.kind === 'word.setParagraph' && !command.paragraphFormat) return;
      if (!protection.formatting && (command.kind === 'word.setRunFormat' || command.kind === 'word.setParagraphFormat')) return;
    }
    throw new Error('此文档强制修订。请保留修订标记，或先停止保护。');
  }
  if (protection.edit === 'forms') {
    if (command.kind === 'word.setDocumentProtection' && canStop) return;
    // The planner resolves the body field against this revision and accepts only
    // a value. Generic field updates must remain unavailable under protection.
    if (command.kind === 'word.fillLegacyFormField') return;
    const control = command.kind==='word.updateContentControl' && word.contentControls?.find(item => item.contentControlId === command.contentControlId);
    const editable = control && !['both', 'content'].includes(control.lock ?? '')
      && ['plain-text', 'text', 'rich-text', 'date', 'checkbox', 'dropdown', 'combo-box'].includes(control.type ?? '');
    if (command.kind === 'word.updateContentControl' && editable) return;
    throw new Error('此 Word 文档已启用窗体保护。只能填写允许编辑的内容控件。');
  }
  if (protection.edit !== 'readOnly') return;
  if (command.kind === 'word.setDocumentProtection' && canStop) return;
  // Field changes use their evaluated targets. This check runs before
  // evaluation, so the planner must validate its actual writes below.
  if (command.kind === 'word.refreshFields' && wordPublicRanges(word).length) return;
  const permissions=wordReadOnlyPermission(word);
  if (!permissions) throw new Error('此 Word 文档已启用只读保护。');
  if (command.kind === 'word.applyComparisonEdits') {
    if (!isList(command.edits) || !command.edits.length || command.edits.length>10000 ||
      !command.edits.every(edit=>isObject(edit) && permissions.comparison(edit))) throw new Error('比较结果超出了允许编辑的区间');
    return;
  }
  if (command.kind === 'word.replaceFoundRanges') {
    if (!isList(command.ranges) || !command.ranges.length || command.ranges.length>20000 ||
      !command.ranges.every((r:unknown)=>r && typeof r==='object' && 'paragraphId' in r && 'startOffset' in r && 'endOffset' in r
        && permissions.allows(r.paragraphId,r.startOffset,r.endOffset)))
      throw new Error('替换结果超出了允许编辑的区间');
    return;
  }
  if (command.kind !== 'word.editTextSelection' && command.kind !== 'word.setRunFormat') {
    throw new Error('此 Word 文档已启用只读保护。请先停止保护，或在允许编辑的文本区间中修改。');
  }
  if (command.kind === 'word.setRunFormat' && protection.formatting) throw new Error('此 Word 文档已限制格式修改');
  if ((command.endParagraphId!==undefined && command.endParagraphId!==command.paragraphId)
    || !permissions.allows(command.paragraphId,command.startOffset,command.endOffset)) {
    throw new Error('选区超出了允许编辑的区间');
  }
}

type Write={paragraphId:string;ordinal:number};
export function assertWordFieldPermissions(word:Word,part:string,writes:Write[],selected?:string[]) {
  if (!writes.length && !selected?.length) return;
  const permission=wordReadOnlyPermission(word);
  if (!permission) return;
  // The evaluator may include dependencies beyond the explicitly selected
  // fields. Check the complete batch against this AST before compiling.
  const bodyFields=new Map((word.fields??[]).filter(f=>f.sourcePartPath===part)
    .map(f=>[f.paragraphId+'/'+f.ordinal,f]));
  const requested = new Set(selected);
  const checked = new Set(writes.map(w=>w.paragraphId+'/'+w.ordinal));
  for (const [key,field] of bodyFields) if(requested.has(field.id)) checked.add(key);
  const targets=new Set([...checked].map(key=>bodyFields.get(key)?.paragraphId));
  const spans=new Map<string,{from:number;to:number;text:string}>();
  function visit(blocks:readonly Block[]) {
    for (const block of blocks) {
      if(block.id && targets.has(block.id)){
        let at=0;
        for(const run of block.runs??[]){
          const text=run.text??'';
          if (run.fieldId){
            const previous=spans.get(run.fieldId);
            spans.set(run.fieldId,{from:previous?.from??at,to:at+text.length,text:(previous?.text??'')+text});
          }
          at+=text.length;
        }
      }
      for (const row of block.rows??[]) for(const cell of row.cells??[]) visit(cell.blocks??[]);
    }
  }
  visit(word.blocks);
  for (const key of checked) {
    const field=bodyFields.get(key);
    const span=field && spans.get(field.id);
    if (!field || field.hiddenByParent || field.nestedFieldIds?.length || !span || !span.text ||
        span.text!==field.result || span.to-span.from!==span.text.length ||
        !permission.allows(field.paragraphId,span.from,span.to))
      throw new Error('域结果超出了允许编辑的区间');
  }
}
