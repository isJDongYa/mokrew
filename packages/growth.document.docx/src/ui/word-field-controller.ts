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
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { readOpened, readPreview } from './word-action-results.js';
import { optionalField, isList, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { indexRefreshNotice } from '@mokrew/docx-shared/reference-entries';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { newWordParagraphId } from './word-paragraphs.js';
import { wordPrintSurface } from './word-pagination.js';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { wordFieldProfile } from './word-field-profile.js';
import { wordFieldPagination, settleWordPagination, type WordPaginationReport } from './word/render/word-field-pagination.js';
import type { WordControlSelection } from './word-control-design.js';
import type { WordEditingContext } from './word-editing.js';
import type { WordPaperFocus } from './word-selection-target.js';

type FieldLayout = {
  wordFocus: WordPaperFocus;
  content(): void;
  syncRibbon(): void;
  focusMissingReference(field: HTMLElement): void;
};

export type WordFieldRequest = WordCommand<'word.refreshFields' | 'word.insertHeadingContents' | 'word.updateHeadingContents' | 'word.refreshReferencedContents'> & { paperOffset?: number };

export function createWordFieldController(context: WordEditingContext, layout: FieldLayout) {
  const { app, tab, host, scope, pagination, documentRoot, wordEditable } = context;
  const { wordFocus, content, syncRibbon } = layout;
  const local = (caption: Caption) => officeLabel(app, caption);
  let codes = false;
  let indexMarks = false;
  let designMode = false;

  function selectedWordControls() {
    const selection = window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !documentRoot.contains(selection.anchorNode)
        || !documentRoot.contains(selection.focusNode)) return [];
    const range=selection.getRangeAt(0);
    const targets=[...documentRoot.querySelectorAll<HTMLElement>('.office-page:not(.word-measure) [data-word-control-id]')];
    return [...new Set(targets.filter(node=>range.intersectsNode(node)).flatMap(node=>node.dataset.wordControlId ?? []))];
  }

  function isWordPageField(field: Fields): boolean {
    return /^(?:PAGE|PAGEREF|NUMPAGES|SECTION|SECTIONPAGES)(?:\s|$)/iu.test(text(field.instruction));
  }

  function measure(value: Fields, markup: boolean) {
    const surface = wordPrintSurface(host);
    try {
      const pages = pagination.renderWordPapers(value, surface, markup, true, true);
      return wordFieldPagination(pages, list(value.sections));
    } finally { surface.remove() }
  }

  async function settle(command: WordFieldRequest): Promise<WordDocumentEditCommand> {
    await context.commitInline();
    const document = context.document;
    if (!document || !wordEditable()) throw new Error(local(['请在编辑模式更新 Word 域', 'Update Word fields in editing mode']));
    const word = context.model;
    const fieldIds = command.kind === 'word.refreshFields' && command.fieldIds ? new Set(command.fieldIds) : undefined;
    const indexes=new Set(list(word.fields).filter(field=>command.kind==='word.refreshFields' && field.endParagraphId
      && /^INDEX(?:\s|$)/iu.test(text(field.instruction)) && !field.locked && (!fieldIds || fieldIds.has(text(field.id)))).map(field=>field.id));
    const affectedFields = list(word.fields).filter(field => (isWordPageField(field) || indexes.has(field.id)) && (!fieldIds || fieldIds.has(text(field.id))));
    if (indexes.size && command.kind === 'word.refreshFields') command={...command,report:true};
    let warning:string|undefined;
    if (command.kind === 'word.refreshFields' && !affectedFields.length) return command;
    const rebuild = command.kind === 'word.insertHeadingContents' || command.kind === 'word.refreshReferencedContents'
      || command.kind === 'word.updateHeadingContents' && command.scope === 'all';
    const tableId = 'tableId' in command ? command.tableId : undefined;
    const contentsRows = new Set(list(word.contentsTables).filter(table => table.id === tableId)
      .flatMap(table => isList(table.paragraphIds) ? table.paragraphIds.map(text) : []));
    const revision = document.revision;
    const markup = context.review.mode === 'markup';
    const initial = measure(word, markup);
    let failure: WordPaginationReport | undefined;
    // Keep a single tail paragraph ID across all trial layouts and the commit.
    const { paperOffset, ...request } = command;
    const split: WordCommand<'word.splitAtSelection'> | undefined = request.kind === 'word.insertHeadingContents' && request.afterParagraphId && typeof paperOffset === 'number' && paperOffset > 0
      ? { kind: 'word.splitAtSelection', paragraphId: request.afterParagraphId, startOffset: paperOffset, endOffset: paperOffset,
          newParagraphId: newWordParagraphId(), followNextStyle: true }
      : undefined;
    const place = (contents: WordDocumentEditCommand): WordDocumentEditCommand => split ? { kind: 'document.batch', commands: [split, contents] } : contents;
    const result = await settleWordPagination(request, initial, rebuild ? contentsRows : new Set<string>(),
      rebuild ? [] : affectedFields.map(field => text(field.id)), async candidate => {
        const reply = await context.read({ view: 'word-field-layout', viewId:pagination.reports.viewId,command: place(candidate) });
        if (context.lifetime.aborted || reply.document.revision !== revision || context.document?.revision !== revision || !wordEditable()) {
          throw new Error(local(['文档已更改，请重新更新域', 'The Word document changed. Update its fields again']));
        }
        warning=text(list(reply.content.fieldDiagnostics).find(item=>indexes.has(item.id) && item.message)?.reason);
        return measure(obj(reply.content.word), markup);
      }, report => { if (report.status !== 'stable') failure=report });
    if (!result) {
      const pass = failure?.passes.at(-1);
      const rounds = failure?.passes.length;
      // Rebuilding the contents replaces its generated paragraphs. Report
      // the source field, not just the first headings displaced by the loop.
      const sourceIds = rebuild ? list(word.fields)
        .filter(field => contentsRows.has(text(field.paragraphId)) && /^TOC(?:\s|$)/iu.test(text(field.instruction)))
        .map(field => text(field.id)) : [];
      const ids = [...new Set([...sourceIds, text(tableId), ...(pass?.fields ?? []),
        ...(pass?.paragraphs ?? [])].filter(Boolean))].slice(0,3).join(', ');
      const cause = failure?.status === 'cycle'
        ? local(['分页出现周期为 ' + failure.cycleLength + ' 的循环', 'Page layout repeated every ' + failure.cycleLength + ' passes'])
        : local(['分页尚未稳定', 'Pagination did not stabilize']);
      const reason = local([cause + '，已试算 ' + rounds + ' 轮，域未保存。',
        cause + ' after ' + rounds + ' passes. Field changes were not saved.']);
      throw Object.assign(new Error(reason + (ids ? ' ' + ids : '')), { code:'docx-pagination-unstable', pagination:failure });
    }
    if (warning) app.alert(local(indexRefreshNotice(warning)));
    return place(result);
  }

  const design: WordControlSelection = {
    get active() { return designMode },
    selectedControl: () => text(context.wordTarget.picture?.controlId)
      || (wordFocus.control?.isConnected ? wordFocus.control.dataset.wordControlId : undefined),
    selectedControls: selectedWordControls,
    selectedGroup: () => wordFocus.group?.isConnected ? wordFocus.group.dataset.wordGroupId : undefined,
    toggle: () => {
      designMode = !designMode;
      // Switching label visibility must not discard the caret, its owning
      // control or the cell under edit by replacing the entire paper.
      const controls = list(context.model.contentControls);
      for (const node of documentRoot.querySelectorAll<HTMLElement>('[data-word-control-id]')) {
        const owner = controls.find(c=>c.contentControlId===node.dataset.wordControlId);
        if (designMode && owner) node.dataset.wordControlDesign=text(owner.title)||text(owner.type);
        else delete node.dataset.wordControlDesign;
      }
      syncRibbon();
    },
  };

  function profile() {
    const file = context.document;
    if (!file) throw new Error(local(['文档已关闭', 'Document is closed']));
    return wordFieldProfile(app, file);
  }

  return {
    get profile() { return profile() },
    get codes() { return codes },
    get indexMarks() { return indexMarks },
    design, isWordPageField, settle,
    toggleIndex:()=>{indexMarks=!indexMarks;content()},
    locateField(id: string) {
      const field=documentRoot.querySelector<HTMLElement>('[data-word-field-id="'+CSS.escape(id)+'"]');
      if (!field) return;
      field.scrollIntoView({block:'center'});
      if (field.dataset.wordMissingReference) layout.focusMissingReference(field);
      else context.selection.selectWord(field);
    },
    toggle: () => { codes = !codes; content() },
    chooseConcordance(apply: (source: Fields) => Promise<void>) {
      const revision=context.document?.revision;
      openPathPicker(app,{
        kind:'file',title:local(['选择索引自动标记对照表','Choose index concordance']),...optionalField('workspace', scope.workspace),accept:app.tr('confirm'),
        confirm:async ([path])=>{
          if(!/\.docx$/iu.test(path))throw new Error(local(['请选择 DOCX 文档','Choose a DOCX document']));
          const source=await app.api('document.open',{...scope,path,editor:Boolean(tab.localFile)}).then(readOpened);
          if(source.id===scope.id)throw new Error(local(['请选择另一份 DOCX 文档','Choose another DOCX document']));
          const result=await app.api('document.preview',{...scope,id:source.id,reviewMode:'final'}).then(readPreview);
          if(context.lifetime.aborted||!wordEditable()||revision!==context.document?.revision)
            throw new Error(local(['文档已更改，请重新自动标记','Document changed. Restart AutoMark.']));
          await apply(obj(result.content.word));
        },
      });
    },

    async paginateReference(source: Fields) {
      const response = await context.read({ view: 'word-referenced-document', ...source });
      return measure(obj(response.content.word), false);
    },
    refresh(ids?: string[]): WordCommand<'word.refreshFields'> {
      return {
        kind: 'word.refreshFields',
        timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
        userProfile: profile().read(),
        ...(ids ? { fieldIds: ids } : {}),
        ...(pagination.pages.length ? { pagination: wordFieldPagination(pagination.pages, list(context.model.sections)) } : {}),
      };
    },
  };
}
