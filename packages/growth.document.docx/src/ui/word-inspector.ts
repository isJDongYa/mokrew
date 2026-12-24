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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { officePropertyRows } from '@mokrew/document/ui/office-properties';
import { isList, object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { WordSelection, WordWorkbench } from './word-workbench.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordParagraphIndex } from './word-paragraphs.js';
import { wordInspectorNumber } from './word-inspector-number.js';
import { wordAuxiliaryProperties } from './word-package-info.js';
import { wordTableRulerEdges } from './word-column-resize.js';
import { openWordCoreProperties } from './word-document-inspection.js';
import { wordFormattingTarget, wordRangeAllowed, wordFontControls, wordRunFormatting } from './word-format-controls.js';
import { pictureStyleTool } from './word-picture-style.js';
import { wordPictureWrapActions } from './word-picture.js';
import { wordFloatingOffset, wordFloatingPlacement } from './word/render/word-floating-layout.js';

export function mountWordPropertyFold(title: HTMLElement, inspector: HTMLElement,
  local: (caption: Caption) => string, onChange: () => void): { sync: () => boolean } {
  let collapsed = false;
  const toggle = button(local(['折叠属性窗格', 'Collapse properties pane']), () => {
    collapsed = !collapsed;
    onChange();
  }, 'chevron-down', 'word-properties-fold');
  toggle.setAttribute('aria-controls', inspector.id);
  title.insertBefore(toggle, title.lastElementChild);
  function sync(): boolean {
    const caption = local(collapsed ? ['展开属性窗格', 'Expand properties pane'] : ['折叠属性窗格', 'Collapse properties pane']);
    toggle.setAttribute('aria-label', caption);
    toggle.title = caption;
    toggle.setAttribute('aria-expanded', String(!collapsed));
    return collapsed;
  }
  return { sync };
}

type Inspector = {
  inspector: HTMLElement; documentRoot: HTMLElement; wordTarget: WordSelection; wordView: WordWorkbench;
  paragraphs: WordParagraphIndex; wordPage: number; property: (caption: Caption, value: string) => void;
  word: Fields; wordPackage: Fields; range?: WordHistorySelection; typing?: Fields; editable: boolean;
  current: () => boolean; restore: (range: WordHistorySelection) => void;
  startWordPictureCrop: (drawingId: string) => void; previewWordColor: (color?: string) => void;
  apply: (command: WordCommand<'word.setImageProperties' | 'word.resizeTableColumn' | 'word.setTableRowProperties' | 'word.setParagraphFormat' | 'document.batch'>, range?: WordHistorySelection) => Promise<void>;
  prepareProperties: () => Promise<{name: string; wordPackage: Fields; word: Fields; signal: AbortSignal} | undefined>;
};

function renderSelection(options: Inspector): void {
  if (!options.editable) return;
  const { inspector, documentRoot, wordTarget, wordView, word, range, typing,
    current, restore, startWordPictureCrop, previewWordColor, apply } = options;
  const { wordControlParagraphs, wordTextBoxParagraphs, wordPageStoryParagraphs, wordNoteParagraphs } = options.paragraphs;
  const { tools, holdWordColorTarget, previewWordFont, wordTypography } = wordView;
  const { app } = tools;
  const local = (caption: Caption) => tools.label(caption);
  const picture = wordTarget.picture;
  const table = wordTarget.table;
  const paragraphId = text(wordTarget.paragraph?.id);
  const fields = element('fieldset', 'word-inspector-fields');
  fields.append(element('legend', '', local(picture ? ['图片位置和尺寸', 'Picture position and size']
    : table ? ['选中单元格', 'Selected cell'] : ['当前文字和段落', 'Selected text and paragraph'])));
  const numericField = (label: Caption, value: number, bounds: { min: number; max: number; precision: number },
    valid: () => boolean, plan: (value: number) => WordCommand<'word.setImageProperties' | 'word.resizeTableColumn' | 'word.setTableRowProperties' | 'word.setParagraphFormat' | 'document.batch'> | undefined) => {
    const restoreSelection = () => { if (range && current()) restore(range) };
    fields.append(wordInspectorNumber(label, value, bounds, local, next => {
      if (!valid() || !current()) return;
      const command = plan(next);
      if(command)app.act(() => apply(command, range));
    }, restoreSelection));
  };
  if (picture) {
    const id = text(picture.drawingId);
    const valid = () => wordTarget.picture?.drawingId === id;
    const plan = (key: 'width'|'height') => (value: number) => {
      const ratio=number(picture.width)/number(picture.height);
      const pair = picture.lockAspect===true && ratio>0 && Number.isFinite(ratio)
        ? key==='width'?{height:value/ratio}:key==='height'?{width:value*ratio}:{} : {};
      return {kind:'word.setImageProperties' as const,drawingId:id,[key]:value,...pair};
    };
    const disabled=!!word.trackChanges||obj(obj(word.settings).documentProtection).enforcement===true;
    const shortcuts=element('div','word-picture-property-tools');
    shortcuts.append(pictureStyleTool(tools,picture,disabled),tools.action(['裁剪图片','Crop picture'],'crop',
      ()=>{if(current() && valid())startWordPictureCrop(id)},{disabled:disabled||!picture.inParagraph}));
    fields.append(shortcuts);
    const sizes = { min: 1, max: 10_000, precision: 1000 };
    numericField(['宽度', 'Width'], number(picture.width), sizes, valid, plan('width'));
    numericField(['高度', 'Height'], number(picture.height), sizes, valid, plan('height'));
    if (picture.placement === 'floating') {
      const anchor = obj(picture.anchor);
      const frame = documentRoot.querySelector<HTMLElement>('[data-word-picture="' + CSS.escape(id) + '"]');
      const placement = frame && wordFloatingPlacement(frame);
      const simple = placement?.anchor.simple ? {
        horizontalRelativeFrom: 'page', verticalRelativeFrom: 'page',
        horizontalOffset: placement.x * .75, verticalOffset: placement.y * .75,
      } : {};
      const references: Record<string,string> = {
        page: local(['页面', 'Page']), margin: local(['页边距', 'Margin']),
        column: local(['栏', 'Column']), character: local(['字符', 'Character']),
        paragraph: local(['段落', 'Paragraph']), line: local(['行', 'Line']),
        leftMargin: local(['左页边距', 'Left margin']), rightMargin: local(['右页边距', 'Right margin']),
        topMargin: local(['上页边距', 'Top margin']), bottomMargin: local(['下页边距', 'Bottom margin']),
        insideMargin: local(['内侧页边距', 'Inside margin']), outsideMargin: local(['外侧页边距', 'Outside margin']),
      };
      for (const [axis, coordinate, caption, valueCaption] of [
        ['horizontal', 'x', ['水平参照', 'Horizontal reference'], ['水平位置', 'Horizontal position']],
        ['vertical', 'y', ['垂直参照', 'Vertical reference'], ['垂直位置', 'Vertical position']],
      ] as const) {
        const reference = simple.horizontalRelativeFrom ?? text(obj(anchor[axis]).relativeFrom);
        const offset = placement
          ? wordFloatingOffset(placement, coordinate, placement[coordinate], reference) : number(obj(anchor[axis]).offset);
        const label = local(caption);
        const options = coordinate === 'x' ? ['page', 'margin', 'column', 'character', 'leftMargin', 'rightMargin']
          : ['page', 'margin', 'paragraph', 'line', 'topMargin', 'bottomMargin'];
        options.push('insideMargin', 'outsideMargin');
        if (reference && !options.includes(reference)) options.push(reference);
        const display = (value: string) => references[value] ?? value;
        const commitPosition = (position: number, relativeFrom?: string) => ({
          kind: 'word.setImageProperties' as const, drawingId: id, ...simple, [axis + 'Offset']: position,
          ...(relativeFrom ? { [axis + 'RelativeFrom']: relativeFrom } : {}),
        });
        const choice = button(label, event => {
          if (!placement || !valid() || !current()) return;
          if (!(event.currentTarget instanceof HTMLElement)) return;
          app.popups.menu(event.currentTarget, options.map(next => ({
            label: display(next), checked: next === reference,
            run: () => {
              if (next === reference || !valid() || !current()) return;
              app.act(() => apply(commitPosition(wordFloatingOffset(placement, coordinate, placement[coordinate], next), next), range));
            },
          })), { caption: label });
        }, undefined, 'office-choice');
        choice.setAttribute('aria-haspopup', 'menu');
        choice.textContent = display(reference);
        choice.dataset.wordPositionReference = reference;
        choice.disabled = !placement;
        const row = element('div', 'word-inspector-reference');
        row.append(element('span', '', label), choice);
        fields.append(row);
        numericField(valueCaption, offset, { min: -100_000, max: 100_000, precision: 1000 }, valid, commitPosition);
      }
      if (picture.compatibilityMode !== 'vml') {
        const origin = documentRoot.querySelector('[data-word-floating-origin="' + CSS.escape(id) + '"]');
        for (const [key,caption] of [
          ['allowOverlap', ['允许重叠', 'Allow overlap']],
          ['layoutInCell', ['单元格内布局', 'Layout in table cell']],
        ] as const) {
          const field = element('input');
          const label = local(caption);
          field.type = 'checkbox';
          field.setAttribute('aria-label',label);
          field.dataset.wordAnchorOption = key;
          field.checked = anchor[key] !== false;
          field.disabled = disabled || (key === 'layoutInCell' && !origin?.closest('td,th'));
          field.addEventListener('change', () => {
            const next = field.checked;
            field.checked = anchor[key] !== false;
            if (!valid() || !current() || field.disabled) return;
            app.act(() => apply({ kind: 'word.setImageProperties' as const, drawingId: id, [key]: next }));
          });
          const row = element('label','word-inspector-reference setting-checkbox');
          row.append(element('span','',label),field);
          fields.append(row);
        }
      }
      const wrap = button(local(['图片环绕方式', 'Picture wrapping']), event => {
        if (!(event.currentTarget instanceof HTMLElement)) return;
        if (current() && valid()) app.popups.menu(event.currentTarget, wordPictureWrapActions(wordView, picture, true));
      }, 'text-wrap');
      wrap.setAttribute('aria-haspopup', 'menu');
      fields.append(wrap);
    }
  } else if (range && paragraphId) {
    const cellId = text(wordTarget.cell?.id);
    if (table && cellId && obj(obj(word.settings).documentProtection).enforcement !== true
      && word.trackChanges !== true) {
      const node = documentRoot.querySelector<HTMLElement>('[data-word-cell="' + CSS.escape(cellId) + '"]');
      const rendered = node?.closest<HTMLTableElement>('table[data-word-table]');
      const column = number(wordTarget.cell?.gridColumnIndex) + Math.max(1, number(wordTarget.cell?.colSpan)) - 1;
      const edge = rendered && wordTableRulerEdges(rendered).columns.get(column);
      if (edge) {
        const displayed = Math.round(edge.size * 20) / 20;
        const min = Math.min(displayed, Math.ceil((edge.size + edge.minimum) * 20) / 20);
        const max = Math.max(displayed, Math.floor((edge.size + edge.maximum) * 20) / 20);
        numericField(['列宽', 'Column width'], displayed, { min, max, precision: 20 },
          () => wordTarget.table?.id === table.id && wordTarget.cell?.id === cellId,
          value => edge.command(value - displayed, false));
      }
    }
    const start = range.start.offset, end = range.end.offset;
    const { from, to, across, aligned, parts, paragraphCommand } =
      wordFormattingTarget(list(word.blocks),wordTarget.paragraph,range,start,end);
    // Nested stories have their own local offsets. Never apply an unresolved
    // multi-paragraph selection to only its anchor paragraph.
    if (across && (wordTarget.nestedTextRange || from == null || to == null || from < 0 || to <= from)) return;
    const permitted = wordRangeAllowed(word,parts);
    const format = wordRunFormatting(parts,!across && start === end ? typing : undefined,permitted);
    const { family, size, switches, underline, color } = wordFontControls(tools, format, false, word,
      previewWordColor, holdWordColorTarget, previewWordFont, wordTypography);
    fields.append(tools.font(family, size, ...switches, underline, color));
    if (permitted && aligned.length && !wordControlParagraphs.has(paragraphId) && !wordTextBoxParagraphs.has(paragraphId)
      && !wordPageStoryParagraphs.has(paragraphId) && !wordNoteParagraphs.has(paragraphId)) {
      const properties = obj(aligned[0]?.paragraphFormat);
      numericField(['段前间距', 'Spacing before'], number(properties.spaceBefore), { min: 0, max: 100_000, precision: 20 },
        () => wordTarget.paragraph?.id === paragraphId && (!across ||
          wordTarget.revisionRange?.start.paragraphId === range.start.paragraphId &&
          wordTarget.revisionRange.end.paragraphId === range.end.paragraphId &&
          wordTarget.revisionRange.start.offset === start && wordTarget.revisionRange.end.offset === end),
        value => paragraphCommand({ spaceBefore: value }));
    }
  }
  if (fields.children.length > 1) inspector.append(fields);
}

export const wordSignatureStatus = (signature: Fields, local: (caption: Caption) => string): string => signature.status === 'integrity-valid'
  ? local(['签名完整性通过，证书未验证', 'Signature integrity verified, certificate unverified'])
  : signature.status === 'invalid'
    ? local(['签名失效', 'Invalid signature'])
    : local(['签名状态无法验证', 'Signature status unavailable']);

function canEditProperties(wordPackage: Fields, word: Fields): boolean {
  return !list(wordPackage.signatures).length && !obj(obj(word.settings).documentProtection).enforcement;
}

export function renderWordInspector(options: Inspector): void {
  const { inspector, wordTarget, wordView, wordPage, property, word, wordPackage, editable, prepareProperties } = options;
  const { tools } = wordView;
  const { app } = tools;
  const local = (caption: Caption) => tools.label(caption);
  renderSelection(options);
  property(['当前页', 'Current page'], String(wordPage));
  property(['段落样式', 'Paragraph style'], text(wordTarget.paragraph?.styleId));
  const identities: Record<string, Caption> = {
    document: ['Word 文档', 'Word document'], template: ['Word 模板', 'Word template'],
    macroDocument: ['启用宏的 Word 文档', 'Macro-enabled Word document'],
    macroTemplate: ['启用宏的 Word 模板', 'Macro-enabled Word template'],
  };
  const identity = identities[text(wordPackage.identity)];
  if (identity) property(['源文件类型', 'Source file type'], local(identity));
  if (wordPackage.extensionMismatch) property(['实际类型应使用的扩展名', 'Expected file extension'], text(wordPackage.expectedExtension));
  const rows = officePropertyRows(obj(wordPackage.properties));
  for (const row of rows.identity) property(...row);
  if (editable && canEditProperties(wordPackage, word)) {
    inspector.append(button(local(['编辑标题和作者', 'Edit title and author']), () => app.act(async () => {
      const latest = await prepareProperties();
      if (latest && canEditProperties(latest.wordPackage, latest.word)) {
        openWordCoreProperties(app, latest.name, obj(obj(latest.wordPackage.properties).core), latest.signal,
          command => options.apply(command));
      }
    }), undefined, 'text-button'));
  }
  for (const row of rows.details) property(...row);
  property(['主文档部件', 'Main document part'], text(wordPackage.documentPart));
  const family = text(wordPackage.schemaFamily);
  if (family === 'strict' || family === 'transitional') property(['一致性类别', 'Conformance'], family === 'strict' ? 'Strict' : 'Transitional');
  for (const row of rows.custom) property(...row);
  for (const item of list(wordPackage.missingTargets).slice(0, 5)) {
    property(['缺失的内部关系', 'Missing internal relationship'], [item.part, item.id, item.target].map(text).filter(Boolean).join(' · '));
  }
  for (const item of list(wordPackage.invalidExternalUris).slice(0, 5)) {
    property(['外部关系的 URI 无效', 'Invalid external relationship URI'], [item.part, item.id, item.target].map(text).filter(Boolean).join(' · '));
  }
  wordAuxiliaryProperties(wordPackage, word, property, local);
  const editableRanges = list(word.editableRanges);
  for (const range of editableRanges) {
    const start = obj(range.start), end = obj(range.end);
    const label = range.group === 'everyone' ? local(['所有人', 'Everyone']) : text(range.editor || range.group);
    property(['允许编辑的区间', 'Editable range'], [label, text(start.paragraphId) + ':' + text(start.offset),
      text(end.paragraphId) + ':' + text(end.offset)].filter(Boolean).join(' · '));
  }
  for (const item of list(wordPackage.signatures).slice(0, 10)) {
    property(['包签名', 'Package signature'], [wordSignatureStatus(item, local), item.signingTime].map(text).filter(Boolean).join(' · '));
    for (const certificate of list(item.certificates))
      property(['证书', 'Certificate'], [certificate.part, certificate.subject, certificate.fingerprint].map(text).filter(Boolean).join(' · '));
  }
  if (isList(wordPackage.macros)) {
    for (const part of wordPackage.macros) property(['VBA 包部件', 'VBA package part'], text(part));
  }
  for (const item of list(wordPackage.contentTypeDiagnostics).slice(0, 5)) {
    property(['重复的内容类型声明', 'Duplicate content type declaration'], [item.extension, item.contentType].map(text).filter(Boolean).join(' · '));
  }
  const settings = obj(word.settings);
  property(['关联模板', 'Attached template'], text(obj(settings.template).target));
  for (const protection of [obj(settings.writeProtection), obj(settings.documentProtection)]) {
    const provider = [protection.cryptProvider, protection.cryptProviderTypeExtSource, protection.algIdExtSource]
      .map(text).filter(Boolean).join(' · ');
    property(['旧式加密提示', 'Legacy encryption hints'], provider);
  }
  for (const font of list(word.fonts).filter(font => font.charset && font.characterSet).slice(0, 5)) {
    property(['旧式字体字符集', 'Legacy font charset'], [font.name, font.charset, font.characterSet].map(text).filter(Boolean).join(' · '));
  }
  for (const revision of list(word.legacyNumberingRevisions).slice(0, 10)) {
    property(['旧式编号修订', 'Legacy numbering revision'], [revision.original, revision.author].map(text).filter(Boolean).join(' · '));
  }
  for (const item of list(settings.documentVariables).slice(0, 10)) {
    const name = text(item.name);
    if (name) property([name, name], text(item.value));
  }
}
