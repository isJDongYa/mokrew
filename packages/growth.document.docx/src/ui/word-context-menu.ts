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
import { choice, either, finite, flag, list as many, optional, shape, strings, text as isText } from '@mokrew/contracts/response-checks';
import type { WordTools } from './word-tools.js';
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { wordBackgroundChoice } from './word-background.js';
import type { Fields } from '@mokrew/contracts/field-values';
import { optionalField, isList, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import { readOfficeClipboard, type OfficeClipboardData, type OfficePasteMode } from '@mokrew/document/ui/office-clipboard';
import { cursor, element, icon, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { WordWorkbench, WordSelection } from './word-workbench.js';
import type { WordFormatRange } from './word-format-controls.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordPasteTarget } from './word-paste-plan.js';
import type { createWordProofing } from './word-editor-proofing.js';
import type { WordMenuEntry } from './word-native-menu.js';
import { chartTableActions } from './word-chart-table.js';
import { wordAlignmentItems, wordGroupItems } from './word-grouping.js';
import { wordPictureCaptionDialog } from './word-reference-tools.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { copyWordPicture, clipboardPictureData, wordPasteFormats } from './word-clipboard.js';
import { wordFormattingTarget, wordRangeAllowed, wordRunFormatting, wordTextFormatMenu } from './word-format-controls.js';
import { wordFontSettings, wordParagraphSettings } from './word-format-settings.js';
import { openWordLink, linkWordPicture } from './word-link-dialog.js';
import { pictureExtraction, replaceWordPicture, wordPictureLayers, wordPictureTurns, wordPictureWrapActions } from './word-picture.js';
import { wordProofingRange } from './word-proofing.js';
import { tableProperties } from './word-table-settings.js';
import { openWordCellBorders } from './word-table-style-paint.js';
import { wordTableContextActions, wordTableContextMenu } from './word-table-tools.js';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';
import { defaultWordPaste } from './word-paste-options.js';

const isRecognition = shape({
  interpretationId:isText, groupId:optional(isText), type:isText, id:optional(isText), shapeName:optional(isText),
  alternatives:strings, properties:many(shape({type:optional(isText),bytes:finite})),
});
const isDrawingExtension = either(
  shape({kind:choice('isCanvas','shadowObscured'),value:flag}),
  shape({kind:choice('contentPart'),relationshipId:isText,bwMode:optional(isText),name:optional(isText)}),
  shape({kind:choice('lineSketchStyleProps','classification','hlinkClr'),memberId:isText,uri:isText,
    value:optional(isText),relationshipId:optional(isText),preset:optional(isText),seed:optional(isText),sd:optional(isText)}),
  shape({kind:choice('animPr'),uri:isText,name:isText,length:isText,offset:isText,count:either(finite,isText),auto:flag,extensions:finite}),
);

export type WordQuickSelection = {
  range: WordHistorySelection;
  parts: WordFormatRange[];
  plain: string;
  html: string;
  anchor: () => DOMRect | undefined;
};

export type WordClipboardTarget = WordPasteTarget & { range?: WordHistorySelection; plain?: string };

interface TextActions {
  clipboardTarget(range: WordHistorySelection): WordClipboardTarget | undefined;
  localPaste(range: WordHistorySelection): boolean;
  restore(range: WordHistorySelection): void;
  copy(plain: string, html: string, range: WordHistorySelection): Promise<void>;
  cut(at: WordClipboardTarget, selection: WordQuickSelection, before?: WordHistorySelection): Promise<void>;
  prepare(selection: WordQuickSelection): Promise<boolean>;
  paste(mode: OfficePasteMode, data: OfficeClipboardData | undefined, at: WordClipboardTarget, before?: WordHistorySelection): Promise<void>;
  special(selection: WordQuickSelection, point: DOMRect): Promise<void>;
  painter(selection: WordQuickSelection, persistent?: boolean): (() => void) | undefined;
  persistent(): boolean;
  reading: ReturnType<typeof import('./word-reading.js').wordReading>;
  restoreFile(): () => void;
  followLink(link: HTMLAnchorElement): void;
  paragraph(node: Element): HTMLElement | undefined;
  proofing: Pick<ReturnType<typeof createWordProofing>, 'active' | 'replace' | 'spellingMenu'>;
}

interface PictureActions {
  drawings: ReadonlyMap<string, Fields>;
  resource(id: string): Promise<{ mime: string; base64: string }>;
  crop(id: string): void;
  properties(): void;
  select(path: HTMLElement): void;
  next?: () => void;
}

interface Context {
  view: WordWorkbench;
  root: HTMLElement;
  word: Fields;
  current: WordSelection;
  selection?: WordQuickSelection;
  controlParagraphs: ReadonlyMap<string, Fields>;
  revision(): number | undefined;
  editable(): boolean;
  apply(command: WordCommand<'word.setHyperlinkTarget' | 'word.deleteDrawing' | 'word.replaceImage'>, retained?: WordHistorySelection): Promise<void>;
  updateContents(command: WordCommand<'word.updateHeadingContents'>): Promise<void>;
  selectionTools(selection: WordQuickSelection): WordTools;
  nodes: ReadonlyMap<string, Fields>;
  graphics: ReadonlyMap<string, Fields>;
  menuCommands(): WordMenuEntry[];
  text: TextActions;
  picture: PictureActions;
}

export function wordSelectionDialogs(selection: WordQuickSelection, selectedTools: WordTools,
  wordView: WordWorkbench, word: Fields, wordNodes: ReadonlyMap<string, Fields>, documentRoot: HTMLElement, includeCaret=false): MenuAction[] {
  if (obj(obj(word.settings).documentProtection).enforcement === true || !selection.plain && !includeCaret) return [];
  const local = (caption: Caption) => selectedTools.label(caption);
  const {start,end}=selection.range;
  const paragraph=wordNodes.get(start.paragraphId);
  if (!paragraph) return [];
  const {aligned}=wordFormattingTarget(list(word.blocks),paragraph,selection.range,start.offset,end.offset);
  const formatting=wordRunFormatting(selection.parts);
  const target={...wordView,tools:selectedTools};
  const mac=navigator.platform.startsWith('Mac');
  const dialogs:MenuAction[]=[];
  if (formatting.canFormat) dialogs.push({label:local(['字体','Font']),icon:'type',shortcut:mac?'⌘D':'Ctrl+D',
    run:()=>wordFontSettings(target,formatting,selection.plain,word).launcher.click()});
  if (aligned.length && aligned.length>=selection.parts.length) dialogs.push({label:local(['段落','Paragraph']),icon:'pilcrow',
    shortcut:mac?'⌥⌘M':'Ctrl+Alt+M',run:()=>wordParagraphSettings(target,aligned).click()});
  if (formatting.canFormat && start.paragraphId===end.paragraphId && word.trackChanges!==true)
    dialogs.push({label:local(['超链接','Hyperlink']),icon:'link',shortcut:mac?'⌘K':'Ctrl+K',run:()=>
      openWordLink(selectedTools,documentRoot,word,{paragraph,start:start.offset,end:end.offset},wordView.holdWordColorTarget?.(),wordView.wordLinkLocation?.())});
  return dialogs;
}

// The workbench resolves the hit and the native selection first. Menu callbacks
// keep the captured range, but check current revision and editability at use.
export function wordContextMenu(event: MouseEvent, target: Element, ctx: Context): MenuAction[] {
  const { word, selection, root: documentRoot, current: wordTarget, view: wordView } = ctx;
  const { tools } = wordView;
  const { app } = tools;
  const local = (caption: Caption) => tools.label(caption);
  const range = selection?.range;
  const picture = target.closest<HTMLElement>('[data-word-picture]');
  const protection = obj(obj(word.settings).documentProtection);
  const canChange = protection.enforcement !== true;
  const activeParts = selection?.parts ?? [];
  const paragraph = activeParts.length === 1 ? activeParts[0]?.paragraph : undefined;
  const canEditText = canChange || protection.edit==='readOnly' && wordRangeAllowed(word,activeParts)
    || protection.edit==='trackedChanges' && !protection.formatting;
  const clipboard = range && canEditText ? ctx.text.clipboardTarget(range) : undefined;
  const actions: MenuAction[] = [];
  const member=target.closest<HTMLElement>('[data-word-group-member]');
  const selected=member?.hasAttribute('data-word-group-selected') && wordView.wordObjects?.arrangement();
  if (canChange && !word.trackChanges && selected && (selected.ungroup || selected.group)) {
    return [...wordGroupItems(wordView),
      {label:local(['对齐','Align']),children:wordAlignmentItems(wordView),run:()=>{}}];
  }
  addTextActions();
  addClipboardActions();
  addFormatActions();
  addObjectActions();
  addTableActions();
  return actions;

  function addTextActions(): void {
    const objectFrame=target.closest<HTMLElement>('[data-word-graphic],[data-word-picture]');
    const drawing=objectFrame && (ctx.graphics.get(objectFrame.dataset.wordGraphic??'') ?? ctx.picture.drawings.get(objectFrame.dataset.wordPicture??''));
    if(drawing && !drawing.contentLocked && canChange && !word.trackChanges && !obj(drawing.anchor).locked){
      if (drawing.drawingKind==='chart' && objectFrame) actions.push(...chartTableActions(tools,drawing,objectFrame));
      if(drawing.drawingKind==='ink') for(const removeRecognition of list(obj(drawing.ink).recognitions)){
        if(!isRecognition(removeRecognition)) continue;
        const name=text(removeRecognition.shapeName)||text(removeRecognition.interpretationId);
        actions.push(tools.item(['移除墨迹识别结果 '+name,'Remove ink recognition '+name],
          {kind:'word.updateInk',drawingId:text(drawing.drawingId),removeRecognition},'eraser'));
      }
      for(const removeDrawingExtension of list(drawing.drawingExtensions)){
        if(!isDrawingExtension(removeDrawingExtension)) continue;
        const name=text('name' in removeDrawingExtension && removeDrawingExtension.name)||text('relationshipId' in removeDrawingExtension && removeDrawingExtension.relationshipId);
        const member=text('memberId' in removeDrawingExtension && removeDrawingExtension.memberId);
        const title:Caption=removeDrawingExtension.kind==='animPr'?['移除动画属性 '+name,'Remove animation properties '+name]
          : removeDrawingExtension.kind==='classification'?['移除分类标记 '+member,'Remove classification '+member]
          : removeDrawingExtension.kind==='lineSketchStyleProps'?['移除手绘设置 '+member,'Remove sketch settings '+member]
          : removeDrawingExtension.kind==='hlinkClr'?['移除链接配色 '+member,'Remove link color '+member]
          : removeDrawingExtension.kind==='contentPart'
          ? ['移除内容引用 '+name,'Remove content reference '+name]
          : removeDrawingExtension.kind==='isCanvas'?['移除画布标记','Remove canvas flag']:['移除阴影遮挡设置','Remove shadow obscuration'];
        actions.push(tools.item(title,{kind:'word.setImageProperties',drawingId:text(drawing.drawingId),removeDrawingExtension},'eraser'));
      }
    }
    const contentsParagraph=target.closest<HTMLElement>('[data-paragraph]')?.dataset.paragraph;
    const contents=list(word.contentsTables);
    const index=contents.findIndex(item=>contentsParagraph && isList(item.paragraphIds) && item.paragraphIds.includes(contentsParagraph));
    const table=contents[index];
    if (table) {
      const revision=ctx.revision();
      const label=local(['目录 ','Contents '])+(index+1);
      actions.push({label:local(['更新目录','Update contents']),icon:'refresh-cw',
        disabled:!canChange || word.trackChanges===true || table.locked===true,
        disabledReason:local(['受保护、修订或锁定的目录不能更新','Protected, tracked or locked contents cannot be updated']),
        run:()=>app.form(cursor(event),[{id:'scope',label:label+' · '+local(['更新范围','Update scope']),value:'pages',options:[
          {value:'pages',label:local(['只更新页码','Page numbers only'])},
          {value:'all',label:local(['更新整个目录','Entire table'])},
        ]}],async values=>{
          if (ctx.revision()!==revision || !ctx.editable()) throw new Error(local(['文档已更改，请重新选择目录','The document changed. Select the table again.']));
          await ctx.updateContents({kind:'word.updateHeadingContents',tableId:text(table.id),...optionalField('scope',values.scope)});
        })});
    }
    const correction = clipboard && paragraph && wordProofingRange(text(paragraph.text), clipboard.startOffset, clipboard.endOffset);
    if (correction && clipboard) {
      const candidate = { ...correction, paragraphId: clipboard.paragraphId };
      actions.push(...ctx.text.proofing.spellingMenu(candidate,paragraph));
    }
    const grammar = clipboard && ctx.text.proofing.active?.grammar?.(clipboard.paragraphId, clipboard.startOffset);
    if (grammar) actions.push({ label: local(['语法建议', 'Grammar suggestions']), icon: 'message-square-text',
      children: [...(grammar.description ? [{ label: grammar.description, disabled: true, run: () => {} }] : []),
        ...grammar.suggestions.map(replacement => ({ label: replacement || local(['删除重复文字', 'Remove repeated text']),
          run: () => app.act(() => ctx.text.proofing.replace(grammar.candidate, replacement)) }))], run: () => {} });
    const link = target.closest<HTMLAnchorElement>('a.office-word-link');
    if (link) {
      const at = cursor(event);
      const modifier = navigator.platform.startsWith('Mac') ? '⌘' : 'Ctrl';
      if (link.hasAttribute('href')) actions.push({ label: local(['打开链接', 'Open link']), icon: 'external-link', shortcut: modifier + '+' + local(['单击', 'Click']),
        run: () => ctx.text.followLink(link) });
      const owner = ctx.text.paragraph(link);
      const paragraphId = owner?.dataset.paragraph;
      const expectedHref = link.dataset.wordDirectLink;
      if (canChange && word.trackChanges !== true && owner && paragraphId && expectedHref && link.parentNode) {
        const offset = wordSourceOffset(owner, { node: link.parentNode,
          offset: Array.from(link.parentNode.childNodes).findIndex(child => child === link) });
        const revision = ctx.revision();
        const edit = async (href: string | null) => {
          if (ctx.revision() !== revision || !ctx.editable()) throw new Error(local(['链接位置已更改，请重新选择。', 'The link changed. Select it again.']));
          const retained = wordParagraphSelection(paragraphId, offset, offset + (link.textContent?.length ?? 0));
          await ctx.apply({ kind: 'word.setHyperlinkTarget', paragraphId, offset, expectedHref, href }, retained);
        };
        actions.push({ label: local(['编辑链接', 'Edit link']), icon: 'link-2', run: () => app.form(at, [
          { id: 'href', label: local(['链接地址', 'Link address']), value: expectedHref },
        ], values => edit(values.href ?? '')) },
        { label: local(['移除链接', 'Remove link']), icon: 'unlink', run: () => app.act(() => edit(null)) });
      }
    }
  }

  function addClipboardActions(): void {
    const shortcut = navigator.platform.startsWith('Mac') ? '⌘' : 'Ctrl+';
    const clipboardRestriction = canChange ? local(['请选择同一正文或单元格中的连续可编辑文字', 'Select contiguous editable text in one story or cell'])
      : local(['文档保护限制此操作', 'Document protection restricts this command']);
    const quickClipboard = (kind:string) => {
      const marker=element('span');
      marker.hidden=true;
      if (selection?.plain && clipboard) {
        marker.dataset.wordQuickClipboard=kind;
        queueMicrotask(()=>{
          const entry=marker.closest('button');
          if (entry && !entry.title) entry.title=entry.getAttribute('aria-label') ?? '';
        });
      }
      return marker;
    };
    if (selection?.plain) actions.push({ label: app.tr('copy'), icon: 'copy', shortcut: shortcut + 'C',sample:()=>quickClipboard('copy'),
        run: () => app.act(() => {
          // The menu button has been removed. Restore the original editing surface
          // before the clipboard write so a later focus change is never overwritten.
          const inline = target.closest<HTMLElement>('.document-inline-input');
          if (inline) inline.focus({ preventScroll: true });
          else if (range && documentRoot.isConnected) {
            documentRoot.focus({ preventScroll: true });
            ctx.text.restore(range);
          }
          return ctx.text.copy(selection.plain, selection.html,selection.range);
        }) },
      { label: local(['剪切', 'Cut']), icon: 'scissors', shortcut: shortcut + 'X',sample:()=>quickClipboard('cut'),
      disabled: !clipboard, disabledReason: clipboardRestriction,
      run: () => app.act(async () => { if (clipboard && await ctx.text.prepare(selection)) await ctx.text.cut(clipboard, selection, range) }) });
    const formats = clipboard && range && wordPasteFormats(!ctx.text.localPaste(range));
    const pasteState = (kind:'plain'|'rich'|'any',compact=false) => () => {
      const marker=compact?quickClipboard(kind):element('span');
      marker.hidden=true;
      void formats?.then(types=>{
        const item=marker.closest('button');
        if (!item?.isConnected || !types) return;
        item.disabled=!types[kind];
        if (kind==='rich') {
          item.title=local(types.rich?['保留源格式粘贴','Keep source formatting']:['带格式粘贴','Paste formatted text']);
          item.setAttribute('aria-label',item.title);
          const caption=[...item.childNodes].find(node=>node.nodeType===Node.TEXT_NODE);
          if (caption) caption.textContent=item.title;
        } else if (item.disabled) {
          item.title=local(['剪贴板中没有此处可用的内容。','No compatible clipboard data is available.']);
          item.setAttribute('aria-description',item.title);
          // Announce the common reason once, in the full-width Paste Special row.
          if (kind==='any' && !compact) {
            const caption=[...item.childNodes].find(node=>node.nodeType===Node.TEXT_NODE);
            if (caption) {
              const detail=element('span','menu-disabled-label');
              detail.setAttribute('aria-hidden','true');
              caption.replaceWith(detail);
              detail.append(caption,element('small','',item.title));
            }
          }
        }
      });
      return marker;
    };
    if (selection) actions.push({ label: local(['粘贴', 'Paste']), icon: 'clipboard-paste', shortcut: shortcut + 'V',
      disabled: !clipboard, disabledReason: clipboardRestriction,
      sample:pasteState('any',true),
      run: () => app.act(async () => { if (clipboard && await ctx.text.prepare(selection)) await ctx.text.paste(defaultWordPaste(app), undefined, clipboard, range) }) });
    if (selection && range && clipboard) {
      const point = new DOMRect(event.clientX,event.clientY,0,0);
      const mac = navigator.platform.startsWith('Mac');
      if (!ctx.controlParagraphs.has(clipboard.paragraphId) || ctx.controlParagraphs.get(clipboard.paragraphId)?.type==='rich-text') actions.push({
        label:local(['保留源格式粘贴','Keep source formatting']),icon:'clipboard-pen',sample:pasteState('rich',true),
        run:()=>app.act(async()=>{
          if (!await ctx.text.prepare(selection)) return;
          const revision=ctx.revision();
          const data=await readOfficeClipboard('source');
          if (revision===ctx.revision() && data.html && ctx.editable())
            await ctx.text.paste('source',{plain:data.plain,html:data.html},clipboard,range);
        })});
      actions.push({label:local(['只粘贴文本','Paste text only']), icon:'type', shortcut:mac?'⌥⇧⌘V':'Ctrl+Shift+V',sample:pasteState('plain'),
        run:()=>app.act(async()=>{ if (await ctx.text.prepare(selection)) await ctx.text.paste('plain',undefined,clipboard,range) })},
        {label:local(['选择性粘贴','Paste special']),icon:'clipboard-list',shortcut:mac?'⌃⌘V':'Ctrl+Alt+V',sample:pasteState('any'),
          run:()=>app.act(()=>ctx.text.special(selection,point))});
    }
  }

  function addFormatActions(): void {
    const voice = ctx.text.reading;
    const narration = voice.current();
    if (narration) actions.push(
      narration.paused ? {label: local(['继续朗读','Resume reading']), run: narration.resume}
        : {label: local(['暂停朗读','Pause reading']), run: narration.pause},
      {label: local(['停止朗读','Stop reading']), run: voice.stop});
    if (selection?.plain && window.speechSynthesis) actions.push({
      label:local(['朗读所选文字','Read selection aloud']),run:()=>voice.start(selection.plain)});
    if (selection && range) {
      const selectedTools = ctx.selectionTools(selection);
      actions.push(...wordSelectionDialogs(selection, selectedTools, wordView, word, ctx.nodes, documentRoot));
      if (selection.plain && canChange && word.trackChanges !== true && word.documentFamily !== 'strict' && list(word.sections).length)
        actions.push(wordBackgroundChoice({tools:selectedTools,file:wordView.file},word,documentRoot,ctx.text.restoreFile()));
      const paint = selection.plain && ctx.text.painter(selection);
      const persistent = selection.plain && ctx.text.painter(selection,true);
      if (paint && persistent) {
        const label=local(['持续格式刷','Persistent format painter']);
        actions.push({label:local(['格式刷','Format painter']),icon:'paintbrush',run:paint,
          sample:()=>element('span','word-context-brush')},
          {label,icon:'paintbrush',run:persistent,sample:()=>{
            const badge=element('span','word-context-persistent');
            badge.append(icon('clock'));
            queueMicrotask(()=>{
              const entry=badge.closest('button');
              if (!entry) return;
              entry.title=label;
              entry.setAttribute('aria-pressed',String(ctx.text.persistent()));
            });
            return badge;
          }});
      }
      const formats = canEditText ? wordTextFormatMenu(selectedTools, activeParts) : [];
      if (formats.length) actions.push({ label: local(['文字格式', 'Text formatting']), icon: 'type', separated: actions.length > 0,
        children: formats, run: () => {} });
      if (canChange || protection.edit === 'comments' || protection.edit==='trackedChanges') actions.push({ label: local(['新建批注', 'New comment']), icon: 'message-square-plus',
        run: () => app.form(cursor(event), [{ id: 'text', label: local(['批注', 'Comment']), type: 'textarea' }], values =>
          selectedTools.dispatch({ kind: 'word.addComment', startParagraphId: range.start.paragraphId, startOffset: range.start.offset,
            endParagraphId: range.end.paragraphId, endOffset: range.end.offset, author: 'mokrew', text: text(values.text) })) });
    }
  }

  function addObjectActions(): void {
    if (canChange && picture?.dataset.wordPicture && !ctx.picture.drawings.get(picture.dataset.wordPicture)?.contentLocked && word.trackChanges !== true) {
      const drawingId = picture.dataset.wordPicture;
      actions.push({ label: local(['裁剪图片', 'Crop picture']), icon: 'crop', run: () => ctx.picture.crop(drawingId) });
      const current=ctx.picture.drawings.get(drawingId);
      const frame=picture;
      if(current && current.inParagraph===true){
        const source=text(current.fallbackResourceId)||text(current.resourceId);
        const revision=ctx.revision();
        const valid=()=>frame.isConnected && ctx.revision()===revision && wordTarget.picture?.drawingId===drawingId && ctx.editable();
        const copy=(cut:boolean)=>app.act(async()=>{
          const data=await ctx.picture.resource(source);
          if(!valid())return;
          await copyWordPicture(current,data,wordView.wordLinkLocation?.().workspace);
          if(cut && valid())await ctx.apply({kind:'word.deleteDrawing',drawingId});
        });
        const extraction=pictureExtraction(wordView,current);
        const layers=wordPictureLayers(wordView,current,wordTarget.floatingPeers??[],false);
        const arrange=(direction:'forward'|'backward')=>{
          const {boundary,step,options}=layers(direction);
          return {...boundary,splitLabel:tools.label(options),children:[boundary,step]};
        };
        const formats=wordPasteFormats(true);
        actions.push(
          {label:app.tr('copy'),icon:'copy',disabled:!source,run:()=>copy(false)},
          {label:local(['剪切','Cut']),icon:'scissors',disabled:!source||!!current.vectorResourceId,run:()=>copy(true)},
          {label:local(['粘贴','Paste']),icon:'clipboard-paste',sample:()=>{
            const marker=element('span');
            marker.hidden=true;
            void formats.then(types=>{
              const item=marker.closest('button');
              if(item?.isConnected&&types)item.disabled=!types.image;
            });
            return marker;
          },run:()=>app.act(async()=>{
            const image=(await readOfficeClipboard('source')).images?.[0];
            if(!image){app.alert(local(['剪贴板中没有可用图片。','No picture on the clipboard.']));return}
            const data=await clipboardPictureData(image);
            const suffix=image.type==='image/jpeg'?'jpg':image.type.slice(6);
            if(valid())await ctx.apply({kind:'word.replaceImage',drawingId,...data,fileName:'Clipboard.'+suffix});
          })},
        );
        actions.push(
          {label:local(['预览','Preview']),icon:'eye',run:()=>frame.querySelector<HTMLButtonElement>('[data-word-image-preview]')?.click()},
          {label:local(['旋转','Rotate']),icon:'rotate-cw',children:wordPictureTurns(wordView,current),run:()=>{}},
          {...tools.item(['删除','Delete'],{kind:'word.deleteDrawing',drawingId},'trash-2'),separated:true},
          {label:local(['题注…','Caption…']),icon:'captions',run:()=>{
            const id=text(current.anchorParagraphId)||frame.closest<HTMLElement>('[data-paragraph]')?.dataset.paragraph||text(wordTarget.paragraph?.id);
            if(valid() && id)wordPictureCaptionDialog(tools,frame,word,id,drawingId);
          }},
          {label:local(['超链接…','Hyperlink…']),icon:'link',shortcut:navigator.platform.startsWith('Mac')?'⌘K':'Ctrl+K',
            run:()=>{if(valid())linkWordPicture(wordView,frame,word,wordTarget,current,ctx.editable())}},
          {label:local(['另存为图片','Save as picture']),icon:'image-down',run:()=>{},children:[
            {label:local(['原始图片','Original']),run:()=>wordView.processWordPictures?.('raw',drawingId)},
            {label:'PNG',run:()=>wordView.processWordPictures?.('png',drawingId)},
            {label:'JPEG',run:()=>wordView.processWordPictures?.('jpeg',drawingId)},
          ]},
          ...(extraction.length?[{label:local(['提取图片与文字','Extract picture and text']),icon:'scan-line',
            children:extraction,run:()=>{}}]:[]),
          {label:local(['图片压缩','Compress pictures']),icon:'minimize-2',run:()=>wordView.processWordPictures?.('compress',drawingId)},
          {label:local(['更改图片','Change picture']),icon:'image-up',run:()=>{},children:[{
            label:local(['本地图片','Local picture']),icon:'image',run:()=>replaceWordPicture(wordView,frame,current),
          }]},
          ...wordGroupItems(wordView),
          arrange('forward'),arrange('backward'),
          {label:local(['文字环绕','Wrap text']),icon:'text-wrap',children:wordPictureWrapActions(wordView,current,true),run:()=>{}},
          {label:local(['设置对象格式…','Format object…']),icon:'settings',run:()=>{
            if (!frame.isConnected || wordTarget.picture?.drawingId!==drawingId) return;
            ctx.picture.properties();
          }},
        );
      }
    }
    const path = target.closest<HTMLElement>('[data-word-path-editable]');
    if (canChange && path && word.trackChanges !== true) {
      actions.push({ label: local(['编辑路径点', 'Edit path points']), icon: 'waypoints', run: () => {
        if (!path.isConnected || !ctx.editable()) return;
        ctx.picture.select(path);
        path.dataset.wordPathEdit = '';
        path.focus({ preventScroll: true });
      } });
    }
    if (ctx.picture.next) actions.push({ label: local(['选择下一个重叠对象', 'Select next overlapping object']), icon: 'layers',
      run: ctx.picture.next });
  }

  function addTableActions(): void {
    if (canChange && wordTarget.table && target.closest('[data-word-cell]')) {
      const tableActions: MenuAction[] = wordTableContextActions(tools, wordTarget);
      if (wordTarget.cell && wordTarget.row) {
        const select = (scope: 'cell' | 'row' | 'column' | 'table', caption: [string, string]) =>
          ({label:local(caption),run:()=>wordView.selectWordTablePart?.(scope)});
        tableActions.push({ label:local(['选择','Select']), icon:'mouse-pointer-2', separated: true,
          children:[select('cell',['单元格','Cell']),select('row',['行','Row']),
            select('column',['列','Column']),select('table',['表格','Table'])], run:()=>{} });
      }
      // A context click may have moved directly from another table. Reuse
      // the refreshed ribbon commands for this target and its edit permissions.
      const cell=target.closest<HTMLElement>('[data-word-cell]');
      if(cell)actions.push(...wordTableContextMenu(tools,{...wordTarget},cell,
        word.trackChanges===true,ctx.menuCommands()));
      actions.push({label:local(['全选表格','Select table']),icon:'table-2',separated:true,
        run:()=>wordView.selectWordTablePart?.('table')});
      if (wordTarget.cell && wordTarget.row) {
        const tableTarget = {...wordTarget};
        actions.push({label:local(['边框和底纹…','Borders and shading…']),icon:'square',disabled:word.trackChanges===true,
          run:()=>openWordCellBorders(tools,tableTarget,documentRoot,tableTarget.cellRange?undefined:wordView.holdWordColorTarget?.())});
        actions.push({label:local(['表格属性','Table properties']),icon:'table-properties',disabled:!canChange || word.trackChanges===true,
          run:()=>tableProperties(tools,tableTarget,documentRoot,tableTarget.cellRange ? undefined : wordView.holdWordColorTarget?.())});
      }
      if (tableActions.length) actions.push({ label: local(['表格工具', 'Table tools']), icon: 'table-2', separated: actions.length > 0,
        children: tableActions, run: () => {} });
    }
  }
}
