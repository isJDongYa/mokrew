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
import { readPdfTarget, type PdfEdit, type PdfOperation } from './pdf-edit.js';
import { isBox } from '@mokrew/contracts/pdf-values';
import { itemAt, object as obj, records as list, numeric as number, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, cursor, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { safeFilename, downloadFile } from '@mokrew/workbench/ui/download';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { createPdfOutput } from './pdf-output.js';
import { pdfNativeTextSelection, samePdfEditorNode, type PdfSelection } from './pdf-selection.js';

type Selection = NonNullable<ReturnType<typeof pdfNativeTextSelection>>;
type ClipboardHost = {
  app: Workbench;
  host: HTMLElement;
  documentRoot: HTMLElement;
  lifetime: AbortSignal;
  readonly document?: { id: string; mode: string; revision: number; name: string } | undefined;
  readonly selection: PdfSelection;
  readonly snapshot: Fields;
  readonly page: number;
  readonly signal?: AbortSignal | undefined;
  commandControl(tab: string, command: string): HTMLElement | undefined;
  referenceAction(target: Element, separated?: boolean): MenuAction | undefined;
  read(fields: Fields, signal?: AbortSignal): Promise<{ document: { id: string; revision: number }; content: Fields }>;
  apply(edit: PdfEdit): Promise<void>;
};

function replace({ range, target, pageNumber }: Selection, text: string): PdfEdit {
  return { operation: 'replaceText', pageNumber, target: readPdfTarget(target), replacements: [{ ...range, text }] };
}

export function createPdfTextClipboard(context: ClipboardHost, output: Pick<ReturnType<typeof createPdfOutput>, 'selection'>) {
  const { app, documentRoot, host, lifetime, referenceAction } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  const source = () => pdfNativeTextSelection(context.selection);
  const canCopy = () => obj(context.snapshot.pdfAccess).copy !== false;
  const canEdit = () => context.document?.mode === 'edit' && context.snapshot.pdfLegacyPageReorderOnly !== true
    && context.snapshot.pdfCertifiedAnnotationsOnly !== true && obj(context.snapshot.pdfAccess).modify !== false;
  const textTool = () => ['general', 'content'].includes(documentRoot.dataset.pdfTool ?? 'general');

  // Clipboard access and page reads may finish after another document or
  // revision has taken over the view. Keep the selected AST target with the edit.
  function capture(selection?: Selection) {
    const { document, signal, page, selection: target } = context;
    if (!document || document.mode !== 'edit') return;
    const { id, revision, name } = document;
    const current = () => !lifetime.aborted && !signal?.aborted && context.document?.id === id
      && context.document.mode === 'edit' && context.document.revision === revision;
    const apply = async (edit: PdfEdit) => {
      if (current() && canEdit()) await context.apply(edit);
    };

    async function cut() {
      if (!selection || !current() || !canEdit() || !canCopy()) return;
      await navigator.clipboard.writeText(selection.selected);
      if (canCopy()) await apply(replace(selection, ''));
    }

    async function paste(value?: string, insert = false) {
      if (!current() || !canEdit()) return;
      const input = value ?? await navigator.clipboard.readText();
      if (!current() || !canEdit()) return;
      const plain = input.replace(/\r\n?/gu,'\n').replace(/[\x00-\x08\x0b-\x1f\x7f]/gu,'').replace(/\t/gu,'    ');
      if (!plain.trim()) return;
      if (plain.length>100_000) throw new RangeError(local(['PDF 粘贴文本最多 100000 个字符','Paste up to 100,000 PDF characters']));
      if (selection) {
        if (!plain.includes('\n')) { await apply(replace(selection, plain)); return }
        const result = await context.read({ page: selection.pageNumber }, signal);
        if (!current() || result.document.id !== id || result.document.revision !== revision) return;
        const page=list(result.content.pages)[0];
        const block=list(page?.textBlocks).find(item=>item.id===selection.blockId);
        const run=list(page?.textItems).find(item=>samePdfEditorNode(selection.target,item.editTarget));
        const start=number(run?.textBlockStart)+selection.range.start;
        const end=number(run?.textBlockStart)+selection.range.end;
        if (block?.canEditText!==true || typeof block.text!=='string' || run?.textBlockId!==block.id
          || block.text.slice(start,end)!==selection.selected) {
          throw new Error(local(['这段文字的现有样式只支持单行粘贴。','This text’s formatting supports single-line paste.']));
        }
        await apply({operation:'setTextBlockGeometry',pageNumber:selection.pageNumber,target:readPdfTarget(block.target),
          text:block.text.slice(0,start)+plain+block.text.slice(end)});
        return;
      }
      if (!insert) {
        throw new Error(local(['请先选中文字，或双击文字块定位输入。','Select text or double-click a text block to position the insertion point.']));
      }
      const bounds=list(context.snapshot.pageSizes)[page-1];
      const box=isBox(bounds?.cropBox) ? bounds.cropBox : [0,0,612,792] as const;
      const location=target.point ?? {x:itemAt(box, 0)+28,y:itemAt(box, 3)-44};
      const lines=plain.split('\n');
      const commands=lines.flatMap<PdfOperation>((line,index)=>line
        ? [{operation:'appendText',pageNumber:page,text:line,x:location.x,y:location.y-index*17,fontSize:12}] : []);
      await apply(commands.length === 1 ? itemAt(commands, 0) : { operation: 'batch', edits: commands });
    }
    return { name, signal, current, apply, cut, paste };
  }

  function commands() {
    if (!canEdit()) return {};
    return {
      ...(canCopy() && source() && { cutSelection: () => {
        const edit = capture(source());
        if (edit) app.act(edit.cut);
      } }),
      pasteText: () => {
        const edit = capture(source());
        if (edit) app.act(() => edit.paste(undefined, true));
      },
    };
  }

  function handles(event: ClipboardEvent) {
    return canEdit() && textTool() && !(event.target instanceof Element
      && event.target.closest('input,textarea,select,[contenteditable=true]'));
  }
  host.addEventListener('cut', event => {
    if (!handles(event) || !event.clipboardData || !canCopy()) return;
    const selection = source();
    if (!selection) return;
    const edit = capture(selection);
    if (!edit) return;
    event.preventDefault();
    event.clipboardData.setData('text/plain', selection.selected);
    app.act(() => edit.apply(replace(selection, '')));
  }, { signal: lifetime });
  host.addEventListener('paste', event => {
    if (!handles(event)) return;
    const plain = event.clipboardData?.getData('text/plain');
    if (!plain) return;
    const edit = capture(source());
    if (!edit) return;
    event.preventDefault();
    app.act(() => edit.paste(plain));
  }, { signal: lifetime });

  function openContext(event:MouseEvent,target:Element): boolean {
    const page=target.closest('.pdf-stage');
    if (!textTool() || !page
      || target.closest('input,textarea,[contenteditable],.pdf-page-widget,.pdf-popup-note') || documentRoot.hasAttribute('data-pdf-drawing')) return false;
    const pdfTarget = context.selection;
    const selected = source();
    const drawn=documentRoot.ownerDocument.getSelection();
    const range=drawn?.rangeCount ? drawn.getRangeAt(0) : undefined;
    if (!selected || !range || range.toString()!==selected.selected || !page.contains(range.startContainer)
      || !page.contains(range.endContainer) || !canCopy()) return false;
    const keyboard=event.clientX===0 && event.clientY===0;
    if (!keyboard && !Array.from(range.getClientRects()).some(rect=>event.clientX>=rect.left && event.clientX<=rect.right
      && event.clientY>=rect.top && event.clientY<=rect.bottom)) return false;
    const edit = capture(selected);
    if (!edit) return false;
    const { apply, current, signal } = edit;
    const editable = canEdit();
    const actions: MenuAction[] = [
      { label: local(['复制', 'Copy']), icon: 'copy', run: () => app.act(async () => {
        if (current() && canCopy()) await navigator.clipboard.writeText(selected.selected);
      }) },
      { label: local(['提取所选文字', 'Extract selected text']), icon: 'file-text', run: () => {
        if (!current() || !canCopy() || !signal) return;
        const filename = safeFilename(edit.name.replace(/\.pdf$/iu, ''), 'document') + '-selection.txt';
        output.selection(local(['只输出当前所选原文', 'Selected text only']), element('pre', '', selected.selected), filename,
          () => downloadFile(new Blob([selected.selected], { type: 'text/plain;charset=utf-8' }), filename), signal);
      } },
    ];
    if (editable) actions.push(
      { label: local(['剪切原生文字', 'Cut native text']), icon: 'scissors', run: () => app.act(edit.cut) },
      { label: local(['粘贴纯文本', 'Paste plain text']), icon: 'clipboard-paste', run: () => app.act(() => edit.paste(undefined, true)) },
      { label: local(['删除所选文字', 'Delete selected text']), icon: 'eraser', run: () => app.act(() => apply(replace(selected, ''))) },
    );
    const reference = referenceAction(target, true);
    if (reference) actions.push(reference);
    let toolbar:HTMLElement|undefined;
    if (editable && !pdfTarget.text?.ocrBlock) {
      toolbar=element('div','pdf-quick-text-format');
      toolbar.setAttribute('role','toolbar');
      toolbar.setAttribute('aria-label',local(['所选文字格式','Selected text formatting']));
      toolbar.addEventListener('mousedown',down=>down.preventDefault());
      // Reuse the ribbon action bound to the range that opened the menu.
      // The browser selection may collapse as focus moves to a menu item.
      const style=(command:string,glyph:string)=>{
        const source=context.commandControl('edit',command);
        if (!(source instanceof HTMLButtonElement) || !source.dataset.officeCommand) return;
        const control=button(source.dataset.officeCommand,()=>{
          app.popups.closeAll();
          if (current()) source.click();
        },glyph);
        const pressed=source.getAttribute('aria-pressed');
        if (pressed!==null) control.setAttribute('aria-pressed',pressed);
        control.disabled=source.disabled;
        control.title=source.title;
        toolbar?.append(control);
      };
      style('Toggle bold','bold');
      style('Toggle italic','italic');
      style('Decrease size 1 pt','minus');
      const size=number(pdfTarget.text?.fontSize);
      if(size>0)toolbar.append(element('span','muted',Number(size.toFixed(1))+' pt'));
      style('Increase size 1 pt','plus');
    }
    event.preventDefault();
    app.popups.menu(keyboard?range.getBoundingClientRect():cursor(event),actions,{...(toolbar !== undefined && { toolbar })});
    return true;
  }

  return { openContext, commands };
}
