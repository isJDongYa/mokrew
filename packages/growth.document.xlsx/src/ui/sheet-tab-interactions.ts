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
import { itemAt } from '@mokrew/contracts/field-values';
import { worksheetNameIssue } from '@mokrew/xlsx-shared/worksheet-name';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type SheetTab = { control: HTMLButtonElement; id: string; name: string; index: number };
type Commands = {
  rename(id: string, name: string): Promise<void>;
  move(id: string, index: number): Promise<void>;
  copy(id: string, index: number): Promise<void>;
};

export function worksheetTabInteractions(app: Workbench, bar: HTMLElement, tabs: readonly SheetTab[], commands: Commands, signal: AbortSignal,allSheets:readonly Pick<SheetTab,'id'|'name'>[],status:(active:boolean)=>void) {
  let renaming: HTMLInputElement | undefined;
  let drag: { pointer:number; start:number; x:number; y:number; sheet:SheetTab; copy:boolean;
    target?:SheetTab; after?:boolean; moving?:boolean } | undefined;
  let frame = 0;
  const feedback = element('output','worksheet-tab-drop-preview');
  feedback.hidden = true;
  bar.parentElement?.append(feedback);
  const clearMarker = () => {
    if (drag?.target) delete drag.target.control.dataset.dropSide;
  };
  function stop() {
    clearMarker();
    const completed = drag;
    drag = undefined;
    cancelAnimationFrame(frame);
    frame = 0;
    feedback.hidden = true;
    delete bar.dataset.dragging;
    if (completed && bar.hasPointerCapture(completed.pointer)) bar.releasePointerCapture(completed.pointer);
    return completed;
  }
  for (const sheet of tabs) {
    sheet.control.addEventListener('dblclick', event => {
      if (event.button !== 0 || renaming) return;
      event.preventDefault();
      const edit = input(app.tr('name'),sheet.name);
      edit.classList.add('worksheet-tab-name');
      edit.style.minInlineSize = Math.max(92,sheet.control.offsetWidth) + 'px';
      edit.style.fontSize=sheet.control.style.fontSize;
      edit.style.minBlockSize=sheet.control.offsetHeight+'px';
      status(true);
      renaming = edit;
      sheet.control.hidden = true;
      sheet.control.after(edit);
      const close = (restore: boolean) => {
        if (renaming !== edit) return;
        renaming = undefined;
        edit.remove();
        if (!signal.aborted) status(false);
        sheet.control.hidden = false;
        if (restore) sheet.control.focus({ preventScroll: true });
      };
      let saving = false,warning = false;
      const submit = (restore: boolean, cancel = false) => {
        if (warning || saving || renaming !== edit) return;
        const name = edit.value.trim();
        if (cancel || name === sheet.name) { close(restore); return }
        const duplicate=allSheets.some(item=>item.id!==sheet.id&&item.name.toLocaleLowerCase('und')===name.toLocaleLowerCase('und'));
        if(duplicate || worksheetNameIssue(name) || /[\u0000-\u001f]/u.test(name)){
          if(!restore){close(false);return}
          const t=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
          const title=duplicate?t('工作表名称重复','Duplicate worksheet name'):t('工作表名称无效','Invalid worksheet name');
          const message=duplicate?t('此工作簿已有名为「'+name+'」的工作表，请使用其他名称。','A sheet named “'+name+'” already exists in this workbook.'):
            t('名称不能为空，最多 31 个字符。不能含有 : \\ / ? * [ ]，也不能以单引号开头或结尾。',
              'Enter 1 to 31 characters. Avoid : \\ / ? * [ ] and leading or trailing apostrophes.');
          edit.setCustomValidity(message);
          app.alert(message);
          const alert=element('dialog','sheet-settings sheet-tab-dialog');
          alert.setAttribute('role','alertdialog');alert.setAttribute('aria-label',title);
          const dismiss=()=>{
            alert.close();warning=false;
            if(renaming===edit&&edit.isConnected){edit.focus();edit.select()}
          };
          const ok=button(t('确定','OK'),dismiss,undefined,'primary-button');
          const actions=element('footer','sheet-settings-actions');actions.append(ok);
          alert.append(element('strong','',title),element('p','',message),actions);
          document.body.append(alert);
          warning=true;
          const abort=()=>alert.close();
          signal.addEventListener('abort',abort,{once:true});
          alert.oncancel=()=>close(true);
          alert.onclose=()=>{
            alert.remove();warning=false;
            signal.removeEventListener('abort',abort);
          };
          alert.showModal();ok.focus();
          return;
        }
        saving = true;
        edit.readOnly = true;
        app.act(async () => {
          try { await commands.rename(sheet.id,name); close(restore) }
          catch (error) {
            saving = false;
            edit.readOnly = false;
            if (restore && edit.isConnected) { edit.focus({ preventScroll: true }); edit.select() }
            else close(false);
            throw error;
          }
        });
      };
      edit.oninput=()=>edit.setCustomValidity('');
      edit.addEventListener('keydown', event => {
        if (event.isComposing || event.key !== 'Enter' && event.key !== 'Escape') return;
        event.preventDefault();
        event.stopPropagation();
        submit(true,event.key === 'Escape');
      });
      edit.addEventListener('blur', () => submit(false));
      edit.focus({ preventScroll: true });
      queueMicrotask(()=>{ if (renaming===edit && document.activeElement===edit) edit.select() });
    });
    sheet.control.addEventListener('pointerdown', event => {
      if (event.button !== 0 || renaming || event.defaultPrevented || event.shiftKey || event.metaKey || event.ctrlKey) return;
      drag = {pointer:event.pointerId,start:event.clientX,x:event.clientX,y:event.clientY,sheet,copy:event.altKey};
    });
  }
  bar.addEventListener('pointermove', event => {
    if (!drag || event.pointerId !== drag.pointer || !(event.buttons & 1)) return;
    if (!drag.moving && Math.abs(event.clientX - drag.start) < 6) return;
    if (!drag.moving) {
      bar.setPointerCapture(event.pointerId);
      drag.moving = true;
    }
    drag.x = event.clientX;
    drag.y = event.clientY;
    drag.copy = event.altKey;
    paint();
    if (!frame && scrollSpeed()) frame = requestAnimationFrame(advance);
  }, { signal });
  function paint() {
    if (!drag?.moving) return;
    const {x,y,copy} = drag;
    bar.dataset.dragging = copy ? 'copy' : 'move';
    clearMarker();
    const barBox = bar.getBoundingClientRect();
    const inside = y >= barBox.top - 10 && y <= barBox.bottom + 10;
    const at = Math.min(barBox.right-.5,Math.max(barBox.left+.5,x));
    const target = inside ? tabs.find(({control}) => {
      const box = control.getBoundingClientRect();
      return at >= box.left && at <= box.right;
    }) ?? (at < itemAt(tabs, 0).control.getBoundingClientRect().left ? tabs[0] : tabs.at(-1)) : undefined;
    if (target) drag.target = target; else delete drag.target;
    feedback.hidden = !target;
    if (target) {
      const box = target.control.getBoundingClientRect();
      drag.after = at > (box.left + box.right) / 2;
      target.control.dataset.dropSide = drag.after ? 'after' : 'before';
      feedback.textContent = app.language.startsWith('zh')
        ? (copy?'复制到':'移动到')+'「'+target.name+'」'+(drag.after?'之后':'之前')
        : (copy?'Copy ':'Move ')+(drag.after?'after ':'before ')+target.name;
    }
  }
  function scrollSpeed(): number {
    if (!drag?.target) return 0;
    const box = bar.getBoundingClientRect();
    if (drag.x>box.right-22 && bar.scrollLeft+bar.clientWidth<bar.scrollWidth-1) return 10;
    if (drag.x<box.left+22 && bar.scrollLeft>0) return -10;
    return 0;
  }
  function advance() {
    frame = 0;
    const speed = scrollSpeed();
    if (!speed) return;
    bar.scrollLeft += speed;
    paint();
    if (scrollSpeed()) frame = requestAnimationFrame(advance);
  }
  window.addEventListener('pointerup', event => {
    if (event.pointerId !== drag?.pointer) return;
    const finished = stop();
    if (!finished?.moving || !finished.target) return;
    const from = finished.sheet.index;
    const slot = finished.target.index + (finished.after ? 1 : 0);
    if (finished.copy) { app.act(() => commands.copy(finished.sheet.id,slot)); return }
    const position = slot > from ? slot - 1 : slot;
    if (position !== from) app.act(() => commands.move(finished.sheet.id,position));
  }, { signal });
  bar.addEventListener('lostpointercapture', stop, { signal });
  window.addEventListener('pointercancel', event => { if (drag?.pointer === event.pointerId) stop() }, { signal });
  window.addEventListener('keydown', event => {
    if (event.key === 'Escape' && drag?.moving) stop();
    else if (event.key==='Alt' && drag?.moving) { drag.copy=true; paint() }
  }, { signal });
  window.addEventListener('keyup',event=>{
    if (event.key==='Alt' && drag?.moving) { drag.copy=false; paint() }
  },{signal});
  signal.addEventListener('abort',stop,{once:true});
}
