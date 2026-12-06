import { input } from './dom.js';
import type { Workbench } from './web.js';

type SheetTab = { control: HTMLButtonElement; id: string; name: string; index: number };
type Commands = {
  rename(id: string, name: string): Promise<void>;
  move(id: string, index: number): Promise<void>;
};

export function worksheetTabInteractions(app: Workbench, bar: HTMLElement, tabs: readonly SheetTab[], commands: Commands, signal: AbortSignal) {
  let renaming: HTMLInputElement | undefined;
  let drag: { pointer: number; start: number; sheet: SheetTab; target?: SheetTab; after?: boolean; moving?: boolean } | undefined;
  const clearMarker = () => {
    if (drag?.target) delete drag.target.control.dataset.dropSide;
  };
  function stop() {
    clearMarker();
    const completed = drag;
    drag = undefined;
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
      edit.style.width = Math.max(92,sheet.control.offsetWidth) + 'px';
      edit.maxLength = 31;
      renaming = edit;
      sheet.control.hidden = true;
      sheet.control.after(edit);
      const close = (restore: boolean) => {
        if (renaming !== edit) return;
        renaming = undefined;
        edit.remove();
        sheet.control.hidden = false;
        if (restore) sheet.control.focus({ preventScroll: true });
      };
      let saving = false;
      const submit = (restore: boolean, cancel = false) => {
        if (saving || renaming !== edit) return;
        const name = edit.value.trim();
        if (cancel || !name || name === sheet.name) { close(restore); return }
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
      edit.addEventListener('keydown', event => {
        if (event.isComposing || event.key !== 'Enter' && event.key !== 'Escape') return;
        event.preventDefault();
        event.stopPropagation();
        submit(true,event.key === 'Escape');
      });
      edit.addEventListener('blur', () => submit(false));
      edit.focus({ preventScroll: true });
      edit.select();
    });
    sheet.control.addEventListener('pointerdown', event => {
      if (event.button !== 0 || renaming || event.defaultPrevented) return;
      drag = { pointer:event.pointerId, start:event.clientX, sheet };
    });
  }
  bar.addEventListener('pointermove', event => {
    if (!drag || event.pointerId !== drag.pointer || !(event.buttons & 1)) return;
    if (!drag.moving && Math.abs(event.clientX - drag.start) < 6) return;
    if (!drag.moving) {
      bar.setPointerCapture(event.pointerId);
      bar.dataset.dragging = '';
      drag.moving = true;
    }
    clearMarker();
    const barBox = bar.getBoundingClientRect();
    const inside = event.clientY >= barBox.top - 10 && event.clientY <= barBox.bottom + 10;
    const target = inside ? tabs.find(({control}) => {
      const box = control.getBoundingClientRect();
      return event.clientX >= box.left && event.clientX <= box.right;
    }) ?? (event.clientX < tabs[0]!.control.getBoundingClientRect().left ? tabs[0] : tabs.at(-1)) : undefined;
    drag.target = target;
    if (target) {
      const box = target.control.getBoundingClientRect();
      drag.after = event.clientX > (box.left + box.right) / 2;
      target.control.dataset.dropSide = drag.after ? 'after' : 'before';
    }
    if (event.clientX > barBox.right - 22) bar.scrollLeft += 16;
    if (event.clientX < barBox.left + 22) bar.scrollLeft -= 16;
  }, { signal });
  window.addEventListener('pointerup', event => {
    if (event.pointerId !== drag?.pointer) return;
    const finished = stop();
    if (!finished?.moving || !finished.target) return;
    const from = finished.sheet.index;
    const slot = finished.target.index + (finished.after ? 1 : 0);
    const position = slot > from ? slot - 1 : slot;
    if (position !== from) app.act(() => commands.move(finished.sheet.id,position));
  }, { signal });
  bar.addEventListener('lostpointercapture', stop, { signal });
  window.addEventListener('pointercancel', event => { if (drag?.pointer === event.pointerId) stop() }, { signal });
  window.addEventListener('keydown', event => {
    if (event.key === 'Escape' && drag?.moving) stop();
  }, { signal });
}
