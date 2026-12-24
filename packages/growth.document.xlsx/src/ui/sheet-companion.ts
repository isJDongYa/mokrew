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
import { optionalField } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { mountSheetView } from './sheet-view.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Mode = 'new' | 'compare';
type Source = Pick<Parameters<typeof mountSheetView>[3], 'sheets' | 'definedNames' | 'referenceMode' | 'customViews'
  | 'read' | 'picture' | 'pictureUrl' | 'signal' | 'revision'>;
type Choices = Source & { current: () => number; comparisonChanged: () => void; focusPrimary():void };

export function createSheetCompanion(app: Workbench, center: HTMLElement, key: string, options: Choices) {
  let viewport: HTMLElement | undefined;
  let controller: AbortController | undefined;
  let view: ReturnType<typeof mountSheetView> | undefined;
  let comparingIndex: number | undefined;
  let linked=false;
  function peers(){
    const left=[...center.querySelectorAll<HTMLElement>('.worksheet-grid:not([hidden]) .worksheet-scroll')]
      .find(el=>!el.closest('.worksheet-companion'));
    const right=viewport?.querySelector<HTMLElement>('.worksheet-grid:not([hidden]) .worksheet-scroll');
    return {left,right};
  }
  function reset(){
    const {left,right}=peers();
    if(left&&right)right.scrollTo(left.scrollLeft,left.scrollTop);
  }
  const sheetId = (index:number) => {
    const sheet = options.sheets[index];
    return sheet && (!sheet.kind || sheet.kind === 'worksheet') ? sheet.id : undefined;
  };
  function close(): void {
    controller?.abort();
    controller = undefined;
    linked=false;
    viewport?.remove();
    viewport = undefined;
    view = undefined;
    comparingIndex = undefined;
    delete center.dataset.sheetCompanion;
    options.comparisonChanged();
  }
  function open(kind: Mode, restore = false): void {
    if (options.signal.aborted) return;
    close();
    const current = options.current();
    const indexes = options.sheets.flatMap((sheet,index) => sheet.state === 'hidden' || sheet.state === 'veryHidden' ? [] : [index]);
    const other = indexes.find(index => index !== current && sheetId(index));
    if (kind === 'compare' && other === undefined) return;
    const initial = kind === 'compare' ? other??current : current;
    const saved = localStorage.getItem(key + ':index');
    const index = restore && saved && indexes.includes(Number(saved)) ? Number(saved) : initial;
    localStorage.setItem(key,kind);
    const abort = new AbortController();
    controller = abort;
    const mirrored=new WeakMap<HTMLElement,[number,number]>();
    center.addEventListener('scroll',event=>{
      if(!linked||!(event.target instanceof HTMLElement)||!event.target.matches('.worksheet-scroll'))return;
      const source=event.target;
      const {left,right}=peers();
      const dest=source===left?right:source===right?left:undefined;
      if(!dest)return;
      const previous=mirrored.get(source);
      mirrored.delete(source);
      if(previous&&previous[0]===source.scrollLeft&&previous[1]===source.scrollTop)return;
      dest.scrollTo(source.scrollLeft,source.scrollTop);
      mirrored.set(dest,[dest.scrollLeft,dest.scrollTop]);
    },{capture:true,signal:abort.signal});
    const caption = officeLabel(app, kind === 'compare' ? ['对照工作表','Comparison sheet'] : ['第二视图','Second view']);
    const panel = element('section','worksheet-companion');
    panel.setAttribute('aria-label',caption);
    const header = element('div','panel-toolbar worksheet-companion-header');
    const name = element('span','worksheet-companion-name',caption);
    const tools = element('div','office-page-tools worksheet-companion-tools');
    header.append(name,tools,button(app.tr('close'),() => {
      localStorage.removeItem(key);
      close();
      options.focusPrimary();
    },'x','worksheet-companion-close'));
    const content = element('div','worksheet-companion-content');
    const statusTools = element('div','worksheet-companion-status sheet-status-tools');
    panel.append(header,content,statusTools);
    viewport = panel;
    center.dataset.sheetCompanion = kind;
    center.append(panel);
    comparingIndex = kind === 'compare' ? index : undefined;
    view = mountSheetView(app,content,tools,{
      sheets:options.sheets, definedNames:options.definedNames, customViews:options.customViews, ...optionalField('referenceMode', options.referenceMode),
      signal:abort.signal, revision:options.revision, initial:index, statusTools, editable:false, storage:key + ':view',
      select: selected => {
        localStorage.setItem(key + ':index',String(selected));
        if (kind !== 'compare') return;
        comparingIndex = selected;
        options.comparisonChanged();
      },
      ...(kind === 'compare' ? { compareTo: (own:string) => {
        const peer = sheetId(options.current());
        return peer !== own ? peer : undefined;
      } } : {}),
      read:options.read, picture:options.picture, pictureUrl:options.pictureUrl,
      async commit() { return 'cancelled' }, async commitValue() {}, selected() {}, drawing() {},
    });
    options.comparisonChanged();
  }
  const restored = localStorage.getItem(key);
  if (restored === 'new' || restored === 'compare') open(restored,true);
  options.signal.addEventListener('abort',close,{once:true});
  return {
    open,
    linked:()=>linked,
    canLink:()=>!!viewport,
    toggle(){linked=!linked;if(linked)reset()},
    reset,
    primaryChanged() { view?.refreshComparison() },
    restoreViewport() { view?.restoreViewport() },
    compareTo(own:string) {
      const peer = comparingIndex === undefined ? undefined : sheetId(comparingIndex);
      return peer !== own ? peer : undefined;
    },
  };
}
