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
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

// Display colors only. Workbook fills, styles and saved conditional formats stay intact.
export const defaultHighlight = '#fcf2e0';
const swatches = [
  '#eaeaea','#ffe1e0','#ffffe5','#d7ffd7','#e6e9ff','#fff2e4','#e3fcff','#fff3ff',
  '#dddddd','#ffbcbe','#fffec0','#bdffbd','#d7d8ff','#ffe5cd','#ccf8ff','#ffd7ff',
  '#c0c0c0','#fe9a9f','#fffe81','#8bff8b','#b0bbff','#ffd4aa','#8ee9ff','#ffbcff',
  '#b2b2b2','#ff6969','#fffd1e','#7fe07f','#8798ff','#ffbc74','#66e1ff','#fc9aff',
  '#888888','#ff100f','#ebea02','#00de00','#4847ff','#fe6809','#0cd4fe','#fd19ff',
];

export function sheetHighlight(app:Workbench, color:()=>string, toggle:()=>void, apply:(hex:string)=>void) {
  const label=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const group=element('div','worksheet-highlight');
  const main=button(label('高亮行列','Highlight row and column'),toggle,'crosshair','worksheet-view-mode');
  const arrow=button(label('高亮颜色','Highlight color'),open,'chevron-down','worksheet-highlight-arrow');
  arrow.setAttribute('aria-haspopup','dialog');
  const picker=input(label('其他颜色','More colors'),'','color');
  picker.hidden=true;
  picker.onchange=()=>apply(picker.value);
  group.append(main,arrow,picker);
  function open(){
    const panel=element('div','menu worksheet-highlight-menu');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',arrow.getAttribute('aria-label')??'');
    const palette=element('div','worksheet-highlight-colors');
    function swatch(hex:string, title?:string) {
      const item=button(title??hex,()=>{
        app.popups.close(true);
        apply(hex);
      },undefined,title?'worksheet-highlight-default':'worksheet-highlight-swatch');
      item.style.setProperty('--swatch',hex);
      item.setAttribute('aria-pressed',String(hex===color()));
      if(!title)item.textContent='';
      return item;
    }
    palette.append(...swatches.map(hex=>swatch(hex)));
    palette.onkeydown=event=>{
      const steps:Record<string,number>={ArrowLeft:-1,ArrowRight:1,ArrowUp:-8,ArrowDown:8};
      const step=steps[event.key];
      if(!step)return;
      event.preventDefault();
      event.stopPropagation();
      const index=Array.from(palette.children).findIndex(item=>item===event.target);
      const target=palette.children[index+step];
      if(target instanceof HTMLElement)target.focus();
    };
    const other=button(label('其他颜色(M)…','More colors…'),()=>{
      app.popups.close(true);
      picker.value=color();
      picker.click();
    });
    panel.append(swatch(defaultHighlight,label('默认','Default')),palette,other);
    app.popups.open(arrow,panel);
  }
  return {group,main,arrow};
}
