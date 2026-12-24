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
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type PdfPagePlacement = { widgetId?:string; page:number; box:[number,number,number,number]; anchor:HTMLElement; signal:AbortSignal };
export type PdfPointPlacementPreview = { width:number; height:number; element:HTMLElement; resizable?:boolean };

export function openPdfPlacementForm(app:Workbench, placement:PdfPagePlacement, fields:Parameters<Workbench['form']>[1],
  apply:Parameters<Workbench['form']>[2]): void {
  const { anchor,signal }=placement;
  app.form(anchor,fields,apply);
  const panel=document.querySelector('.form-popover');
  if (!panel) { anchor.remove(); return }
  const observer=new MutationObserver(()=>{ if (!panel.isConnected) clean() });
  function clean(): void {
    observer.disconnect();
    signal.removeEventListener('abort',clean);
    anchor.remove();
  }
  observer.observe(document.body,{childList:true,subtree:true});
  signal.addEventListener('abort',clean,{once:true});
}
