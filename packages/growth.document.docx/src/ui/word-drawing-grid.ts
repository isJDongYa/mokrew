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
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { flag, openWordSettings, unit } from './word-settings.js';
import type { WordFloatingPlacement } from './word/render/word-floating-layout.js';

// The drawing grid is a view aid. Paragraph line pitch and table gridlines
// have independent owners. Only a completed move enters document history.
export function wordDrawingGrid(host:HTMLElement,tools:OfficeTools,refresh:()=>void) {
  const visible=()=>host.hasAttribute('data-word-screen-grid');
  const toggle=()=>{host.toggleAttribute('data-word-screen-grid');refresh()};
  const title=['绘图网格','Drawing grid'] as const;
  let horizontal=9,vertical=9,snapping=false;
  function settings() {
    openWordSettings(tools,host,title,[{name:title,fields:[
      flag('showGrid',['在屏幕上显示网格线','Show gridlines on screen'],visible()),
      flag('snap',['对象与网格对齐','Snap objects to grid'],snapping),
      {...unit('horizontal',['水平间距（磅）','Horizontal spacing (pt)'],horizontal,1,720),step:.25},
      {...unit('vertical',['垂直间距（磅）','Vertical spacing (pt)'],vertical,1,720),step:.25},
    ]}],draft=>{
      horizontal=Number(draft.horizontal);
      vertical=Number(draft.vertical);
      snapping=draft.snap==='true';
      host.style.setProperty('--word-drawing-grid-x',horizontal+'pt');
      host.style.setProperty('--word-drawing-grid-y',vertical+'pt');
      host.toggleAttribute('data-word-screen-grid',draft.showGrid==='true');
      refresh();
      return undefined;
    });
  }
  function snap(placement:WordFloatingPlacement,x:number,y:number) {
    if (!snapping || !placement.referenceX.margin || !placement.referenceY.margin) return;
    function nearest(value:number,origin:number,step:number){
      const pixels=step*4/3;
      return origin+Math.round((value-origin)/pixels)*pixels;
    }
    return {x:nearest(x,placement.referenceX.margin[0],horizontal),y:nearest(y,placement.referenceY.margin[0],vertical)};
  }
  return {visible,toggle,settings,snap};
}
