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
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

export const borderStyles:readonly [string,Caption][]=[
  ['none',['无边框','No borders']],['hair',['发丝线','Hairline']],['dotted',['点线','Dotted']],
  ['dashDotDot',['双点划线','Dash dot dot']],['dashDot',['点划线','Dash dot']],['dashed',['虚线','Dashed']],
  ['thin',['细实线','Thin']],['mediumDashDotDot',['中双点划线','Medium dash dot dot']],
  ['slantDashDot',['斜点划线','Slanted dash dot']],['mediumDashDot',['中点划线','Medium dash dot']],
  ['mediumDashed',['中虚线','Medium dashed']],['medium',['中实线','Medium']],['thick',['粗实线','Thick']],['double',['双线','Double']],
];

export function borderLineSample(style:string){
  const sample=element('span','sheet-line-sample');
  sample.setAttribute('aria-hidden','true');
  sample.dataset.lineStyle=style;
  const line=document.createElementNS('http://www.w3.org/2000/svg','svg');
  line.setAttribute('viewBox','0 0 84 10');
  line.setAttribute('preserveAspectRatio','none');
  const patterns:Record<string,string>={dashed:'6 3',dotted:'1 2',dashDot:'6 3 1 3',dashDotDot:'6 2 1 2 1 2',
    mediumDashed:'8 3',mediumDashDot:'8 3 2 3',mediumDashDotDot:'8 3 2 3 2 3'};
  const path=document.createElementNS(line.namespaceURI,'path');
  path.setAttribute('stroke','currentColor');
  path.setAttribute('fill','none');
  path.setAttribute('stroke-width',style==='hair'?'.5':style.startsWith('medium')?'2':style==='thick'?'3':'1');
  if(patterns[style])path.setAttribute('stroke-dasharray',patterns[style]);
  path.setAttribute('d',style==='double'?'M1 3.5H83M1 6.5H83':style==='slantDashDot'?
    Array.from({length:5},(_,i)=>'M'+(i*17+2)+' 3.5h9l-2 3H'+i*17+'z m11 0h2l-2 3h-2z').join(''):'M1 5.5H83');
  line.append(path);sample.append(line);return sample;
}

export function borderLineGrid(local:(caption:Caption)=>string,line:HTMLSelectElement){
  const grid=element('div','sheet-line-grid');
  grid.setAttribute('aria-label',local(['线条样式','Line style']));
  grid.setAttribute('role','group');
  const refresh=()=>{
    for(const item of grid.querySelectorAll<HTMLButtonElement>('button'))
      item.setAttribute('aria-pressed',String(item.dataset.line===line.value));
  };
  for(const [style,label] of borderStyles){
    const choice=button(local(label),()=>{
      line.value=style;
      line.dispatchEvent(new Event('change',{bubbles:true}));
    });
    choice.dataset.line=style;
    choice.dataset.hint=local(label);
    if(style!=='none')choice.replaceChildren(borderLineSample(style));
    grid.append(choice);
  }
  line.addEventListener('change',refresh);
  refresh();return grid;
}
