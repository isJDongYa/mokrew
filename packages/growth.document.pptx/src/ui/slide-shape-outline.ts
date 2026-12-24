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
import type { SlideCommand } from './slide-command.js';
import { isSlideLineShape } from './slide-connector-controls.js';
import { numeric, object, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

const arrows: readonly [string,Caption][] = [
  ['none',['无箭头','No arrow']],['triangle',['三角形','Triangle']],['stealth',['燕尾形','Stealth']],
  ['diamond',['菱形','Diamond']],['oval',['椭圆','Oval']],['arrow',['开放箭头','Open arrow']],
];
const dashes: readonly [string,Caption][] = [
  ['solid',['实线','Solid']],['dot',['点线','Dot']],['dash',['短划线','Dash']],['lgDash',['长划线','Long dash']],
  ['dashDot',['点划线','Dash dot']],['lgDashDotDot',['长划双点线','Long dash dot dot']],
];

export function slideShapeOutline(tools:OfficeTools<SlideCommand>, shapes:readonly Fields[], apply:(line:Fields)=>SlideCommand|undefined) {
  const enabled = shapes.length>0 && shapes.every(shape=>isSlideLineShape(shape) && !object(shape.locks).noChangeArrowheads);
  const line = object(shapes[0]?.line);
  const visible = shapes.length===1 && (line.kind==='none' || !shapes[0]?.line)
    ? {color:'#203864',kind:'solid', width:numeric(line.width)||1} : {};
  const customEnd = (key:'headEnd'|'tailEnd',caption:Caption) => {
    const prior = object(line[key]);
    const sizes = [
      {value:'sm',label:tools.label(['小','Small'])},{value:'med',label:tools.label(['中','Medium'])},
      {value:'lg',label:tools.label(['大','Large'])},
    ];
    return {
      label:tools.label(caption),
      run:()=>tools.app.form(menu.getBoundingClientRect(),[
        {id:'type',label:tools.label(['箭头类型','Arrow type']),value:String(prior.type??'none'),
          options:arrows.map(([value,choice])=>({value,label:tools.label(choice)}))},
        {id:'width',label:tools.label(['箭头宽度','Arrow width']),value:String(prior.width??'med'),options:sizes},
        {id:'length',label:tools.label(['箭头长度','Arrow length']),value:String(prior.length??'med'),options:sizes},
      ],async values=>{
        const command=apply({...visible,[key]:{type:values.type,width:values.width,length:values.length}});
        if(command)await tools.dispatch(command);
      }),
    };
  };
  const end = (key:'headEnd'|'tailEnd',caption:Caption) => ({
    label:tools.label(caption), disabled:!enabled, run:()=>{},
    children:arrows.map(([type,label])=>tools.item(label,enabled ? apply({...visible,[key]:{type}}) : undefined)),
  });
  const menu = tools.menu(['轮廓样式','Outline style'],'pen-line',[
    tools.item(['无线条','No line'],apply({noFill:true})),
    {label:tools.label(['粗细','Weight']),run:()=>{},children:[.25,.5,.75,1,1.5,2,3,4.5,6].map(width=>
      tools.item([width+' 磅',width+' pt'],apply({...visible,width})))},
    {label:tools.label(['虚线','Dashes']),run:()=>{},children:dashes.map(([dash,label])=>tools.item(label,apply({...visible,dash})))},
    end('headEnd',['起点箭头','Start arrow']),end('tailEnd',['终点箭头','End arrow']),
    ...(enabled && shapes.length===1 ? [customEnd('headEnd',['自定义起点箭头','Custom start arrow']),
      customEnd('tailEnd',['自定义终点箭头','Custom end arrow'])] : []),
  ], false, 'position');
  return menu;
}
