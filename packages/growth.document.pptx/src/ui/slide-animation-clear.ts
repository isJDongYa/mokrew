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
import { optionalField, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { animationPresets } from './slide-animation-pane.js';

export function animationRemoval(tools:OfficeTools<SlideCommand>,slides:Fields[],current:Fields|undefined,
  selectedPages:Fields[],shapeIds:string[],stop:()=>void) {
  const local=tools.label.bind(tools);
  const targets=new Set(shapeIds);
  const all=slides.flatMap(page=>records(page.animations).map(effect=>({page,effect})));
  const pages=new Set(selectedPages.length ? selectedPages : current ? [current] : []);
  const object=all.filter(({page,effect})=>page===current && targets.has(stringValue(effect.targetShapeId)));
  const selected=all.filter(({page})=>pages.has(page));
  const scopes=[
    {value:'objects',label:local(['删除选中对象所有动画','Remove all animations on selected objects']),entries:object},
    {value:'slides',label:local(['删除选中幻灯片的所有动画','Remove all animations on selected slides']),entries:selected},
    {value:'deck',label:local(['删除演示文稿中的所有动画','Remove all animations in this presentation']),entries:all},
  ];
  const more=local(['更多删除选项…','More removal options…']);
  return {
    enabled:!!all.length,
    options(anchor:HTMLElement) {
      const position=anchor.getBoundingClientRect();
      const confirm=(scope?:typeof scopes[number])=>{
        const choices=scope?[scope]:scopes.filter(choice=>choice.entries.length);
        const list=scope?scope.entries:all;
        const options=animationPresets.filter(([name])=>list.some(({effect})=>effect.preset===name))
          .map(([value,label])=>({value,label:local(label)}));
        tools.app.form(position,[
          {id:'scope',label:local(['删除范围','Remove from']),...optionalField('value', choices[0]?.value),
            options:choices.map(({value,label,entries})=>({value,label:label+' ('+entries.length+')'}))},
          ...scope?[]:[{id:'effect',label:local(['指定效果','Effect']),value:'*',
            options:[{value:'*',label:local(['全部效果','All effects'])},...options]}],
        ],async values=>{
          const match=choices.find(choice=>choice.value===values.scope);
          const entries=match?.entries.filter(({effect})=>scope||values.effect==='*'||effect.preset===values.effect);
          if (!entries?.length) throw new Error(local(['所选范围内无此效果','No matching effects in this range']));
          stop();
          await tools.dispatch({kind:'document.batch',commands:entries.map(({page,effect})=>({
            kind:'presentation.removeAnimation',slideId:stringValue(page.id),animationId:stringValue(effect.id),
          }))});
        },local(['删除','Remove']),undefined,{label:scope?.label??more});
      };
      return [...scopes.map(item=>({label:item.label,disabled:!item.entries.length,run:()=>confirm(item)})),
        {label:more,disabled:!all.length,run:()=>confirm()}];
    },
  };
}
