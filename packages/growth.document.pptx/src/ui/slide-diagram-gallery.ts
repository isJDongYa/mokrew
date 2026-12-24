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
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element } from '@mokrew/workbench/ui/elements';
import { object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

type Entry = [value: string, label: Caption];
type Section = [caption: Caption, entries: Entry[]];
const flows: Entry[] = [
  ['horizontal-ltr',['向右流程','Rightward']], ['horizontal-rtl',['向左流程','Leftward']],
  ['vertical-ltr',['向下流程','Downward']], ['vertical-rtl',['向上流程','Upward']],
];
const branches: Entry[] = [
  ['std',['标准','Standard']], ['hang',['两者','Both']], ['l',['左悬挂','Left hanging']], ['r',['右悬挂','Right hanging']],
];

function preview(colors: string[], layout: string, style: string) {
  const scene = element('span');
  scene.setAttribute('aria-hidden','true');
  Object.assign(scene.style,{ display:'block', position:'relative', height:'43px', width:'88px' });
  const box = (i:number,x:number,y:number,w:number,h:number) => {
    const item = element('span');
    Object.assign(item.style,{ position:'absolute',left:x+'px',top:y+'px',width:w+'px',height:h+'px',
      borderRadius: i < 0 ? '0' : '2px', backgroundColor:colors[Math.max(0,i)%colors.length],
      boxShadow: i < 0 ? '' : style === 'soft' ? '1px 2px 4px #0005' : style === 'raised' ? '2px 3px 1px #0007' : '' });
    scene.append(item);
    return item;
  };
  if (branches.some(([key])=>layout===key)) {
    const center = layout==='l' ? 62 : layout==='r' ? 25 : 44;
    box(0,center-12,2,24,9);
    box(-1,center,11,1,layout==='std'?7:23);
    const children: [number, number][] = layout==='std' ? [[15,22],[44,22],[73,22]] : layout==='hang'
      ? [[23,15],[65,15],[23,29],[65,29]] : [[87-center,15],[87-center,29]];
    children.forEach(([x,y],i)=>{
      if (layout==='std') box(-1,x,17,1,6);
      const line = box(-1,Math.min(x,center),layout==='std'?17:y+4,Math.abs(x-center),1);
      line.style.zIndex='0';
      box(i+1,x-11,y,22,9);
    });
    return scene;
  }
  const vertical = layout.startsWith('vertical');
  const reverse = layout.endsWith('rtl');
  const arrow = box(-1,vertical ? 24 : 1,9,vertical ? 40 : 86,24);
  Object.assign(arrow.style,{ opacity:'.6',clipPath:'polygon(0 27%,80% 27%,80% 0,100% 50%,80% 100%,80% 73%,0 73%)',
    transform:'rotate('+((vertical ? 90 : 0)+(reverse?180:0))+'deg)' });
  for (let i=0;i<3;i++) {
    const j = reverse ? 2-i : i;
    if (vertical) box(i,29,(reverse ? 10 : 3)+j*11,30,8);
    else box(i,(reverse ? 17 : 4)+j*24,12,18,18);
  }
  return scene;
}

export function slideDiagramGalleries(tools: OfficeTools<SlideCommand>, appearance: Fields, theme: Fields, parent: Fields | undefined,
  apply: (name:string,fields:Fields)=>void) {
  const colorMap = object(theme.colorMap), themeColors = object(theme.colors);
  const palette = stringValue(appearance.palette);
  const color = (key:string) => stringValue(themeColors[stringValue(colorMap[key])||key]) || 'var(--accent)';
  const colors = (value:string) => value.startsWith('cycle') ? value.slice(5).split('').map(i=>color('accent'+i)) : [color(value||'accent1')];
  const style = stringValue(appearance.quickStyle);
  const layout = appearance.layout ? appearance.layout+'-'+(appearance.reversed || appearance.direction==='rtl' ? 'rtl':'ltr') : stringValue(parent?.branchLayout);
  function gallery(type:'layout'|'colors'|'style', caption:Caption, glyph:string, active:string, sections:Section[],
    select:(value:string)=>void) {
    const control = tools.action(caption,glyph,anchor=>{
      const panel = element('div','menu');
      panel.dataset.diagramGallery=type;
      panel.setAttribute('role','dialog');
      panel.setAttribute('aria-label',tools.label(caption));
      Object.assign(panel.style,{ width:'max-content',maxWidth:'calc(100vw - 16px)',maxHeight:'min(520px, 74vh)',overflow:'auto',padding:'10px' });
      let dismiss:()=>void;
      for(const [title,entries] of sections) {
        const heading = element('div','',tools.label(title));
        Object.assign(heading.style,{padding:'6px',fontWeight:'600'});
        const group = element('div');
        Object.assign(group.style,{ display:'grid',gap:'4px',gridTemplateColumns:type==='layout'?'repeat(2,1fr)':'repeat(3,1fr)' });
        panel.append(heading,group);
        for(const [value,label] of entries) {
          const tile = button(tools.label(label),()=>{
            dismiss();
            if (active!==value) select(value);
          });
          tile.dataset.diagramOption=value;
          tile.setAttribute('aria-pressed',String(value===active));
          Object.assign(tile.style,{display:'grid',height:'auto',padding:'4px',placeItems:'center',minWidth:'100px',fontSize:'12px'});
          if (active===value) tile.style.outline='1px solid var(--accent)';
          tile.prepend(preview(colors(type==='colors'?value:palette),type==='layout'?value:'horizontal-ltr',type==='style'?value:style));
          group.append(tile);
        }
      }
      dismiss=tools.app.popups.open(anchor,panel);
      (panel.querySelector<HTMLElement>('[aria-pressed=true]') ?? panel.querySelector('button'))?.focus({preventScroll:true});
    },{disabled:!active});
    control.setAttribute('aria-haspopup','dialog');
    return control;
  }
  const sections: Section[] = [
    [['主题颜色（主色）','Theme colors'],[['cycle113',['主色','Primary']],['cycle141',['双色','Duo']],['cycle135',['间隔色','Alternate']]]],
    [['彩色','Colorful'],[['cycle123456',['彩色 1','Colorful 1']],['cycle345612',['彩色 2','Colorful 2']],['cycle561234',['彩色 3','Colorful 3']]]],
  ];
  for (let i=1;i<=6;i++) {
    sections.push([['着色 '+i,'Accent '+i],[
      ['accent'+i,['单色','Solid']],['cycle'+i+(i%6+1),['邻近色','Adjacent']],['cycle'+i+((i+2)%6+1),['对比色','Contrast']],
    ]]);
  }
  return [
    gallery('layout',['布局库','Layout gallery'],'layout-grid',layout,
      appearance.layout ? [[['整体流程','Entire process'],flows]] : [[['所选节点的子级布局','Selected subordinates'],branches]],
      value=>{
        if (appearance.layout) {
          const [layout,direction]=value.split('-');
          apply('setDiagramLayout',{layout,direction});
        } else if (parent) apply('setDiagramLayout',{nodeId:parent.id,branchLayout:value});
      }),
    gallery('colors',['更改颜色','Change colors'],'palette',palette,sections,value=>apply('setDiagramPalette',{palette:value})),
    gallery('style',['图示样式','SmartArt styles'],'layers',appearance.reset ? style || 'custom' : '',[
      [['图示样式','SmartArt styles'],[['flat',['简洁','Simple']],['soft',['柔和阴影','Soft shadow']],['raised',['浮起','Raised']]]],
    ],quickStyle=>apply('setDiagramPalette',{quickStyle})),
  ];
}
