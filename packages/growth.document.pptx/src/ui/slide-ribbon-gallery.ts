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
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { slideTextWarps } from './slide-word-art.js';
import { itemAt, object, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { slideSvgFile } from './slide-picture-sources.js';

const samples = [
  ['蓝色', 'Blue', '#27679D', '#133E67'],
  ['橙色', 'Orange', '#ED913D', '#934210'],
  ['青色', 'Teal', '#31A69B', '#125550'],
  ['紫色', 'Purple', '#9A76C2', '#492774'],
  ['白色', 'White', '#FFFFFF', '#2B3E57'],
  ['深灰色', 'Charcoal', '#334155', '#0F172A'],
] as const;

export function slideStyleStrip(tools: OfficeTools<SlideCommand>, type: 'text' | 'shape', targets: Fields[],
  apply: (style: Fields) => SlideCommand | undefined) {
  const text = type === 'text';
  const gallery = element('div', 'office-slide-style-strip');
  gallery.setAttribute('role', 'group');
  gallery.setAttribute('aria-label', tools.label(text ? ['艺术字样式', 'WordArt styles'] : ['形状快速样式', 'Quick shape styles']));
  for (const [zh, en, color, edge] of samples) {
    const outline = { kind: 'solid', color: edge, width: text ? 1 : 2 };
    const shadow = text && en==='Purple';
    const style = text ? { color, textOutline: outline, ...(shadow ? {
      textEffect:{kind:'outerShdw',settings:{color:edge,opacity:65,radius:2,distance:3,direction:45}},
    }: {}) }
      : { fill: { kind: 'solid', color }, line: { ...outline, dash: 'solid' } };
    const caption: Caption = text ? [zh + '艺术字', en + ' WordArt'] : [zh + '形状样式', en + ' shape style'];
    const pressed = Boolean(targets.length) && targets.every(target => {
      const fill = object(text ? target.textPaint : target.fill);
      const line = object(text ? target.textOutline : target.line);
      return fill.kind === 'solid' && solidColor(fill.color).toUpperCase() === color
        && line.kind === 'solid' && solidColor(line.color).toUpperCase() === edge && line.width === outline.width
        && (text || line.dash === 'solid');
    });
    const button = tools.command(caption, 'type', apply(style), { pressed });
    const preview = element('span', text ? 'slide-style-text' : 'slide-style-shape', text ? 'A' : 'Aa');
    preview.style.setProperty('--sample-fill', color);
    preview.style.setProperty('--sample-line', edge);
    if (shadow) preview.style.textShadow = '2px 2px 2px '+edge;
    button.dataset.slideStyle = type;
    button.replaceChildren(preview);
    gallery.append(button);
  }
  return gallery;
}

export function slideShapeThemeStrip(tools:OfficeTools<SlideCommand>, theme:Fields, apply:(style:Fields)=>SlideCommand|undefined) {
  const colors=object(theme.colors),mapping=object(theme.colorMap);
  const presets=Array.from({length:6},(_,i)=>{
    const scheme='accent'+(i+1);
    return {scheme, color:solidColor(colors[stringValue(mapping[scheme])||scheme]), label:tools.label(['强调色 '+(i+1),'Accent '+(i+1)])};
  }).filter(item=>item.color);
  const title:Caption=['主题形状样式','Theme shape styles'];
  return tools.action(title,'palette',anchor=>{
    const gallery = element('div','menu office-slide-style-strip');
    gallery.setAttribute('role','group');
    gallery.setAttribute('aria-label',tools.label(title));
    for (const item of presets) {
      const {color,scheme,label}=item;
      const fill={kind:'solid',color,scheme};
      const edge=solidColor(colors.dk1);
      const line={kind:'solid',width:1,dash:'solid',scheme:edge?'dk1':scheme,color:edge||color};
      const control=tools.command([label,label],'square',apply({fill,line}));
      const preview=element('span','slide-style-shape','Aa');
      preview.style.setProperty('--sample-fill',color);
      preview.style.setProperty('--sample-line',line.color);
      control.dataset.slideStyle=scheme;
      control.replaceChildren(preview);
      control.addEventListener('click',()=>tools.app.popups.close());
      gallery.append(control);
    }
    tools.app.popups.open(anchor,gallery,true);
  },{disabled:!presets.length,compact:true});
}

// Native SVG plus a raster fallback. Neither the palette nor insertion requires a service.
const localIcons: readonly [Caption, string, string][] = [
  [['星形', 'Star'], 'star', 'M12 2 15 9 22 9 17 14 19 22 12 17 5 22 7 14 2 9 9 9Z'],
  [['爱心', 'Heart'], 'heart', 'M12 21 4 13C-3 6 6 -1 12 6 18 -1 27 6 20 13Z'],
  [['对勾', 'Check mark'], 'check', 'M1 12 4 9 9 14 20 3 23 6 9 20Z'],
  [['闪电', 'Lightning'], 'zap', 'M13 1 3 14H10L8 23 21 9H14L16 1Z'],
  [['位置', 'Location'], 'map-pin', 'M12 23C7 16 4 13 4 9A8 8 0 1 1 20 9C20 13 17 16 12 23ZM9 9A3 3 0 1 0 15 9A3 3 0 1 0 9 9Z'],
  [['向右箭头', 'Right arrow'], 'right', 'M2 9H13V3L23 12 13 21V15H2Z'],
  [['向左箭头', 'Left arrow'], 'left', 'M22 9H11V3L1 12 11 21V15H22Z'],
  [['时钟', 'Clock'], 'clock', 'M12 1A11 11 0 1 0 12 23A11 11 0 1 0 12 1M11 5H13V12L17 15 16 17 11 13Z'],
  [['日历', 'Calendar'], 'calendar', 'M2 4H6V1H8V4H16V1H18V4H22V22H2ZM4 9V20H20V9Z'],
  [['文件夹', 'Folder'], 'folder', 'M2 4H9L12 7H22V20H2Z'],
  [['信封', 'Envelope'], 'mail', 'M2 5H22V19H2ZM4 7L12 13 20 7V9L12 15 4 9Z'],
  [['旗帜', 'Flag'], 'flag', 'M3 2H6V3C10 0 14 6 21 3V14C14 17 10 11 6 14V22H3Z'],
];
export function slideEquationButton(tools: OfficeTools<SlideCommand>, create: ((text: string) => SlideCommand) | undefined) {
  const split = element('div', 'office-slide-insert-split');
  const label: Caption = ['公式（UnicodeMath）', 'Equation (UnicodeMath)'];
  const choices: [Caption, string, string][] = [
    [['分式', 'Fraction'], 'a/b','ᵃ⁄ᵦ'], [['平方','Square'],'x^2','x²'], [['下标','Subscript'],'x_1','x₁'],
    [['根式','Radical'],'√(x)','√x'], [['分式与根式','Radical fraction'],'√(x)/2','√x ⁄ 2'],
    [['矩阵','Matrix'],'\\matrix(1&2@3&4)','[ 1  2  ┊  3  4 ]'],
  ];
  const more = tools.action(['常用公式结构', 'Equation structures'], 'chevron-down', anchor => {
    if (!create) return;
    tools.app.popups.menu(anchor, choices.map(([caption, value, shortcut]) => ({
      label: tools.label(caption), shortcut, run: () => tools.app.form(anchor, [
        { id: 'formula', label: tools.label(label), value },
      ], values => tools.dispatch(create(stringValue(values.formula)))),
    })));
  }, { compact: true, disabled: !create });
  more.setAttribute('aria-haspopup', 'menu');
  split.append(tools.primary(tools.form(['插入公式', 'Insert equation'], 'sigma',
    [{ id: 'formula', label, value: 'x^2/2' }], create ? values => create(stringValue(values.formula)) : undefined)), more);
  return split;
}

const iconGroups: [Caption, string[]][] = [
  [['全部','All'],[]], [['常用','Common'],['star','heart','check','zap']],
  [['方向','Direction'],['left','right','map-pin','flag']],
  [['办公','Office'],['calendar','mail','folder','clock']],
];

export function slideIconLibrary(tools: OfficeTools<SlideCommand>, slideId: string, available: () => { x: number; y: number; width: number; height: number }) {
  const caption:Caption=['图标','Icons'];
  const trigger=tools.action(caption,'shapes',anchor=>{
    const panel=element('div','menu pptx-local-icons');
    const search=input(tools.label(['搜索本地图标','Search local icons']),'','search');
    const groups=element('div','actions');
    const grid=element('div','pptx-icon-choices');
    const empty=element('div','',tools.label(['没有匹配的图标','No matching icons']));
    empty.setAttribute('role','status');
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',tools.label(caption));
    grid.setAttribute('role','menu');
    let selected=itemAt(iconGroups, 0)[1];
    const chips=iconGroups.map(([group,keys])=>button(tools.label(group),()=>{
      selected=keys;refresh();
    },undefined,'flat-button'));
    groups.append(...chips);
    const tiles=localIcons.map(([title,key,path])=>{
      const text=tools.label(title);
      const svg='<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256" viewBox="0 0 24 24">'
        + '<path fill="#27679D" fill-rule="evenodd" d="' + path + '"/></svg>';
      const tile=button(text,()=>{
        tools.app.popups.close();
        tools.app.act(async()=>{
          const area=available();
          const size=Math.min(area.width,area.height,914400);
          const bounds={x:Math.round(area.x+(area.width-size)/2),y:area.y,width:size,height:size};
          const picture=await slideSvgFile(btoa(svg));
          await tools.dispatch({kind:'presentation.addImage',slideId,bounds,name:text,...picture});
        });
      },undefined,'pptx-icon-choice');
      tile.setAttribute('role','menuitem');
      const preview=element('img');
      preview.alt='';
      preview.src='data:image/svg+xml;base64,'+btoa(svg);
      tile.prepend(preview);
      return {key,tile,terms:[...title,key].join(' ').toLowerCase()};
    });
    function refresh() {
      const query=search.value.trim().toLowerCase();
      chips.forEach((control,i)=>control.setAttribute('aria-pressed',String(selected===itemAt(iconGroups, i)[1])));
      const found=tiles.filter(row=>(!selected.length||selected.includes(row.key))&&row.terms.includes(query));
      grid.replaceChildren(...found.map(row=>row.tile));
      empty.hidden=found.length>0;
    }
    search.addEventListener('input',refresh);
    search.addEventListener('keydown',event=>{
      if(event.key==='Enter' && grid.childElementCount===1) {
        event.preventDefault();
        grid.querySelector('button')?.click();
      }
    });
    refresh();
    panel.append(search,groups,grid,empty);
    tools.app.popups.open(anchor,panel,true);
    search.focus({preventScroll:true});
  },{disabled:!slideId});
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}

export function slideWordArtPicker(tools:OfficeTools<SlideCommand>, enabled:boolean,
  insert:(text:string,preset:string,color:string,style?:Fields)=>SlideCommand) {
  const caption:Caption=['插入艺术字','Insert WordArt'];
  const trigger=tools.action(caption,'type',anchor=>{
    const panel=element('div','menu form-popover pptx-word-art-picker');
    const form=element('form');
    panel.setAttribute('aria-label',tools.label(caption));
    const label=tools.label(['艺术字正文','WordArt text']);
    const text=input(label);
    text.required=true;
    const styleName=tools.label(['艺术字样式','WordArt styles']);
    const gallery=element('div','pptx-word-art-styles');
    gallery.setAttribute('role','group');gallery.setAttribute('aria-label',styleName);
    const warp=element('select');
    for(const [value,name] of slideTextWarps) warp.append(new Option(tools.label(name),value));
    warp.value='textArchUp';
    const transform=tools.label(['形态','Transform']);
    warp.setAttribute('aria-label',transform);
    const colorName=tools.label(['文字颜色','Text color']);
    const ink=input(colorName,'#25729a','color');
    type WordArt = Pick<Exclude<NonNullable<SlideCommand['style']>, string>, 'textEffect'>
      & { textOutline: { kind: 'solid'; color: string; width: number } };
    let style: WordArt | undefined;
    const reset=button(tools.label(['仅填充','Fill only']),()=>choose(reset,undefined),undefined,'flat-button');
    function choose(item:HTMLButtonElement,next:WordArt|undefined) {
      style=next;
      for(const option of [reset,...gallery.querySelectorAll('button')]) option.setAttribute('aria-pressed',String(item===option));
    }
    for(const [zh,en,color,edge] of samples) {
      const shadow=en==='Purple';
      const item=button(tools.label([zh+'艺术字',en+' WordArt']),()=>{
        ink.value=color;
        choose(item,{textOutline:{kind:'solid',color:edge,width:1},
          ...(shadow?{textEffect:{kind:'outerShdw',settings:{color:edge,opacity:65,radius:2,distance:3,direction:45}}}:{})});
      },undefined,'pptx-word-art-choice');
      const glyph=element('span','slide-style-text','A');
      glyph.style.setProperty('--sample-fill',color);
      glyph.style.setProperty('--sample-line',edge);
      if(shadow) glyph.style.textShadow='2px 2px 2px '+edge;
      item.replaceChildren(glyph);gallery.append(item);
    }
    choose(reset,undefined);
    const actions=element('div','actions form-popover-actions');
    const accept=element('button','primary-button',tools.label(['插入','Insert']));
    accept.type='submit';
    const cancel=button(tools.label(['取消','Cancel']),()=>close(),undefined,'flat-button');
    actions.append(cancel,accept);
    form.append(field(label,text),gallery,reset,field(transform,warp),field(colorName,ink),actions);
    panel.append(form);
    form.addEventListener('submit',event=>{
      event.preventDefault();
      if(!text.value.trim() || accept.disabled) return;
      accept.disabled=true;
      tools.app.act(async()=>{
        try {
          await tools.dispatch(insert(text.value,warp.value,ink.value,style));
          if(panel.isConnected) close();
        } finally { accept.disabled=false }
      });
    });
    const close=tools.app.popups.dialog(anchor.getBoundingClientRect(),panel,()=>{
      if(anchor.isConnected && document.activeElement===document.body) anchor.focus({preventScroll:true});
    });
    text.focus({preventScroll:true});
  },{disabled:!enabled});
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}

export function slideSymbolPicker(tools:OfficeTools<SlideCommand>,create:((glyph:string)=>SlideCommand|undefined)|undefined,
  binding?:{ begin:()=>void; valid:()=>boolean; focus:()=>void; track:(dismiss:()=>void)=>void }) {
  const trigger=tools.action(['符号','Symbol'],'omega',anchor=>{
    if(!create)return;
    binding?.begin();
    const panel=element('div','menu form-popover pptx-symbol-picker');
    panel.setAttribute('aria-label',tools.label(['插入符号','Insert symbol']));
    const form=element('form');
    const grid=element('div','pptx-symbol-grid');
    grid.setAttribute('role','group');
    grid.setAttribute('aria-label',tools.label(['常用符号','Common symbols']));
    const preview=element('output','pptx-symbol-preview','Ω');
    const title=tools.label(['符号字符','Symbol character']);
    const symbol=input(title,'Ω');
    const feedback=element('p','form-popover-error');
    feedback.hidden=true;
    for(const glyph of 'ΩαβγδεθπΣΔλμ°℃‰€±×÷≈≠≤≥∞√∑∫∂∈⊂∧∨←↑→↓⇔★☆✓©®™§•◆●○'){
      const choice=button(glyph,()=>{symbol.value=glyph;form.requestSubmit()},undefined,'flat-button');
      choice.addEventListener('pointerenter',()=>{preview.value=glyph});
      choice.addEventListener('focus',()=>{preview.value=glyph});
      grid.append(choice);
    }
    grid.addEventListener('pointerleave',()=>{preview.value=symbol.value});
    symbol.addEventListener('input',()=>{preview.value=symbol.value});
    const submit=element('button','primary-button',tools.label(['插入','Insert']));
    submit.type='submit';
    const actions=element('div','actions form-popover-actions');
    actions.append(preview,button(tools.app.tr('cancel'),()=>close(),undefined,'flat-button'),submit);
    form.append(grid,field(title,symbol),feedback,actions);
    panel.append(form);
    const close=tools.app.popups.open(anchor.getBoundingClientRect(),panel);
    binding?.track(close);
    form.addEventListener('submit',event=>{
      event.preventDefault();
      if(submit.disabled)return;
      const value=symbol.value;
      if(!value||value.length>64||/[\p{Cc}\p{Cs}]/u.test(value)||[...new Intl.Segmenter().segment(value)].length!==1){
        feedback.textContent=tools.label(['请选择一个字符','Select one character']);
        feedback.hidden=false;return;
      }
      if(binding&&!binding.valid())return;
      const command=create(value);
      if(!command)return;
      submit.disabled=true;
      close();
      binding?.focus();
      tools.app.act(()=>tools.dispatch(command));
    });
  },{disabled:!create});
  trigger.setAttribute('aria-haspopup','dialog');
  if(binding)trigger.dataset.slideFormatForm='';
  return trigger;
}
