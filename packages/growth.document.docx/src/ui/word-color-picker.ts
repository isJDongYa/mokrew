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
import type { WordTools } from './word-tools.js';
import { readWordPreference, wordValues } from './word-values.js';
import { wordThemeTone } from '@mokrew/docx-shared/theme-tone';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { WordColorSampler } from './word-color-sample.js';
import { optionalField, itemAt, object, solidColor, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

export const themeColors = [
  ['dk1', 'dark1', ['深色 1', 'Dark 1']], ['lt1', 'light1', ['浅色 1', 'Light 1']],
  ['dk2', 'dark2', ['深色 2', 'Dark 2']], ['lt2', 'light2', ['浅色 2', 'Light 2']],
  ['accent1', 'accent1', ['强调色 1', 'Accent 1']], ['accent2', 'accent2', ['强调色 2', 'Accent 2']],
  ['accent3', 'accent3', ['强调色 3', 'Accent 3']], ['accent4', 'accent4', ['强调色 4', 'Accent 4']],
  ['accent5', 'accent5', ['强调色 5', 'Accent 5']], ['accent6', 'accent6', ['强调色 6', 'Accent 6']],
  ['hlink', 'hyperlink', ['超链接', 'Hyperlink']], ['folHlink', 'followedHyperlink', ['已访问链接', 'Followed hyperlink']],
] as const;
export const standardColors = ['#000000', '#FFFFFF', '#C00000', '#FF0000', '#FFC000', '#FFFF00',
  '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
type Swatch = { color:string; label?:Caption; themeColor?:string; tint?:string; shade?:string };

// Theme brightness changes HSL lightness. Store the tone alongside the slot,
// so changing the document theme can recompute the color from the new base.
function shadingTones(swatches:Swatch[],font=false) {
  const order=['light1','dark1','light2','dark2','accent1','accent2','accent3','accent4','accent5','accent6'];
  const base=order.flatMap(token=>swatches.filter(s=>s.themeColor===token));
  const tones=[font?[80,60,40,-25,-50]:[20,40,60,-25,-50],[5,15,25,35,50],[50,35,25,15,5]] as const;
  return [...base,...[0,1,2,3,4].flatMap(i=>base.map(s=>{
    const rgb=[1,3,5].map(offset=>parseInt(s.color.slice(offset,offset+2),16)/255);
    const high=Math.max(...rgb),low=Math.min(...rgb),light=(high+low)/2;
    const delta=light>.9?-itemAt(tones[1], i):light<.1?itemAt(tones[2], i):itemAt(tones[0], i);
    const factor=Math.round(255*(1-Math.abs(delta)/100));
    const tone=factor.toString(16).padStart(2,'0').toUpperCase();
    const change=delta<0?{shade:tone}:{tint:tone};
    const color='#'+wordThemeTone(s.color.slice(1),change.tint,change.shade);
    return {...s,color,...change};
  }))];
}

type ColorChoice = { color?: string | null; themeColor?: string | null; gradient?: { endColor:string; angle:number };
  glyphFill?: { color:string; endColor:string; angle:number };
  tint?: string; shade?: string; themeTint?: string; themeShade?: string };

export function wordShadingColor(choice: ColorChoice) {
  return choice.color ? {pattern:'clear',fill:choice.color,...(choice.themeColor?{themeFill:choice.themeColor}:{}),
    ...(choice.tint?{themeFillTint:choice.tint}:{}),...(choice.shade?{themeFillShade:choice.shade}:{})} : null;
}

export function wordColorPicker(tools: WordTools, word: Fields, value: unknown,
  change: ((format: ColorChoice) => void) | undefined, preview?: (color?: string) => void, holdTarget?: () => (() => void) | undefined, split=false, surface?:'paragraph'|'cell', selectedTheme?:unknown, sample?:WordColorSampler) {
  const {option, current, open} = wordColorPalette(tools,word,value,change,preview,holdTarget,surface,selectedTheme,undefined,sample);
  const trigger = tools.action(surface || split ? option : ['字体颜色', 'Font color'], surface==='cell'?'paint-bucket':split?'chevron-down':'type', open, { compact: true, disabled: !change });
  if(!split)trigger.classList.add('office-color', 'word-color-trigger');
  trigger.style.setProperty('--office-swatch', current || 'var(--word-paper-ink)');
  trigger.setAttribute('aria-haspopup', 'dialog');
  return trigger;
}

export function wordColorPalette(tools: WordTools, word: Fields, value: unknown,
  change: ((format: ColorChoice) => void) | undefined, preview?: (color?: string) => void, holdTarget?: () => (() => void) | undefined,
  surface?:'paragraph'|'cell'|'underline'|'table'|'edge'|'page', selectedTheme?:unknown,
  pageCommands?:(anchor:HTMLElement)=>HTMLElement, sample?:WordColorSampler) {
  const paint=surface==='paragraph'||surface==='table'||surface==='edge'||surface==='page';
  const storage = tools.app.storage(':word-'+(surface??'font')+'-color-history');
  const option:Caption=surface==='underline' ? ['下划线颜色','Underline color'] :
    surface==='paragraph' ? ['段落底纹选项','Paragraph shading options'] :
    surface==='table' ? ['表格底纹选项','Table shading options'] :
    surface==='page' ? ['背景','Background'] :
    surface==='edge' ? ['框线颜色','Border pen color'] :
    surface==='cell' ? ['单元格底纹选项','Cell shading options'] : ['字体颜色选项','Font color options'];
  const current = solidColor(value);
  const activeGradient = object(value);
  function open(anchor:HTMLElement) {
    if (!change) return;
    const restore = holdTarget?.();
    const panel = element('div', 'menu word-font-palette');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', tools.label(surface ? option : ['字体颜色', 'Font color']));
    const authored = object(object(word.themePalette).palette);
    const themes: Swatch[] = themeColors.flatMap(([key, themeColor, label]) => {
      const color = solidColor(authored[key]);
      return color ? [{ color, label, themeColor }] : [];
    });
    const fontTones = surface ? [] : [...shadingTones(themes,true), ...themes.filter(t=>t.themeColor==='hyperlink'||t.themeColor==='followedHyperlink')];
    const recent: Swatch[] = [];
    const same = (left: Swatch, right: Swatch) =>
      left.themeColor === right.themeColor && left.tint===right.tint && left.shade===right.shade &&
      left.color.toUpperCase() === right.color.toUpperCase();
    try {
      const saved = wordValues(readWordPreference(storage));
      // Older histories contain only RGB strings. A recent theme choice follows
      // the active document's palette, independently of an equal fixed RGB.
      for (const entry of saved.slice(0,8)) {
        const token = object(entry).themeColor;
        const theme = !surface && typeof token==='string' && fontTones.find(item=>item.themeColor===token &&
          item.tint===object(entry).tint && item.shade===object(entry).shade);
        const choice = theme ? { color:theme.color,...optionalField('themeColor', theme.themeColor),...optionalField('tint', theme.tint),...optionalField('shade', theme.shade) } : {color:solidColor(entry)};
        if (choice.color && !recent.some(previous=>same(previous,choice))) recent.push(choice);
      }
    } catch { /* Ignore malformed color history. */ }
    let closeShades:(()=>void)|undefined;
    function pick(color: string | null, themeColor: string | null = null,tint?:string,shade?:string): void {
      if (color && color !== 'auto') {
        const selected = { color, ...optionalField('themeColor', surface ? undefined : themeColor ?? undefined),
          ...optionalField('tint', surface?undefined:tint),...optionalField('shade', surface?undefined:shade) };
        const colors = [selected, ...recent.filter(previous=>!same(previous,selected))].slice(0,8);
        try {
          localStorage.setItem(storage,JSON.stringify(colors.map(item=>item.themeColor ?
            {rgb:item.color,themeColor:item.themeColor,tint:item.tint,shade:item.shade} : item.color)));
        } catch { /* A full preference store must not block applying the color. */ }
      }
      closeShades?.();
      tools.app.popups.close();
      change?.({color,themeColor,...(tint?(surface?{tint}:{themeTint:tint}):{}),...(shade?(surface?{shade}:{themeShade:shade}):{})});
    }
    let marked = false;
    function section(title: Caption, swatches: Swatch[], parent:HTMLElement=panel): void {
      if (!swatches.length) return;
      const group = element('fieldset', 'word-palette-swatches');
      group.append(element('legend', '', tools.label(title)));
      if(paint||!surface)group.style.gridTemplateColumns='repeat(10,minmax(0,1fr))';
      for (const { label, color, themeColor,tint,shade } of swatches) {
        const name = label ? tools.label(label) + ' ' + color.toUpperCase() : color.toUpperCase();
        const swatch = button(name, () => pick(color, themeColor ?? null,tint,shade), undefined, 'word-palette-swatch');
        swatch.textContent = '';
        swatch.title = name;
        if (themeColor) swatch.dataset.wordThemeColor = themeColor;
        if(tint)swatch.dataset.wordTint=tint;
        if(shade)swatch.dataset.wordShade=shade;
        if (themeColor && !label) {
          const theme = themes.find(item=>item.themeColor===themeColor);
          if (theme?.label) swatch.title = tools.label(theme.label)+' '+name;
          swatch.setAttribute('aria-description',swatch.title);
          swatch.classList.add('word-recent-theme');
        }
        swatch.style.setProperty('--word-swatch', color);
        const selected = current.toUpperCase() === color.toUpperCase()
          && (!!surface || !marked && themeColor === (selectedTheme ?? undefined));
        swatch.setAttribute('aria-pressed', String(!!selected));
        if (selected) marked = true;
        swatch.addEventListener('pointerenter', () => preview?.(color));
        swatch.addEventListener('pointerleave', () => preview?.());
        swatch.addEventListener('focus', () => preview?.(color));
        swatch.addEventListener('blur', () => preview?.());
        group.append(swatch);
      }
      parent.append(group);
    }
    if(paint){
      const edge=surface==='edge';
      const clear=button(tools.label(edge?['自动','Automatic']:surface==='page'?['删除页面背景','Remove page background']:['无填充颜色','No fill']),()=>pick(edge?'auto':null));
      const mark=element('span');
      mark.setAttribute('aria-hidden','true');
      mark.style.cssText='width:15px;height:15px;border:1px solid var(--line);background:linear-gradient(135deg,transparent 45%,var(--danger) 46% 54%, transparent 55%)';
      if(edge)mark.style.background='#000000';
      clear.prepend(mark);
      panel.append(clear);
      section(['主题颜色','Theme colors'],shadingTones(themes));
    }else section(['主题色', 'Theme colors'], surface?themes:fontTones);
    const standard=paint?standardColors.slice(2):surface?standardColors:[...standardColors.slice(2),...standardColors.slice(0,2)];
    section(['标准色', 'Standard colors'], standard.map(color => ({ color })));
    if(!surface || surface==='page' && word.documentFamily!=='strict'){
      const gradients=element('fieldset','word-palette-swatches');
      gradients.append(element('legend','',tools.label(['渐变填充','Gradient fill'])));
      gradients.style.gridTemplateColumns='repeat(9,minmax(0,1fr))';
      const colors = !surface ? [
        ['0C416E','269ACE',0],['701B39','DC5551',0],['093D4D','28AD88',0],
        ['3D2675','AD4DB7',0],['763A19','ED9D25',0],['13325C','547CCD',0],
        ['7B1355','F28D64',0],['382653','566CCE',0],['151825','8392AC',0],
      ] as const : [
        ['FCFAE4','F6D6BB',0],['E7F7FF','A8CBEA',45],['FFFFF6','CFE3BA',90],
        ['FFF4EE','F6C4D9',135],['F9FAFF','CCCFEC',90],['FFFFFF','D9D9D9',0],
        ['ECFFF9','93D4D0',45],['F9FAF2','FAE68C',90],['F4F3FE','B7A8D4',135],
      ] as const;
      for(let row=0;row<4;row++)for(const [start,endColor,base] of colors){
        if (!surface && row===3 && gradients.childElementCount>32) {
          const gap=element('span','word-palette-gap');
          gap.setAttribute('aria-hidden','true');
          gradients.append(gap);
          continue;
        }
        const angle=(base+row*45)%180;
        const name=tools.label(['渐变','Gradient'])+' #'+start+' → #'+endColor+' '+angle+'°';
        const item=button(name,()=>{
          tools.app.popups.close();
          change?.(surface ? {color:'#'+start,gradient:{endColor,angle}} : {glyphFill:{color:'#'+start,endColor:'#'+endColor,angle}});
        },undefined,'word-palette-swatch');
        item.title=name;item.textContent='';item.dataset.wordGradient=row===0?endColor:endColor+'-'+angle;
        item.dataset.wordAngle=String(angle);item.dataset.wordGradientStart=start;item.dataset.wordGradientEnd=endColor;
        const active = object(word.pageBackgroundGradient);
        const selected=surface?current.toUpperCase()==='#'+start && active.endColor===endColor && active.angle===angle
          :activeGradient.color==='#'+start && activeGradient.endColor==='#'+endColor && (activeGradient.angle??90)===angle && !activeGradient.transparency;
        item.setAttribute('aria-pressed',String(selected));
        item.style.background='linear-gradient('+(surface?180-angle:90+angle)+'deg,#'+start+',#'+endColor+')';
        gradients.append(item);
      }
      panel.append(gradients);
    }
    section(['最近使用', 'Recent colors'], recent);
    const actions = element('div', 'word-palette-actions');
    if(surface==='page'||!surface){
      const label=tools.label(['更多填充色','Additional fills']);
      const colors=element('div',surface?'word-extra-fills':'menu word-font-palette word-extra-fills');
      const more=button(label,()=>{
        if (!surface) {
          more.focus({preventScroll:true});
          more.setAttribute('aria-expanded','true');
          closeShades=tools.app.popups.open(more,colors,false,false,'right',()=>{
            more.setAttribute('aria-expanded','false');
            closeShades=undefined;
            preview?.();
          });
          return;
        }
        colors.hidden=!colors.hidden;
        more.setAttribute('aria-expanded',String(!colors.hidden));
        if(!colors.hidden)colors.scrollIntoView({block:'nearest'});
      });
      more.setAttribute('aria-expanded','false');
      const shades:Swatch[]=[];
      for(const brightness of [92,80,68,56,44,32])for(let h=0;h<12;h++){
        const light=brightness/100,a=.7*Math.min(light,1-light);
        const hex=[0,8,4].map(n=>{
          const k=(n+h)%12;
          return Math.round(255*(light-a*Math.max(-1,Math.min(k-3,9-k,1)))).toString(16).padStart(2,'0');
        }).join('');
        shades.push({color:'#'+hex});
      }
      section(['色调','Hue'],shades,colors);
      const extra=colors.firstElementChild;
      if(extra instanceof HTMLElement)extra.style.gridTemplateColumns='repeat(12,minmax(0,1fr))';
      actions.append(more);
      if(surface){
        colors.hidden=true;
        actions.append(colors);
      }else{
        more.classList.add('word-more-colors-trigger');
        more.setAttribute('aria-haspopup','dialog');
        more.append(element('span','','›'));
        colors.setAttribute('role','dialog');
        colors.setAttribute('aria-label',label);
        colors.addEventListener('keydown',event=>{
          if(event.key==='ArrowLeft'){event.preventDefault();tools.app.popups.close(true)}
        });
        more.addEventListener('keydown',event=>{
          if(event.key==='ArrowRight'){event.preventDefault();more.click()}
        });
      }
    }
    if (surface==='underline') actions.append(button(tools.label(['自动','Automatic']),()=>pick('auto')));
    else if (surface==='cell') actions.append(button(tools.label(['无填充','No fill']),()=>pick(null)));
    else if(!surface)actions.append(button(tools.label(['自动', 'Automatic']), () => pick('auto')),
      button(tools.label(['无色', 'Clear color']), () => pick(null)));
    const label = tools.label(surface==='underline' ? ['自定义下划线颜色','Custom underline color'] :
      surface ? ['自定义底纹颜色','Custom shading color'] : ['自定义字体颜色', 'Custom font color']);
    const custom = input(label, current || '#202126', 'color');
    custom.addEventListener('input', () => preview?.(custom.value));
    custom.addEventListener('change', () => pick(custom.value));
    if(!paint)actions.append(field(label, custom));
    const hexLabel = tools.label(['十六进制颜色', 'Hex color']);
    const hex = input(hexLabel, custom.value);
    hex.maxLength = 7;
    hex.placeholder = '#RRGGBB';
    const validHex = () => /^#?[0-9a-f]{6}$/iu.test(hex.value.trim());
    const hexColor = () => '#' + hex.value.trim().replace(/^#/u, '').toLowerCase();
    const applyHex = button(tools.label(['应用自定义颜色', 'Apply custom color']), () => { if (validHex()) pick(hexColor()) });
    const edit = element('div', 'word-custom-hex');
    edit.append(field(hexLabel, hex), applyHex);
    const updateHex = () => {
      const valid = validHex();
      applyHex.disabled = !valid;
      hex.setAttribute('aria-invalid', String(!valid));
      if (valid) custom.value = hexColor();
      preview?.(valid ? hexColor() : undefined);
    };
    hex.addEventListener('input', updateHex);
    hex.addEventListener('keydown', event => {
      if (event.key !== 'Enter' || event.isComposing || !validHex()) return;
      event.preventDefault();
      event.stopPropagation();
      pick(hexColor());
    });
    if(!paint)actions.append(edit);
    panel.append(actions);
    if (surface!=='cell') {
      const more = button(tools.label(paint&&surface!=='edge'?['其他填充颜色…','More fill colors…']:['更多颜色','More colors']), () => {
        const heading = element('strong','',more.textContent ?? '');
        const previewChip = element('span','word-custom-color-sample');
        previewChip.setAttribute('aria-hidden','true');
        const channels = element('div','word-custom-color-channels');
        const confirm = button(tools.label(['确定','OK']),()=>{if(validHex())pick(hexColor())});
        const cancel = button(tools.label(['取消','Cancel']),()=>tools.app.popups.close());
        const rgb = (['R','G','B'] as const).map(name=>{
          const channel = input(name,'','number');
          channel.min='0'; channel.max='255'; channel.step='1';
          channels.append(field(name,channel));
          return channel;
        });
        const paint = (valid:boolean) => {
          confirm.disabled = !valid;
          previewChip.style.backgroundColor = valid ? hexColor() : 'transparent';
        };
        const syncRgb = () => {
          const valid = validHex();
          rgb.forEach((channel,i)=>{
            channel.value = valid ? String(parseInt(hexColor().slice(1+i*2,3+i*2),16)) : '';
          });
          paint(valid);
        };
        hex.addEventListener('input',syncRgb);
        for (const channel of rgb) {
          channel.addEventListener('input',()=>{
            const valid = rgb.every(item=>item.value && item.validity.valid);
            hex.value = valid ? '#'+rgb.map(item=>item.valueAsNumber.toString(16).padStart(2,'0')).join('') : '';
            updateHex();
            paint(valid);
          });
          channel.addEventListener('keydown',event=>{
            if (event.key!=='Enter' || event.isComposing) return;
            event.preventDefault();
            event.stopPropagation();
            confirm.click();
          });
        }
        panel.classList.add('word-more-colors');
        panel.setAttribute('aria-label',more.textContent ?? '');
        panel.replaceChildren(heading,previewChip,field(hexLabel,hex),channels,confirm,cancel);
        syncRgb();
        hex.focus();
        hex.select();
      });
      more.classList.add('word-more-colors-trigger');
      actions.append(more);
    }
    let sampling=false;
    if(sample)actions.append(textButton(tools.label(['取色器','Eyedropper']),()=>{
      // Keep the text selection until the sampler either commits or cancels.
      sampling=true;
      tools.app.popups.close();
      sample(color=>pick(color),restore);
    },'pipette','word-more-colors-trigger'));
    if(surface==='page' && pageCommands){
      panel.classList.add('word-background-palette');
      panel.append(pageCommands(anchor));
    }
    tools.app.popups.open(anchor.getBoundingClientRect(), panel, true, false, 'bottom', () => { preview?.(); if(!sampling)restore?.() });
  }
  return {option,current,open};
}
