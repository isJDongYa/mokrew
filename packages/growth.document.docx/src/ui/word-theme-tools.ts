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
import { button, element } from '@mokrew/workbench/ui/elements';
import { object, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeField } from '@mokrew/document/ui/office-ribbon';

const colorRoles: readonly (readonly [string, Caption])[] = [
  ['dk1',['深色 1','Dark 1']], ['lt1',['浅色 1','Light 1']], ['dk2',['深色 2','Dark 2']], ['lt2',['浅色 2','Light 2']],
  ['accent1',['强调色 1','Accent 1']], ['accent2',['强调色 2','Accent 2']], ['accent3',['强调色 3','Accent 3']],
  ['accent4',['强调色 4','Accent 4']], ['accent5',['强调色 5','Accent 5']], ['accent6',['强调色 6','Accent 6']],
  ['hlink',['超链接','Hyperlink']], ['folHlink',['已访问链接','Followed hyperlink']],
];
const fontRoles = [
  {key:'latin', id:'latin', model:'latin', major:['标题西文字体','Heading Latin font'], minor:['正文西文字体','Body Latin font']},
  {key:'ea', id:'eastAsia', model:'eastAsia', major:['标题东亚字体','Heading East Asian font'], minor:['正文东亚字体','Body East Asian font']},
  {key:'cs', id:'bidi', model:'complexScript', major:['标题复杂文字字体','Heading complex-script font'], minor:['正文复杂文字字体','Body complex-script font']},
] as const;
const schemes = ['major','minor'] as const;

export function wordThemeTools(tools: WordTools, source: Fields, editable: boolean): HTMLElement[] {
  const model = object(source.themePalette);
  const palette = object(model.palette);
  const colorName = stringValue(model.colorName) || 'mokrew';
  const fontName = stringValue(model.fontName) || 'mokrew';
  const fonts = object(source.themeFonts);
  const colors = colorRoles.map(([id, label]) => ({id,label,type:'color',value:solidColor(palette[id]) || '#000000'}));
  const availableFonts: OfficeField[] = schemes.flatMap(group => fontRoles.map(role => ({
    id:group + '-' + role.id, label:role[group], value:stringValue(object(fonts[group])[role.model]),
  })));
  const presets=[
    {name:['海港','Harbor'],accents:['14637D','D57630','537857','73578F','2F90AF','B64855'],heading:'Cambria',body:'Calibri',east:'宋体',effects:'soft'},
    {name:['山林','Forest'],accents:['266847','B87C22','415B72','6C8D4A','9C4B60','82739B'],heading:'Georgia',body:'Arial',east:'微软雅黑',effects:'raised'},
    {name:['墨蓝','Ink blue'],accents:['28427C','4C8CC3','73529C','36867F','AB6845','C24560'],heading:'Arial',body:'Times New Roman',east:'宋体',effects:'minimal'},
  ] as const;
  const schemesByEffect={
    minimal:{name:['简洁','Minimal'],shading:'none',width:6350},
    soft:{name:['柔和','Soft'],shading:'drop-shadow(1.06pt 1.06pt 1.5pt #0000003D)',width:12700},
    raised:{name:['立体','Raised'],shading:'drop-shadow(2.12pt 2.12pt 2.5pt #00000069)',width:19050},
  } as const;
  const selectedEffect=stringValue(object(model.formats).name);
  type Scope='theme'|'colors'|'fonts'|'effects';
  const gallery=(title:Caption,glyph:string,scope:Scope)=>{
    const choices=editable?presets.map(preset=>{
      const changeColor=scope==='theme'||scope==='colors';
      const changeFont=scope==='theme'||scope==='fonts';
      const changeEffects=scope==='theme'||scope==='effects';
      const colors={dk1:'000000',lt1:'FFFFFF',dk2:'263244',lt2:'E9EDF1',hlink:preset.accents[0],folHlink:preset.accents[3],
        ...Object.fromEntries(preset.accents.map((color,i)=>['accent'+(i+1),color]))};
      const effect=schemesByEffect[preset.effects];
      const command={
        kind:'word.setDocumentTheme' as const,
        ...(changeColor?{colorName:preset.name[1],colors}:{}),
        ...(changeFont?{fontName:preset.name[1],fonts:{major:{latin:preset.heading,ea:preset.east},minor:{latin:preset.body,ea:preset.east}}}:{}),
        ...(changeEffects?{effects:preset.effects}:{}),
      };
      let cleanup:(()=>void)|undefined;
      return {
        ...tools.item(scope==='effects'?effect.name:preset.name,command),
        shortcut:changeFont?preset.heading+' / '+preset.body:undefined,
        checked:(!changeColor||colorName===preset.name[1]&&Object.entries(colors).every(([slot,col])=>stringValue(palette[slot]).toUpperCase()===col)) &&
          (!changeFont||fontName===preset.name[1]&&object(fonts.major).latin===preset.heading&&object(fonts.minor).latin===preset.body&&
            object(fonts.major).eastAsia===preset.east&&object(fonts.minor).eastAsia===preset.east) &&
          (!changeEffects||selectedEffect===effect.name[1]),
        sample:()=>{
          const chip=document.createElement('span');
          Object.assign(chip.style,{display:'inline-flex',alignItems:'center',gap:'1px'});
          if(changeColor)for(const color of preset.accents) {
            const swatch=document.createElement('span');
            Object.assign(swatch.style,{width:'9px',height:'18px',backgroundColor:'#'+color});
            chip.append(swatch);
          }
          if(changeFont){
            const type=document.createElement('span');
            type.style.fontFamily=preset.heading+', '+preset.east;
            type.style.marginInlineStart='4px';
            type.textContent='Aa 文';chip.append(type);
          }
          if(changeEffects){
            const square=document.createElement('span');
            Object.assign(square.style,{width:'16px',height:'14px',marginInline:'5px',backgroundColor:'#'+(changeColor?preset.accents[0]:'6793C5'),
              border:effect.width/12700+'pt solid currentColor',filter:effect.shading});
            chip.append(square);
          }
          return chip;
        },
        preview:(show:boolean)=>{
          cleanup?.();cleanup=undefined;
          const host=trigger.closest<HTMLElement>('.document-pane');
          if(!show||!host)return;
          // Only the current paper's theme-bound runs and shapes are previewed.
          // The style sheet never touches a text node, selection or document draft.
          const token=scope+'-'+preset.effects;
          const target='.document-pane[data-word-theme-preview="'+token+'"] .document-body:not(.office-print-measure) ';
          const rules:string[]=[];
          if(changeColor)for(const [slot,value] of Object.entries(colors))
            rules.push(target+'[data-word-theme-ink="'+slot+'"]{color:#'+value+'!important}');
          if(changeFont)for(const [role,face] of [['major',preset.heading],['minor',preset.body],['east',preset.east]])
            rules.push(target+'[data-word-theme-face="'+role+'"]{font-family:"'+face+'"!important}');
          if(changeEffects)rules.push(target+'[data-word-theme-effect]{filter:'+effect.shading+'!important}');
          const sheet=document.createElement('style');
          sheet.textContent=rules.join('\n');
          host.dataset.wordThemePreview=token;
          host.append(sheet);
          cleanup=()=>{
            sheet.remove();
            if(host.dataset.wordThemePreview===token)delete host.dataset.wordThemePreview;
          };
        },
      };
    }):[];
    const family=object(model.family), old=stringValue(model.obsoleteId);
    const details=scope==='theme' && (family.id || old) ? [{
      label:tools.label(['主题信息','Theme information']),
      run:()=>{
        const panel=element('section','menu');
        const title=tools.label(['主题信息','Theme information']);
        panel.setAttribute('role','dialog');
        panel.setAttribute('aria-label',title);
        Object.assign(panel.style,{padding:'14px',maxWidth:'min(430px, 95vw)',overflowWrap:'anywhere'});
        const list=element('dl');
        const row=(label:Caption,value:unknown)=>{
          if (typeof value!=='string') return;
          const key=element('dt','',tools.label(label));
          key.style.fontWeight='600';
          const entry=element('dd','',value);
          entry.style.margin='2px 0 8px';
          entry.style.userSelect='text';
          list.append(key,entry);
        };
        row(['主题系列','Theme family'],family.name);
        row(['系列标识','Family ID'],family.id);
        row(['变体标识','Variant ID'],family.variantId);
        row(['颜色方案','Color scheme'],model.colorName);
        row(['字体方案','Font scheme'],model.fontName);
        if (old) row(['旧主题标识','Obsolete theme ID'],old);
        const close=button(tools.label(['关闭','Close']),()=>tools.app.popups.close(),'x');
        panel.append(element('strong','',title),list,close);
        tools.app.popups.open(trigger.getBoundingClientRect(),panel);
        close.focus();
      },
    }] : [];
    const remove=scope==='theme' && editable && old ? [
      tools.item(['移除旧主题标识','Remove obsolete theme ID'],{kind:'word.setDocumentTheme',removeObsoleteId:old}),
    ] : [];
    const trigger:HTMLButtonElement=tools.menu(title,glyph,[...choices,...details,...remove]);
    return trigger;
  };
  return [
    gallery(['文档主题','Document theme'],'palette','theme'),
    gallery(['主题配色','Color schemes'],'palette','colors'),
    gallery(['主题字体方案','Font schemes'],'type','fonts'),
    gallery(['主题效果','Theme effects'],'sparkles','effects'),
    tools.form(['主题颜色','Theme colors'],'palette',[
      {id:'scheme',label:['颜色方案名称','Color scheme name'],value:colorName},
      ...colors,
    ],editable ? values => ({
      kind:'word.setDocumentTheme',
      ...(values.scheme !== colorName ? {colorName:values.scheme} : {}),
      colors:Object.fromEntries(colors.filter(color => values[color.id]?.toUpperCase() !== color.value.toUpperCase())
        .flatMap(({id})=>typeof values[id]==='string'?[[id,values[id]]]:[])),
    }) : undefined),
    tools.form(['主题字体','Theme fonts'],'type',[
      {id:'scheme',label:['字体方案名称','Font scheme name'],value:fontName},
      ...availableFonts,
    ],editable ? values => ({
      kind:'word.setDocumentTheme', ...(values.scheme !== fontName ? {fontName:values.scheme} : {}),
      fonts:Object.fromEntries(schemes.flatMap(group => {
        const changes=fontRoles.flatMap(role => {
          const input=values[group+'-'+role.id]?.trim() ?? '';
          return input === stringValue(object(fonts[group])[role.model]) ? [] : [[role.key,input] as const];
        });
        return changes.length ? [[group,Object.fromEntries(changes)]] : [];
      })),
    }) : undefined),
  ];
}
