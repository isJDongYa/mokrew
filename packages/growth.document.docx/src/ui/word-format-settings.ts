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
import { isGenericOfficeFont, officeFontAvailable } from '@mokrew/document/ui/office-typography';
import { glyphDefaults } from '@mokrew/document/drawing/glyph-defaults';
import { wordLigatures } from '@mokrew/docx-shared/open-type';
import { wordTextIndent } from './word/render/word-paragraph-width.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { attachWordFontFields } from './word-font-fields.js';
import { optionalField, itemAt, type Fields, numeric, object, records, stringValue, solidColor } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { type Field, type Page, type WordSettingsSwitch, changes, flag, openWordSettings, opt, unit, wordLauncher } from './word-settings.js';
import { paintWordEmphasis, paintWordRunFonts, wordFontReplacement } from './word-typography.js';
import { wordSizeValue } from './word-font-combo.js';
import { decorateWordRun, quickUnderlines } from './word-run-decoration.js';
import { lastWordFormat, type wordRunFormatting } from './word-format-controls.js';
import type { WordWorkbench } from './word-workbench.js';

function fontSamples(selection:ReturnType<typeof wordRunFormatting>, sample:string) {
  const trimmed=sample.trim();
  if (!trimmed) return [{text:'字体预览  AaBb  123',format:selection.format}];
  // Preserve partial first/last runs and paragraph separators in the selection preview.
  const start=sample.indexOf(trimmed);
  const end=start+Array.from(trimmed.slice(0,180)).slice(0,90).join('').length;
  const samples:{text:string;format:Fields}[]=[];
  let offset=0, prior='';
  for (const {paragraphId,text,format} of selection.selectedRuns()) {
    const piece=prior && prior!==paragraphId ? ' '+text : text;
    const value=piece.slice(Math.max(0,start-offset),end-offset);
    if (value) samples.push({text:value,format});
    offset+=piece.length;
    if (offset>=end) break;
    prior=paragraphId;
  }
  return samples;
}

export function wordFontSettings(view:WordWorkbench, selection:ReturnType<typeof wordRunFormatting>, sample:string, word:Fields) {
  const {tools} = view;
  const {format,uniform,canFormat,patch} = selection;
  const currentLigatures=object(format.openType).ligatures;
  const uniformLigatures=selection.formats.every(item=>object(item.openType).ligatures===currentLigatures);
  const enabledLigatures=object(object(word.settings).officeSettings).enableOpenTypeFeatures===true;
  const names:Record<string,Caption>={
    liga:['标准','Standard'],clig:['上下文','Contextual'],hlig:['历史','Historical'],dlig:['特殊','Discretionary'],
  };
  const ligatures=wordLigatures.map(({value,features})=>{
    const name:Caption=value==='none'?['无','None']:value==='all'?['全部','All']:
      [features.map(tag=>names[tag]?.[0] ?? tag).join('、'),features.map(tag=>names[tag]?.[1] ?? tag).join(', ')];
    return [value,name] as const;
  });
  const read = (key:string, fallback?:unknown) => uniform(key) ? format[key] ?? fallback : undefined;
  const toggle = (key:string,title:Caption) => flag(key,title,read(key,false));
  function exclusive(key:string, title:Caption, other:string, value:unknown):Field {
    return { ...flag(key,title,value), link:d=>d[key]==='true' ? {[other]:'false'} : {} };
  }
  const state=(key:string, choice:string)=>uniform(key) ? format[key]===choice : undefined;
  const marks = opt(['none','无','None'],['dot','点','Dot'],['comma','逗号','Comma'],['circle','圆圈','Circle'],['underDot','下点','Under dot']);
  const lines = [...opt(['none','无','None']), ...quickUnderlines, ...opt(
    ['words','只为单词加下划线','Words only'],['dashLong','长虚线','Long dash'],
    ['dottedHeavy','粗点线','Heavy dotted'],['dashedHeavy','粗虚线','Heavy dashed'],
    ['dashLongHeavy','粗长虚线','Heavy long dash'],['dashDotHeavy','粗点划线','Heavy dot dash'],
    ['dashDotDotHeavy','粗双点划线','Heavy dot dot dash'],['wavyHeavy','粗波浪线','Heavy wave'],
    ['wavyDouble','双波浪线','Double wave'])];
  const title:Caption = ['字体设置','Font settings'];
  const initialSpacing = read('characterSpacing',0);
  const spacing = (d:Record<string,string>) => d.spacingMode === 'standard' ? 0 :
    Number(d.characterSpacing || 0) * (d.spacingMode === 'condensed' ? -1 : 1);
  function open(anchor:HTMLElement, showSpacing=false, effectsOnly=false, focusLine=false) {
    const restore = view.holdWordColorTarget?.();
    const samples=fontSamples(selection,sample);
    const ink:{color?:string;themeColor?:string;underlineColor?:string}={
      ...optionalField('color', uniform('color')&&!solidColor(format.color)?'auto':undefined),
      ...optionalField('underlineColor', uniform('underlineColor')&&!solidColor(format.underlineColor)?'auto':undefined),
      ...optionalField('themeColor', stringValue(read('themeColor')) || undefined),
    };
    const defaultStyles=records(word.styles).filter(s=>s.default===true&&s.type==='paragraph');
    const defaultStyle=defaultStyles.length===1?defaultStyles[0]:undefined;
    const defaultKeys=['asciiFont','eastAsiaFont','complexScriptFont','face','complexFace','fontSize','complexScriptFontSize'];
    let useDefault=false;
    let reset:HTMLButtonElement|undefined;
    let lineChoice:{underlineStyle:string;underlineColor:string|undefined}|undefined;
    const typography=view.wordTypography;
    // Previewing a face must not add it to the document's used-font list.
    const previewFonts = typography && { ...typography, used:new Set<string>() };
    const availability=typography?.availability ?? new Map<string,boolean>();
    const typefaces=opt(['normal','常规','Regular'],['italic','倾斜','Italic'],['bold','加粗','Bold'],['both','加粗 倾斜','Bold italic']);
    const face=(bold:string,italic:string)=>uniform(bold)&&uniform(italic)
      ? format[bold] ? (format[italic]?'both':'bold') : (format[italic]?'italic':'normal') : undefined;
    const outline = object(read('glyphOutline'));
    const fillPaint=object(read('glyphFill'));
    const fillColor = solidColor(fillPaint.color??read('glyphFill'));
    const outlineColor = solidColor(outline.color);
    const glyphFields:Field[]=[];
    const effectDraft=(d:Record<string,string>,key:string)=>{
      if(key!=='glyphGlow' && key!=='glyphShadow' && key!=='glyphReflection')return false;
      if (d[key]!=='true') return false;
      return Object.fromEntries(Object.keys(glyphDefaults[key]).map(prop=>{
        const value=d[key+'.'+prop];
        return [prop,prop==='color' ? value : prop==='alpha'||prop==='extent' ? Number(value)/100 : Number(value)];
      }));
    };
    const properties:Record<string,Caption>={
      color:['颜色','Color'],radius:['半径（磅）','Radius (pt)'],direction:['方向（度）','Direction (degrees)'],
      distance:['距离（磅）','Distance (pt)'],blur:['模糊（磅）','Blur (pt)'],alpha:['不透明度（%）','Opacity (%)'],extent:['长度（%）','Length (%)'],
    };
    for (const [key,zh,en] of [['glyphShadow','阴影','Shadow'],['glyphReflection','倒影','Reflection'],['glyphGlow','发光','Glow']] as const) {
      const current=read(key);
      glyphFields.push(flag(key,[zh,en],uniform(key)?!!current:undefined));
      for (const [prop,defaultValue] of Object.entries<string | number>(glyphDefaults[key])) {
        const name=properties[prop];
        if (!name) continue;
        const title:Caption=[zh+name[0],en+' '+name[1].toLowerCase()];
        const value=object(current)[prop]??defaultValue;
        const percent=prop==='alpha'||prop==='extent';
        const field=prop==='color'?{key:key+'.'+prop,title,value,type:'color' as const}:
          unit(key+'.'+prop,title,percent?Number((Number(value)*100).toFixed(3)):value,0,percent?100:prop==='direction'?359.9999:1584);
        glyphFields.push({...field,visible:d=>d[key]==='true'});
      }
    }
    const effects:Field[]=[
      {key:'fillMode',title:['文本填充','Text fill'], value:!uniform('glyphFill')?'':fillPaint.endColor?'gradient':read('glyphFill')==='none'?'none':fillColor?'solid':'auto',
        options:opt(['auto','跟随文字颜色','Use font color'],['none','无填充','No fill'],['solid','纯色填充','Solid fill'],['gradient','渐变填充','Gradient fill'])},
      {key:'fillColor',title:['填充颜色','Fill color'],type:'color',value:fillColor||solidColor(read('color'))||'#000000',disabled:d=>!['solid','gradient'].includes(d.fillMode ?? '')},
      {key:'fillEnd',title:['填充终止色','End color'],type:'color',value:solidColor(fillPaint.endColor)||'#459BD6',visible:d=>d.fillMode==='gradient'},
      {...unit('fillAngle',['渐变方向（度）','Gradient direction (degrees)'],fillPaint.angle??90,0,359.9999),visible:d=>d.fillMode==='gradient'},
      {...unit('fillAlpha',['填充透明度（%）','Fill transparency (%)'],fillPaint.transparency??0,0,100),disabled:d=>!['solid','gradient'].includes(d.fillMode ?? '')},
      {key:'outlineMode',title:['文本轮廓','Text outline'],value:!uniform('glyphOutline')?'':outline.endColor?'gradient':outlineColor?'solid':'none',
        options:opt(['none','无线条','No line'],['solid','实线','Solid line'],['gradient','渐变线','Gradient line'])},
      {key:'outlineColor',title:['轮廓颜色','Outline color'],type:'color',value:outlineColor||'#000000',disabled:d=>d.outlineMode==='none'},
      {key:'outlineEnd',title:['轮廓终止色','Outline end color'],type:'color',value:solidColor(outline.endColor)||'#235387',visible:d=>d.outlineMode==='gradient'},
      {...unit('outlineAlpha',['轮廓透明度（%）','Line transparency (%)'],outline.transparency??0,0,100),disabled:d=>d.outlineMode==='none'},
      ...glyphFields,toggle('glyphDepth',['三维格式','3D format']),
      {...unit('outlineWidth',['轮廓宽度（磅）','Outline width (pt)'],outline.width??0.75,0.05,1584),disabled:d=>d.outlineMode==='none'},
    ];
    const effectTitle:Caption=['设置文本效果格式','Format text effects'];
    const effectPages=(fields:Field[]):Page[]=>[
      {name:['填充与轮廓','Fill and outline'],fields:fields.filter(f=>!f.key.startsWith('glyph'))},
      {name:['效果','Effects'],fields:fields.filter(f=>f.key.startsWith('glyph'))},
    ];
    const dialog=openWordSettings(tools,anchor,effectsOnly?effectTitle:title,effectsOnly?effectPages(effects):[
      {name:['字体','Font'],fields:[
        {key:'eastAsiaFont',title:['中文字体','East Asian'],value:read('eastAsiaFont',read('fontFamily'))},
        {key:'asciiFont',title:['西文字体','Latin'],value:read('asciiFont',read('fontFamily'))},
        {key:'face',title:['字形','Font style'],value:face('bold','italic'),options:typefaces},
        {key:'fontSize',title:['字号','Font size'],value:read('fontSize')},
        {key:'complexScriptFont',title:['复杂文种','Complex script'],value:read('complexScriptFont')},
        {key:'complexFace',title:['复杂文种字形','Complex script style'],value:face('complexBold','complexItalic'),options:typefaces},
        {key:'complexScriptFontSize',title:['复杂文种字号','Complex script size'],value:read('complexScriptFontSize',read('fontSize'))},
        {key:'color',title:['字体颜色','Font color'],type:'color',explicit:true,value:solidColor(read('color')) || '#202126'},
        {key:'underlineStyle',title:['下划线线型','Underline'],value:read('underlineStyle','none'),options:lines},
        {key:'underlineColor',title:['下划线颜色','Underline color'],type:'color',explicit:true,value:solidColor(read('underlineColor')) || '#000000',
          disabled:d=>!d.underlineStyle || d.underlineStyle==='none'},
        {key:'emphasis',title:['着重号','Emphasis'],value:read('emphasis','none'),options:marks},
        exclusive('allCaps',['全部大写字母','All caps'],'smallCaps',state('capitalization','uppercase')),
        exclusive('strike',['删除线','Strikethrough'],'doubleStrike',uniform('strike')&&uniform('doubleStrike')?!!format.strike&&!format.doubleStrike:undefined),
        exclusive('smallCaps',['小型大写字母','Small caps'],'allCaps',state('capitalization','small-caps')),
        exclusive('doubleStrike',['双删除线','Double strikethrough'],'strike',read('doubleStrike',false)),
        exclusive('superscript',['上标','Superscript'],'subscript',state('verticalAlign','superscript')),
        toggle('hidden',['隐藏文字','Hidden']),
        exclusive('subscript',['下标','Subscript'],'superscript',state('verticalAlign','subscript')),
      ],options:{name:['文本效果…','Text effects…'],title:effectTitle,fields:effects,pages:effectPages,footer:true}},
      {name:['字符间距','Character spacing'],initial:showSpacing,fields:[
        unit('scaling',['缩放（%）','Scale (%)'],read('scaling',100),1,600),
        {key:'spacingMode',title:['间距','Spacing'],value:initialSpacing === undefined ? undefined :
          Number(initialSpacing) < 0 ? 'condensed' : Number(initialSpacing) > 0 ? 'expanded' : 'standard',
          options:opt(['standard','标准','Normal'],['expanded','加宽','Expanded'],['condensed','紧缩','Condensed'])},
        {...unit('characterSpacing',['字距（磅）','By (pt)'],Math.abs(Number(initialSpacing)) || 1,0.05),
          disabled:d=>!d.spacingMode || d.spacingMode==='standard'},
        unit('position',['提升或降低（磅）','Raise or lower (pt)'],read('position',0),-1584),
        {key:'ligatures',title:enabledLigatures?['连字','Ligatures']:['连字（文档未启用）','Ligatures (disabled in this document)'],
          options:ligatures,value:uniformLigatures?currentLigatures??'none':undefined,disabled:()=>!enabledLigatures},
        flag('kernEnabled',['为字体调整字间距','Kerning for fonts'],uniform('kerning')?numeric(format.kerning)>0:undefined),
        {...unit('kerning',['起始字号（磅）','Points and above'],numeric(format.kerning)||12,1,400),disabled:d=>d.kernEnabled!=='true'},
        flag('snapToGrid',['如果定义了文档网格，则对齐网格','Snap to document grid'],read('snapToGrid',true)),
      ]},
    ],(d,dirty)=>{
      const updates:Fields = {};
      for (const key of dirty) {
        if(useDefault&&!defaultKeys.includes(key))continue;
        const v = d[key];
        if (v === undefined) continue;
        if(key==='color'){
          updates.color=ink.color??v;
          updates.themeColor=ink.themeColor??null;
        } else if(key==='underlineColor'){
          updates.underlineColor=ink.underlineColor??v;
        } else if (key === 'fontSize' || key === 'complexScriptFontSize') {
          const size = wordSizeValue(v);
          if (!size) throw new Error(tools.label(['请输入中文字号或 1–1638 磅。','Use a Chinese size name or 1–1638 pt.']));
          updates[key] = size;
        } else if(key==='face'||key==='complexFace') {
          updates[key==='face'?'bold':'complexBold']=v==='bold'||v==='both';
          updates[key==='face'?'italic':'complexItalic']=v==='italic'||v==='both';
        } else if(key==='kernEnabled'||key==='kerning') {
          updates.kerning=d.kernEnabled==='true'?Number(d.kerning):0;
        } else if (key==='allCaps' || key==='smallCaps') {
          updates.capitalization=d.allCaps==='true'?'uppercase':d.smallCaps==='true'?'small-caps':'none';
        } else if(key==='superscript'||key==='subscript') {
          updates.verticalAlign=d.superscript==='true'?'superscript':d.subscript==='true'?'subscript':'baseline';
        } else if(key==='strike'||key==='doubleStrike') {
          updates.strike=d.strike==='true';
          updates.doubleStrike=d.doubleStrike==='true';
        } else if(key.startsWith('fill')) {
          updates.glyphFill=d.fillMode==='gradient'||d.fillMode==='solid'&&Number(d.fillAlpha)
            ?{color:d.fillColor,...(d.fillMode==='gradient'?{endColor:d.fillEnd,angle:Number(d.fillAngle)}:{}),transparency:Number(d.fillAlpha)}
            :d.fillMode==='solid'?d.fillColor:d.fillMode==='none'?'none':null;
        } else if(key.startsWith('outline')) {
          updates.glyphOutline=d.outlineMode==='none'?'none':{color:d.outlineColor,width:Number(d.outlineWidth),
            ...(d.outlineMode==='gradient'?{endColor:d.outlineEnd}:{}),...(Number(d.outlineAlpha)?{transparency:Number(d.outlineAlpha)}:{})};
        } else if(key.startsWith('glyph')) {
          const parent=itemAt(key.split('.'), 0);
          updates[parent]=parent==='glyphDepth'?v==='true':effectDraft(d,parent);
        } else if (['snapToGrid','hidden'].includes(key)) updates[key] = v === 'true';
        else if (key === 'characterSpacing' || key === 'spacingMode') updates.characterSpacing = spacing(d);
        else if (key === 'scaling' || key === 'position') updates[key] = Number(v);
        else if (v.trim()) updates[key] = v.trim();
      }
      // The toolbar changes both script groups together. Here their controls are independent.
      if (!Object.keys(updates).length) return;
      if(useDefault&&defaultStyle)return {kind:'word.updateStyle' as const,styleId:stringValue(defaultStyle.id),runFormat:updates};
      lineChoice=(dirty.has('underlineStyle') || dirty.has('underlineColor')) && d.underlineStyle && d.underlineStyle!=='none'
        ? {underlineStyle:d.underlineStyle,underlineColor:dirty.has('underlineColor') ? ink.underlineColor??d.underlineColor : stringValue(read('underlineColor')) || undefined}
        : undefined;
      const keepSize=dirty.has('fontSize') && !dirty.has('complexScriptFontSize');
      const keepFace=dirty.has('face') && !dirty.has('complexFace');
      const preserve=(run:Fields) => {
        const size=run.complexScriptFontSize ?? run.fontSize;
        return { ...updates,
          ...(keepSize && typeof size==='number' ? {complexScriptFontSize:size} : {}),
          ...(keepFace ? {complexBold:!!run.complexBold,complexItalic:!!run.complexItalic} : {}),
        };
      };
      if (keepSize && !d.complexScriptFontSize || keepFace && !d.complexFace) {
        const commands=Array.from(selection.selectedRuns(),({paragraphId,startOffset,endOffset,format})=>
          ({kind:'word.setRunFormat' as const,paragraphId,startOffset,endOffset,format:preserve(format)}));
        if (commands.length) return changes(commands);
      }
      return patch(preserve(format));
    },(preview,d,dirty)=>{
      preview.classList.add('word-font-sample');
      if(reset)reset.disabled=!defaultStyle||!defaultKeys.some(k=>dirty.has(k)&&!!d[k]?.trim());
      preview.replaceChildren();
      previewFonts?.used.clear();
      for (const {text,format:run} of samples) {
        const node = document.createElement('span');
        preview.append(node);
        node.textContent=text;
        const line = d.underlineStyle || stringValue(run.underlineStyle);
        const bold=d.face ? d.face==='bold'||d.face==='both' : run.bold;
        const italic=d.face ? d.face==='italic'||d.face==='both' : run.italic;
        const baseline = d.subscript==='true' ? 4 : d.superscript==='true' ? -6 : 0;
        const fontSize = wordSizeValue(d.fontSize ?? '') ?? (numeric(run.fontSize)||12);
        const size = Math.min(34,fontSize);
        paintWordEmphasis(node,d.emphasis);
        Object.assign(node.style,{
          fontWeight:bold?'700':'400', fontStyle:italic?'italic':'normal',
          textTransform:d.allCaps==='true'?'uppercase':'none',fontVariantCaps:d.smallCaps==='true'?'small-caps':'normal',
          webkitTextFillColor:d.fillMode==='solid'?d.fillColor:d.fillMode==='none'?'transparent':'currentColor',
          webkitTextStroke:d.outlineMode==='solid'?d.outlineWidth+'pt '+d.outlineColor:'0 transparent',
          color:dirty.has('color')?(ink.color==='auto'?'var(--word-paper-ink,#202126)':ink.color??d.color):solidColor(run.color)||'var(--word-paper-ink,#202126)',
          fontSize:size * (baseline ? .75 : 1)+'pt',
          letterSpacing:spacing(d)+'pt', opacity:d.hidden==='true'?'.45':'1',
          transform:'translateY('+Math.max(-15,Math.min(15,baseline-Number(d.position || 0)))+'pt) scaleX('+Math.max(.01,Math.min(6,Number(d.scaling)/100||1))+')',
        });
        // Match paper shaping, including embedded faces. A CSS fallback list
        // alone picks the first installed face that contains the glyph.
        paintWordRunFonts(node,{
          openType:dirty.has('ligatures')?{ligatures:d.ligatures}:run.openType,openTypeEnabled:enabledLigatures,
          fontSize,kerning:dirty.has('kerning')||dirty.has('kernEnabled')
            ? d.kernEnabled==='true' ? Number(d.kerning) : 0 : run.kerning,
          fontFamily:d.asciiFont || run.fontFamily || d.eastAsiaFont || d.complexScriptFont,
          asciiFont:d.asciiFont || run.asciiFont, highAnsiFont:dirty.has('asciiFont')?d.asciiFont:run.highAnsiFont || d.asciiFont,
          eastAsiaFont:d.eastAsiaFont || run.eastAsiaFont, complexScriptFont:d.complexScriptFont || run.complexScriptFont,
          complexScriptFontSize:Math.min(34,wordSizeValue(d.complexScriptFontSize ?? '') ?? (numeric(run.complexScriptFontSize)||size)) * (baseline ? .75 : 1),
          complexBold:d.complexFace ? d.complexFace==='bold'||d.complexFace==='both' : run.complexBold,
          complexItalic:d.complexFace ? d.complexFace==='italic'||d.complexFace==='both' : run.complexItalic,
          language:run.language, eastAsiaLanguage:run.eastAsiaLanguage, bidiLanguage:run.bidiLanguage, fontHint:run.fontHint,
          complexScript:run.complexScript, rightToLeft:run.rightToLeft,
        },previewFonts);
        const lineInk=dirty.has('underlineColor') ? (ink.underlineColor==='auto'?'':ink.underlineColor??d.underlineColor) : solidColor(run.underlineColor);
        decorateWordRun(node,line && line!=='none'?{style:line,color:lineInk||''}:undefined,
          d.strike==='true',d.doubleStrike==='true');
        paintGlyphEffects(node,{
          glyphFill:!d.fillMode?run.glyphFill:d.fillMode==='solid'||d.fillMode==='gradient'?{color:d.fillColor,...(d.fillMode==='gradient'?{endColor:d.fillEnd,angle:Number(d.fillAngle)}:{}),transparency:Number(d.fillAlpha)}:d.fillMode,
          glyphOutline:!d.outlineMode?run.glyphOutline:{color:d.outlineColor,width:d.outlineMode==='none'?0:Number(d.outlineWidth),transparency:Number(d.outlineAlpha),
            ...(d.outlineMode==='gradient'?{endColor:d.outlineEnd}:{})},
          ...Object.fromEntries(Object.keys(glyphDefaults).map(key=>
            [key,d[key]?effectDraft(d,key):run[key]])),
          glyphDepth:d.glyphDepth?d.glyphDepth==='true':run.glyphDepth,
        },true);
      }
      const names=[d.eastAsiaFont,d.asciiFont,d.complexScriptFont,...(previewFonts?.used ?? [])];
      const missing=[...new Set(names.map(v=>v?.trim()).filter((name):name is string=>
        !!name && !typography?.embedded.has(name.toLowerCase()) && !officeFontAvailable(name,availability)))];
      let hint=preview.nextElementSibling;
      if(!hint?.matches('.word-font-availability')) {
        hint=document.createElement('small');
        hint.className='word-font-availability';
        hint.setAttribute('role','status');
        preview.after(hint);
      }
      hint.textContent=missing.length ? tools.label(['尚未安装此字体，打印时将采用最相近的有效字体。','These fonts are unavailable. Printing will use the closest available font. '])+
        missing.map(name=>{
          const substitute=wordFontReplacement(name,previewFonts);
          const label=isGenericOfficeFont(substitute) ? tools.label(['系统回退字体','System fallback']) : substitute;
          return name+' → '+label;
        }).join('、') : '';
      hint.toggleAttribute('hidden',!missing.length);
    },restore,()=>{ if(lineChoice) Object.assign(lastWordFormat(tools),lineChoice) });
    if(effectsOnly)return;
    const page=dialog.querySelector('.word-settings-page');
    if(!page)return;
    const columns=document.createElement('div');
    columns.className='word-font-choices';
    for (const name of ['eastAsiaFont','asciiFont','face','fontSize','complexScriptFont','complexFace','complexScriptFontSize']) {
      const label=page.querySelector('[name="'+name+'"]')?.closest('label');
      if(label)columns.append(label);
    }
    page.prepend(columns);
    dialog.classList.add('word-font-dialog');
    const move=(parent:HTMLElement,keys:string[])=>{
      for(const name of keys) {
        const label=page.querySelector('[name="'+name+'"]')?.closest('label');
        if(label)parent.append(label);
      }
    };
    const common=element('div','word-font-common');
    const checkboxes=element('div','word-font-checkboxes');
    move(common,['color','underlineStyle','underlineColor','emphasis']);
    move(checkboxes,['strike','smallCaps','doubleStrike','allCaps','superscript','hidden','subscript']);
    const section=(title:Caption)=>element('strong','word-font-heading',tools.label(title));
    columns.append(section(['复杂文种','Complex script']));
    page.append(section(['所有文字','All text']),common,section(['效果','Effects']),checkboxes);
    const preview=dialog.querySelector<HTMLElement>('.word-font-sample');
    preview?.before(section(['预览','Preview']));
    attachWordFontFields(dialog,tools,word,typography,ink);
    reset = button(tools.label(['默认…','Default…']),()=>{
      if(!defaultStyle)return;
      const prompt=element('dialog','word-font-default');
      const name=tools.label(['默认字体','Default font']);
      prompt.setAttribute('aria-label',name);
      const cancel=button(tools.label(['取消','Cancel']),()=>prompt.close());
      const apply=button(tools.label(['仅此文档','This document only']),()=>{
        prompt.close();
        useDefault=true;
        try{dialog.querySelector('form')?.requestSubmit()}finally{useDefault=false}
      },undefined,'primary-button');
      const text=tools.label([
        '将改动的字体、字形和字号应用到本文档的默认段落样式。此操作会影响继承该样式的文字，其他文档和模板保持原样。',
        'Apply the edited font families, faces and sizes to this document’s default paragraph style. Text inheriting the style will change. Other documents and templates will stay as they are.',
      ]);
      const footer=element('div','word-settings-footer');
      footer.append(cancel,apply);
      prompt.append(element('h2','',name),element('p','',text),footer);
      prompt.addEventListener('close',()=>prompt.remove(),{once:true});
      dialog.append(prompt);
      prompt.showModal();
      cancel.focus();
    });
    reset.disabled=true;
    reset.title=tools.label(defaultStyle?['更改字体、字形或字号后可设为本文档默认值','Change a font, face or size to set this document’s default']:
      ['本文档没有唯一的默认段落样式','This document has no unique default paragraph style']);
    dialog.querySelector('.word-settings-footer')?.prepend(reset);
    if (focusLine) dialog.querySelector<HTMLSelectElement>('select[name=underlineStyle]')?.focus();
    else if (!showSpacing) {
      const face=dialog.querySelector<HTMLInputElement>('input[name=eastAsiaFont]');
      face?.focus({preventScroll:true});
      face?.select();
    }
  }
  const launcher=wordLauncher(tools,title,anchor=>open(anchor),canFormat);
  return {launcher,spacing:()=>open(launcher,true),effects:(anchor:HTMLElement)=>open(anchor,false,true),
    underline:(anchor:HTMLElement)=>open(anchor,false,false,true)};

}

// Keep the fields and their event handlers owned by openWordSettings. The
// paragraph page groups each number next to its unit, in reading order.
function arrangeParagraphSettings(dialog:HTMLDialogElement,tools:WordTools) {
  const panel=dialog.querySelector<HTMLElement>('.word-settings-page');
  if(!panel)return;
  const field=(key:string)=>panel.querySelector<HTMLInputElement>('[name="'+key+'"]');
  const row=(key:string)=>{
    const label=field(key)?.closest('label');
    if(!label)throw new Error('缺少段落设置项 '+key);
    return label;
  };
  const amount=field('amount');
  if(amount)amount.placeholder='';
  const section=(label:Caption)=>{
    const group=document.createElement('fieldset'),legend=document.createElement('legend');
    legend.textContent=tools.label(label);
    group.append(legend);
    return group;
  };
  function measure(key:string,unit=key+'Unit') {
    const pair=document.createElement('div');
    pair.className='word-paragraph-measure';
    pair.append(row(key),row(unit));
    return pair;
  }
  const general=section(['常规','General']),indent=section(['缩进','Indentation']),spacing=section(['间距','Spacing']);
  const direction=document.createElement('div'),heading=document.createElement('span');
  heading.textContent=tools.label(['方向','Direction']);
  direction.className='word-paragraph-direction';
  direction.setAttribute('role','radiogroup');
  direction.setAttribute('aria-label',heading.textContent);
  const check=field('bidi');
  if(!check)return;
  row('bidi').hidden=true;
  direction.append(heading,row('bidi'));
  for(const rtl of [true,false]) {
    const label=document.createElement('label'),radio=document.createElement('input');
    radio.name='paragraphDirection';
    radio.type='radio';
    radio.value=rtl?'rtl':'ltr';
    radio.checked=!check.indeterminate && check.checked===rtl;
    radio.addEventListener('change',()=>{
      if (!radio.checked) return;
      check.indeterminate=false;
      check.checked=rtl;
      check.dispatchEvent(new Event('change',{bubbles:true}));
    });
    label.append(radio,tools.label(rtl?['从右向左','Right to left']:['从左向右','Left to right']));
    direction.append(label);
  }
  general.append(row('alignment'),row('outlineLevel'),direction);
  indent.append(measure('leftIndent'),row('special'),measure('rightIndent'),measure('amount','indentUnit'),row('adjustRightIndent'));
  spacing.append(measure('spaceBefore'),row('lineRule'),measure('spaceAfter'),row('lineSpacing'),row('snapToGrid'));
  panel.append(general,indent,spacing);
  const preview=dialog.querySelector<HTMLElement>('.word-settings-preview');
  const label=document.createElement('strong');
  label.className='word-paragraph-preview-label';
  label.textContent=tools.label(['预览','Preview']);
  preview?.before(label);
  const trigger=dialog.querySelector<HTMLElement>('.word-settings-footer [data-word-settings-page="2"]');
  if(trigger)trigger.textContent=tools.label(['制表位…','Tabs…']);
  dialog.classList.add('word-paragraph-settings');
}

export function wordParagraphSettings(view:WordWorkbench, paragraphs:Fields[],
  pairedView?:ReturnType<typeof import('./word-paired-view.js').createWordPairedView>) {
  const {tools} = view;
  const title:Caption = ['段落设置','Paragraph settings'];
  const apply = (changes:Fields)=>{
    const commands=paragraphs.map(block=>{
      const patch={...changes};
      for (const key of ['leftIndent','leftChars','rightIndent','rightChars']) delete patch[key];
      for (const side of ['left','right']) {
        if (!(side+'Indent' in changes)) continue;
        const source=object(block.paragraphFormat);
        const indent=wordTextIndent({...source,bidi:changes.bidi??source.bidi},side==='left');
        patch[indent.points]=changes[side+'Indent'];
        patch[indent.chars]=changes[side+'Chars'];
      }
      return {kind:'word.setParagraphFormat' as const,paragraphId:stringValue(block.id),paragraphFormat:patch};
    });
    return commands.length>1?{kind:'document.batch' as const,commands}:commands[0];
  };
  const first = paragraphs[0];
  const props = paragraphs.map(p=>object(p.paragraphFormat));
  const read = (key:string,fallback?:unknown) => props.every(p=>p[key]===props[0]?.[key]) ? props[0]?.[key] ?? fallback : undefined;
  const size = numeric(records(first?.runs)[0]?.fontSize) || 11;
  const checks:[string,Caption][] = [
    ['widowControl',['孤行控制','Widow / orphan control']],['keepWithNext',['与下段同页','Keep with next']],
    ['keepLines',['段中不分页','Keep lines together']],['pageBreakBefore',['段前分页','Page break before']],
    ['suppressAutoHyphens',['取消自动断字','Suppress automatic hyphenation']],
    ['kinsoku',['按中文习惯控制首尾字符','East Asian line breaks']],['wordWrap',['允许西文单词中间换行','Wrap Latin words']],
    ['overflowPunctuation',['允许标点溢出边界','Hanging punctuation']],['topLinePunctuation',['行首标点压缩','Compress leading punctuation']],
    ['autoSpaceEastAsianLatin',['自动调整中文与西文间距','Space Latin and Chinese']],['autoSpaceEastAsianNumber',['自动调整中文与数字间距','Space numbers and Chinese']],
    ['snapToGrid',['与网格对齐','Snap to grid']],
  ];
  const levels = Array.from({length:9},(_,i)=>[String(i),[String(i+1)+' 级',String(i+1)]] as const);
  const defaults=new Set(['widowControl','kinsoku','overflowPunctuation','autoSpaceEastAsianLatin','autoSpaceEastAsianNumber','snapToGrid']);
  const rule=read('lineRule','auto'), spacing=read('lineSpacing',1);
  const multiples:Record<string,number>={single:1,oneAndHalf:1.5,double:2};
  const initialRule=rule==='auto'?Object.keys(multiples).find(key=>multiples[key]===spacing)??rule:rule;
  const special = numeric(read('firstLineIndent'))||numeric(read('firstLineChars')) ? 'firstLineIndent' :
    numeric(read('hangingIndent'))||numeric(read('hangingChars')) ? 'hangingIndent' : 'none';
  const amount=read(special==='firstLineIndent'?'firstLineChars':'hangingChars');
  const lineHeight=(rule?:string,spacing=1)=>rule==='exact'?spacing:rule==='atLeast'?Math.max(spacing,size*1.2):size*1.2*spacing;
  const num = (key:string,title:Caption, def=0,min=0) => unit(key,title,read(key,def),min);
  const sideFields = (side:'left'|'right', title:Caption, unitTitle:Caption):Field[] => {
    const measures=props.map(p=>wordTextIndent(p,side==='left'));
    const first=measures[0];
    const commonUnit=first && measures.every(m=>m.relative===first.relative);
    const commonValue=commonUnit && measures.every(m=>m.value===first.value);
    return [
      unit(side+'Indent',title,commonValue?first.value:undefined,-1584),
      {key:side+'IndentUnit',title:unitTitle,value:commonUnit?(first.relative?'chars':'pt'):undefined,
        options:opt(['chars','字符','Characters'],['pt','磅','Points'])},
    ];
  };
  const open = (anchor:HTMLElement, windows?:WordSettingsSwitch) => {
    // Multipliers and point values must never be interpreted as one another.
    // Remember each editable value when comparing rules in the same draft.
    let lastRule = String(windows?.resume?.values.lineRule ?? initialRule ?? '');
    let factor = rule === 'auto' && typeof spacing === 'number' ? String(spacing) : '1';
    let points = (rule === 'exact' || rule === 'atLeast') && typeof spacing === 'number'
      ? String(spacing) : String(Math.round(size * 1.2 * 20) / 20);
    const switchRule = (next:string, current:string) => {
      if (Number(current)>0) {
        if (lastRule==='auto') factor=current;
        if (lastRule==='exact' || lastRule==='atLeast') points=current;
      }
      lastRule=next;
      return {lineSpacing:String(multiples[next] ?? (next==='auto'?factor:points))};
    };
    const autoAlignment=props.every(p=>p.alignment===undefined);
    const fields:Field[] = [
      {key:'alignment',title:['对齐方式','Alignment'],value:read('alignment',read('bidi',false)?'right':'left'),explicit:autoAlignment,
        options:opt(['left','左对齐','Left'],['center','居中','Center'],['right','右对齐','Right'],['justify','两端对齐','Justify'],['distribute','分散对齐','Distributed'])},
      {key:'outlineLevel',title:['大纲级别','Outline level'],value:paragraphs.every(p=>p.outlineLevel===first?.outlineLevel)?first?.outlineLevel ?? 9:undefined,options:[['9',['正文文本','Body text']],...levels]},
      ...sideFields('left',['文本之前','Before text'],['文本之前单位','Before text unit']),
      ...sideFields('right',['文本之后','After text'],['文本之后单位','After text unit']),
      {key:'special',title:['特殊格式','Special indent'],value:special,options:opt(['none','无','None'],['firstLineIndent','首行','First line'],['hangingIndent','悬挂','Hanging'])},
      {...unit('amount',['度量值','Amount'],special==='none' ? 2 : amount??read(special)),disabled:d=>d.special==='none',inheritedValue:''},
      {key:'indentUnit',title:['缩进单位','Indent unit'],disabled:d=>d.special==='none',value:special==='none'||typeof amount==='number'?'chars':'pt',options:opt(['chars','字符','Characters'],['pt','磅','Points'])},
      flag('bidi',['从右向左','Right to left'],read('bidi',false)),
      flag('adjustRightIndent',['如果定义了文档网格，则自动调整右缩进','Adjust right indent for grid'],read('adjustRightIndent',true)),
      flag('snapToGrid',['如果定义了文档网格，则与网格对齐','Snap to grid'],read('snapToGrid',true)),
      unit('spaceBefore',['段前','Before'],read('spaceBeforeLines')??read('spaceBefore',0)),
      unit('spaceAfter',['段后','After'],read('spaceAfterLines')??read('spaceAfter',0)),
      ...(['spaceBefore','spaceAfter'] as const).map((key):Field=>({key:key+'Unit',title:key==='spaceBefore'?['段前单位','Before unit']:['段后单位','After unit'],value:typeof read(key+'Lines')==='number'||read(key,0)===0?'lines':'pt',
        options:opt(['pt','磅','Points'],['lines','行','Lines'])})),
      {key:'lineRule',title:['行距','Line rule'],value:initialRule,options:opt(['single','单倍行距','Single'],
        ['oneAndHalf','1.5 倍行距','1.5 lines'],['double','2 倍行距','Double'],['atLeast','最小值（磅）','At least (pt)'],
        ['exact','固定值（磅）','Exact (pt)'],['auto','多倍行距','Multiple']),
        link:d=>switchRule(d.lineRule ?? 'auto',d.lineSpacing ?? '')},
      {...num('lineSpacing',['行距值','Line spacing'],1,.05),value:typeof spacing==='number'?Number(spacing.toFixed(2)):spacing,
        disabled:d=>!!multiples[d.lineRule ?? 'auto']},
    ];
    const stops = records(read('tabStops'));
    const entries = stops.concat([{},{}]);
    const tabs:Field[] = entries.flatMap((stop,index) => [
      unit('tab'+index,[`制表位 ${index+1}（磅）`,`Tab ${index+1} (pt)`],stop.position ?? 0),
      {key:'align'+index,title:['对齐','Align'],value:stop.alignment??'left',options:opt(['left','左','Left'],['center','中','Center'],['right','右','Right'],['decimal','小数点','Decimal'],['bar','竖线','Bar'])},
      {key:'leader'+index,title:['前导符','Leader'],value:stop.leader??'none',options:opt(['none','无','None'],['dot','点线','Dots'],['hyphen','短线','Dash'],['underscore','下划线','Line'])},
      ...(index < stops.length ? [flag('delete'+index,['删除此制表位','Delete tab stop'],false)] : []),
    ]);
    const dialog=openWordSettings(tools,anchor,title,[
      {name:['缩进和间距','Indents and spacing'],fields},
      {name:['换行和分页','Line and page breaks'],fields:[...checks.filter(([key])=>key!=='snapToGrid').map(([key,name])=>({...flag(key,name,read(key,defaults.has(key))),explicit:props.every(p=>p[key]===undefined)})),
        {key:'textAlignment',title:['文本基线','Text alignment'],value:read('textAlignment','auto'),options:opt(['auto','自动','Auto'],
          ['top','顶端','Top'],['center','居中','Center'],['baseline','基线','Baseline'],['bottom','底端','Bottom'])}]},
      {name:['制表位','Tabs'],fields:tabs,footer:true},
    ],(d,dirty)=>{
      const result:Fields = {};
      for (const key of ['alignment','lineRule','textAlignment']) if (dirty.has(key)) result[key] = d[key];
      if (dirty.has('outlineLevel')) result.outlineLevel=Number(d.outlineLevel);
      for (const side of ['left','right']) {
        const key=side+'Indent';
        if (!dirty.has(key) && !dirty.has(key+'Unit')) continue;
        if (!d[key] || !d[key+'Unit']) throw new Error(tools.label(['请指定缩进值和单位','Specify an indent and unit']));
        const chars=d[key+'Unit']==='chars';
        result[key]=chars?null:Number(d[key]);
        result[side+'Chars']=chars?Number(d[key]):null;
      }
      for (const key of [...checks.map(item=>item[0]),'bidi','adjustRightIndent']) if (dirty.has(key)) result[key] = d[key]==='true';
      if (dirty.has('lineSpacing') || dirty.has('lineRule')) {
        result.lineRule = multiples[d.lineRule ?? 'auto']?'auto':d.lineRule || 'auto';
        result.lineSpacing = Number(d.lineSpacing);
        if (!result.lineSpacing) throw new Error(tools.label(['请指定行距','Specify line spacing']));
      }
      for (const k of ['spaceBefore','spaceAfter']) if (dirty.has(k) || dirty.has(k+'Unit')) {
        if (!d[k]) throw new Error(tools.label(['请指定段间距','Specify paragraph spacing']));
        const lines=d[k+'Unit']==='lines';
        result[k] = Number(d[k]) * (lines?lineHeight(d.lineRule,Number(d.lineSpacing)||1):1);
        result[k+'Lines']=lines?Number(d[k]):null;
      }
      if (['special','indentUnit','amount'].some(key=>dirty.has(key))) {
        if (d.special==='none') { result.firstLineIndent = null; result.hangingIndent = null }
        else {
          if (!d.amount || (d.special!=='firstLineIndent' && d.special!=='hangingIndent')) throw new Error(tools.label(['请指定缩进量','Enter an indent']));
          const characters=d.indentUnit==='chars';
          result[d.special] = Number(d.amount)*(characters?size:1);
          result[d.special==='firstLineIndent'?'firstLineChars':'hangingChars']=characters?Number(d.amount):null;
        }
      }
      if (tabs.some(f=>dirty.has(f.key))) result.tabStops = entries.flatMap((_,i) => {
        const position = Number(d['tab'+i]);
        return d['delete'+i] === 'true' || !position ? [] : [{position,alignment:d['align'+i],leader:d['leader'+i]}];
      });
      if (Object.keys(result).length) return apply(result);
      return undefined;
    },(node,d,dirty)=>{
      node.textContent = stringValue(first?.text).slice(0,120) || tools.label(['示例段落','Sample paragraph']);
      const inset=(side:string)=>Math.max(0,Math.min(100,12+numeric(Number(d[side]))*(d[side+'Unit']==='chars'?size:1)*4/3))+'px';
      node.style.paddingInlineStart = inset('leftIndent');
      node.style.textIndent = d.special==='none'?'0':Number(d.amount)*(d.special==='hangingIndent'?-1:1)+(d.indentUnit==='chars'?'em':'pt');
      node.style.paddingInlineEnd = inset('rightIndent');
      node.style.fontSize = size+'pt';
      // Reflect the implicit start edge in the preview without creating a physical alignment.
      const automatic=autoAlignment&&!dirty.has('alignment');
      const alignment=automatic?(d.bidi==='true'?'right':'left'):d.alignment;
      const align=node.closest('form')?.querySelector<HTMLSelectElement>('[name=alignment]');
      if (automatic && align && alignment) align.value=alignment;
      node.style.textAlign = alignment==='distribute'?'justify':alignment ?? '';
      node.style.textAlignLast = alignment==='distribute'?'justify':'auto';
      node.style.direction = d.bidi==='true'?'rtl':'ltr';
      const multiple = d.lineRule==='auto'||!!multiples[d.lineRule ?? 'auto'];
      const requested = Number(d.lineSpacing);
      node.style.lineHeight = requested>0 ? lineHeight(d.lineRule,requested)+'pt' : 'normal';
      const unit=node.closest('form')?.querySelector<HTMLInputElement>('[name=lineSpacing]');
      if (unit) {
        const caption=tools.label(multiple?['行距倍数','Multiple']:['行距（磅）','Line spacing (pt)']);
        unit.min=multiple?'0.1':'0.05';
        unit.max=multiple?'100':'1584';
        unit.setAttribute('aria-label',caption);
        const label=unit.previousElementSibling;
        if (label) label.textContent=tools.label(['设置值','At']);
        const suffix=unit.nextElementSibling??document.createElement('span');
        suffix.className='word-paragraph-line-unit';
        suffix.textContent=tools.label(multiple?['倍','lines']:['磅','pt']);
        if (!suffix.isConnected) unit.after(suffix);
      }
      for(const [k,side] of [['spaceBefore','paddingTop'],['spaceAfter','paddingBottom']] as const) {
        const raw=Number(d[k])*(d[k+'Unit']==='lines'?lineHeight(d.lineRule,Number(d.lineSpacing)||1):1);
        node.style[side]=Math.min(42,8+raw)+'pt';
      }
      const rules=checks.slice(0,4).filter(([key])=>d[key]==='true').map(([,name])=>tools.label(name));
      if (rules.length) {
        const badge=document.createElement('small');
        badge.className='word-paragraph-rules';
        badge.textContent=rules.join(' · ');
        node.prepend(badge);
      }
    },view.holdWordColorTarget?.(),undefined,undefined,windows);
    arrangeParagraphSettings(dialog,tools);
  };
  const launcher=wordLauncher(tools,title,pairedView?.paragraphSettings(open,paragraphs.length>0) ?? (anchor=>open(anchor)),paragraphs.length>0);
  if(launcher.disabled)launcher.setAttribute('aria-description',tools.label(['先将光标置于可编辑段落','Place the caret in an editable paragraph first']));
  return launcher;
}

// A CSS text stroke accepts one color. Mask a vertical gradient with the
// glyph silhouette instead, leaving the native editable text and line wrapping intact.
function gradientStroke(span:HTMLElement,start:string,end:string,width:number,hollow:boolean,body?:[string,string]) {
  const doc=span.ownerDocument;
  const svg='http://www.w3.org/2000/svg';
  const radius=Math.max(1,Math.round(width*2/3));
  const id='word-outline-'+start.slice(1)+'-'+end.slice(1)+'-'+radius+(hollow?'-open':body?'-wide-'+body.map(c=>c.slice(1)).join('-'):'');
  let root:Element|null=doc.getElementById('word-outline-filters');
  if (!root) {
    const defs=doc.createElementNS(svg,'svg');
    defs.setAttribute('id','word-outline-filters');
    defs.setAttribute('aria-hidden','true');
    defs.style.cssText='position:absolute;width:0;height:0;overflow:hidden;pointer-events:none';
    doc.body.append(defs);
    root=defs;
  }
  if (!doc.getElementById(id)) {
    const filter=doc.createElementNS(svg,'filter');
    filter.id=id;
    filter.setAttribute('color-interpolation-filters','sRGB');
    const primitive=(tag:string,attributes:Record<string,string>)=>{
      const node=doc.createElementNS(svg,tag);
      for (const [key,value] of Object.entries(attributes))node.setAttribute(key,value);
      filter.append(node);
    };
    let mask='SourceAlpha';
    if (body || hollow && width>12) {
      // The browser rasterizes the wide stroke as white on black glyphs.
      // Separate the two masks in constant passes, independent of stroke width.
      filter.setAttribute('x','-50%');filter.setAttribute('y','-50%');
      filter.setAttribute('width','200%');filter.setAttribute('height','200%');
    }
    if(body) {
      primitive('feColorMatrix',{in:'SourceGraphic',type:'matrix',values:'0 0 0 0 0  0 0 0 0 0  0 0 0 0 0  1 0 0 0 0',result:'white'});
      primitive('feComposite',{in:'SourceAlpha',in2:'white',operator:'in',result:'rim'});
      primitive('feComposite',{in:'SourceAlpha',in2:'white',operator:'out',result:'core'});
      mask='rim';
    } else if (!hollow) {
      primitive('feMorphology',{in:'SourceAlpha',operator:'dilate',radius:String(radius),result:'outer'});
      primitive('feMorphology',{in:'SourceAlpha',operator:'erode',radius:String(radius),result:'inner'});
      primitive('feComposite',{in:'outer',in2:'inner',operator:'out',result:'rim'});
      mask='rim';
    }
    const paint=(start:string,end:string,result:string)=>{const image='<svg xmlns="'+svg+'" viewBox="0 0 1 1" preserveAspectRatio="none">'+
      '<linearGradient id="line" x2="0" y2="1"><stop stop-color="'+start+'"/><stop offset="1" stop-color="'+end+'"/></linearGradient>'+
      '<rect width="1" height="1" fill="url(#line)"/></svg>';
    primitive('feImage',{href:'data:image/svg+xml,'+encodeURIComponent(image),preserveAspectRatio:'none',result});
    };
    paint(start,end,'paint');
    primitive('feComposite',{in:'paint',in2:mask,operator:'in',result:'stroke'});
    if (body) {
      paint(body[0],body[1],'innerPaint');
      primitive('feComposite',{in:'innerPaint',in2:'core',operator:'in',result:'body'});
    }
    if (!hollow) primitive('feComposite',{in:'stroke',in2:body?'body':'SourceGraphic',operator:'over'});
    root.append(filter);
    // Color pickers can generate many transient previews. Reclaim unused definitions in batches.
    if(root.childElementCount>64 && !root.hasAttribute('data-purge')) {
      root.setAttribute('data-purge','');
      queueMicrotask(()=>{
        root.removeAttribute('data-purge');
        const used=new Set(Array.from(doc.querySelectorAll<HTMLElement>('[data-word-outline-filter]'),el=>el.dataset.wordOutlineFilter));
        for (const child of Array.from(root.children)) if(child.id!==id && !used.has(child.id)) child.remove();
      });
    }
  }
  span.dataset.wordOutlineFilter=id;
  span.style.filter='url("#'+id+'")';
}

export function paintGlyphEffects(span:HTMLElement,run:Fields,preview=false){
  const fill=object(run.glyphFill),outline=object(run.glyphOutline);
  const tint=(color:unknown,alpha:unknown)=>solidColor(color)+Math.round(255*(1-numeric(alpha)/100)).toString(16).padStart(2,'0');
  if(preview){delete span.dataset.wordOutlineFilter;span.style.filter='';span.style.backgroundImage='';span.style.backgroundClip='';span.style.textShadow='';span.style.removeProperty('-webkit-box-reflect')}
  if(run.glyphFill==='none')span.style.webkitTextFillColor='transparent';
  else if(solidColor(run.glyphFill))span.style.webkitTextFillColor=solidColor(run.glyphFill);
  if(fill.endColor){
    span.style.backgroundImage='linear-gradient('+((Number(fill.angle??90)+90)%360)+'deg,'+tint(fill.color,fill.transparency)+','+tint(fill.endColor,fill.transparency)+')';
    span.style.backgroundClip='text';span.style.webkitTextFillColor='transparent';
  }else if(solidColor(fill.color))span.style.webkitTextFillColor=tint(fill.color,fill.transparency);
  if (outline.width && solidColor(outline.color)) {
    const first=tint(outline.color,outline.transparency);
    if (solidColor(outline.endColor)) {
      const hollow=run.glyphFill==='none'||span.style.webkitTextFillColor==='transparent'&&!fill.endColor;
      span.style.webkitTextStroke=hollow?outline.width+'pt currentColor':'0 transparent';
      const width=numeric(outline.width);
      let body:[string,string]|undefined;
      if (!hollow && width>12) {
        const rgb=span.style.color.match(/^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/);
        const color=solidColor(run.glyphFill)||solidColor(run.color)||(rgb?'#'+rgb.slice(1).map(n=>Number(n).toString(16).padStart(2,'0')).join(''):'#000000');
        body=[tint(color,fill.transparency),tint(fill.endColor||color,fill.transparency)];
        span.style.backgroundImage='';
        span.style.webkitTextFillColor='#000';
        span.style.webkitTextStroke=width+'pt #fff';
      }
      gradientStroke(span,first,tint(outline.endColor,outline.transparency),width,hollow,body);
    } else span.style.webkitTextStroke=outline.width+'pt '+first;
  }
  const effect=(key:keyof typeof glyphDefaults)=>object(run[key]===true?glyphDefaults[key]:run[key]);
  const shadow=effect('glyphShadow'),glow=effect('glyphGlow');
  const angle=numeric(shadow.direction)*Math.PI/180;
  const delta=(scale:number)=>Number((scale*numeric(shadow.distance)).toFixed(4))+'pt ';
  const ink=(value:Fields)=>tint(value.color,100*(1-numeric(value.alpha)));
  const shadows=[run.glyphShadow&&delta(Math.cos(angle))+delta(Math.sin(angle))+shadow.blur+'pt '+ink(shadow),
    run.glyphGlow&&'0 0 '+glow.radius+'pt '+ink(glow),
    run.glyphDepth&&'1px 1px #999,2px 2px #777,3px 3px #555'].filter(Boolean);
  if(shadows.length) {
    if (span.dataset.wordOutlineFilter) {
      span.style.filter+=' '+shadows.flatMap(shadow=>String(shadow).split(',')).map(value=>'drop-shadow('+value+')').join(' ');
    } else span.style.textShadow=shadows.join(',');
  }
  // Chromium only paints box reflections on a box with its own paint layer.
  // Keep one text node for selection and clipboard, including in the preview.
  if(run.glyphReflection){
    const reflect=effect('glyphReflection');
    span.style.display='inline-block';
    span.style.setProperty('-webkit-box-reflect','below '+reflect.distance+'pt linear-gradient(to top,rgba(0,0,0,'+
      reflect.alpha+'),transparent '+(numeric(reflect.extent)*100)+'%)');
  }
}
