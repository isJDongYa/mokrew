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
import { type WordListRange } from './word-list-marker.js';
import type { WordTools } from './word-tools.js';
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { wordValues } from './word-values.js';
import { formatListCounter } from '@mokrew/docx-shared/list-numbering';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { wordSymbolGlyph } from './word-typography.js';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import type { Caption } from '@mokrew/workbench/ui/values';
import { openWordSettings, opt, unit, type Values, type Page, type Field } from './word-settings.js';

const formats=opt(['decimal','1 2 3','1 2 3'],['chineseCounting','一 二 三','一 二 三'],['chineseLegalSimplified','壹 贰 叁','壹 贰 叁'],
  ['lowerLetter','a b c','a b c'],['upperLetter','A B C','A B C'],['lowerRoman','i ii iii','i ii iii'],['upperRoman','I II III','I II III'],
  ['decimalEnclosedCircle','① ② ③','① ② ③'],['bullet','项目符号','Bullet']);
const suffix=opt(['tab','制表符','Tab'],['space','空格','Space'],['nothing','无','Nothing']);
const scope=opt(['selected','所选段落','Selected paragraphs'],['following','插入点之后','This point forward'],['entire','整个列表','Entire list']);
const bullets:Record<string,string>={circle:'○',square:'▪',diamond:'◆',quartet:'❖',arrow:'➢',check:'✓',star:'✧'};
const outlineChoices:[string,Caption][]=[
  ['headingChinese',['中文标题分级','Chinese headings']],['chinese',['中文多级编号','Chinese outline']],
  ['parentChinese',['括号中文分级','Parenthesized Chinese outline']],['chapterChinese',['中文章节编号','Chinese chapter outline']],
  ['multi',['多级编号','Decimal outline']],['dotted',['小数分级','Dotted decimal outline']],
  ['headingDecimal',['数字标题分级','Numbered headings']],['chapterArticle',['章、节、条','Chapters, sections and articles']],
  ['chapterDecimal',['章节小数分级','Chapter decimal outline']],['headingChapter',['章节标题分级','Chapter headings']],
];
function preset(name:string,styles:OfficeOption[] = []) {
  const linked=name.startsWith('heading');
  return Array.from({length:9},(_,i)=>{
    const multi=Array.from({length:i+1},(_,k)=>'%'+(k+1)).join('.');
    const token='%'+(i+1);
    let pattern=token+'.',format='decimal',indent=(i+1)*24,hanging=18;
    if(name==='bullet'||bullets[name]){
      format='bullet';
      pattern=bullets[name]??itemAt(['•','○','▪'], i%3);
    }else if(name==='chapter'){
      pattern=i<3?'第'+multi+'章节条'[i]:multi;
      indent=36+i*24;hanging=36+Math.min(i,2)*6;
    }else if(name==='chapterArticle'||name==='chapterChinese'){
      if(name==='chapterArticle'&&i<3){
        format='chineseCounting';pattern='第'+token+'章节条'[i];indent+=12;hanging=36;
      }else if(i<2){
        format='chineseCounting';pattern=i?token+'、':'第'+token+'章';indent+=12;hanging=36;
      }
    }else if(name==='headingChapter'||name==='chapterDecimal'){
      format=i?'decimal':'chineseCounting';pattern=i?multi+'.':'第%1章';indent+=12;hanging=36;
    }else if(name==='multi'||name==='dotted'||name==='headingDecimal'){
      pattern=multi+(name==='multi'?'':'.');
    }else if(name==='chinese'||name==='headingChinese'||name==='parentChinese'){
      const n=i+(name==='parentChinese'?1:0);
      if(n<2)format='chineseCounting';
      pattern=n===0?token+'、':n===1||n===3?'（'+token+'）':token+'.';
    }else if(name==='chineseNumber'||name==='chineseBrackets'){
      format='chineseCounting';pattern=name==='chineseNumber'?token+'、':'（'+token+'）';
    }else if(name==='brackets')pattern='（'+token+'）';
    else if(name==='rightBracket')pattern=token+')';
    else if(name==='circled'){format='decimalEnclosedCircle';pattern=token}
    else if(name==='letter')format='lowerLetter';
    else if(name==='upperLetter')format='upperLetter';
    else if(name==='roman')format='upperRoman';
    const match=(v:string)=>['heading'+(i+1),'标题'+(i+1)].includes(v.replace(/\s/g,'').toLowerCase());
    const styleId=linked?styles.find(([id,label])=>match(id)||match(label[0]))?.[0]??'':'';
    return {format,pattern,start:1,restart:i,suffix:'tab',indent,hanging,font:format==='bullet'?(pattern==='•'?'Symbol':'Arial'):'',styleId};
  });
}
const automaticKey=(app:WordTools['app'])=>app.storage(':word:auto-numbering');
const autoNumbering=(app:WordTools['app'])=>localStorage.getItem(automaticKey(app))!=='off';

// Only the prefix and delimiter entered at a plain body caret are eligible.
// Continue subsequent paragraphs with the normal numbering instance.
export function wordAutomaticList(app:WordTools['app'],paragraphId:string,prefix:string):WordCommand<'word.editList'>|undefined {
  const numeric=/^([1-9][0-9]{0,3})([.)])$/u.exec(prefix);
  const name=numeric?(numeric[2]===')'?'rightBracket':'decimal')
    :prefix==='一、'?'chineseNumber':prefix==='（一）'?'chineseBrackets':prefix==='①'?'circled':undefined;
  if (!name || !autoNumbering(app)) return;
  const levels=preset(name);
  if(numeric)itemAt(levels, 0).start=Number(numeric[1]);
  return {kind:'word.editList',action:'set',startParagraphId:paragraphId,endParagraphId:paragraphId,
    listType:'number',scope:'selected',levels};
}
function preview(node:HTMLElement,levels:ReturnType<typeof preset>,count:number,series=false) {
  node.replaceChildren();
  const sample=levels.map(l=>formatListCounter(l.start,l.format));
  for (const [index,level] of levels.slice(0,count).entries()) {
    const row=element('div','word-numbering-preview');
    const marker=element('span','',level.pattern.replace(/%([1-9])/gu,(_,n:string)=>itemAt(sample, series ? index : Number(n)-1)));
    row.style.paddingInlineStart=Math.max(0,level.indent-level.hanging)*.55+'px';
    if (level.font) marker.style.fontFamily=level.font;
    if (level.suffix==='tab') marker.style.minInlineSize=Math.max(0,level.hanging)*.55+'px';
    row.style.columnGap=level.suffix==='nothing'?'0':level.suffix==='space'?'.25em':'.18em';
    row.append(marker);
    if (level.styleId) row.append(element('small','','H'+(index+1)));
    row.append(element('i'));
    node.append(row);
  }
}
type Levels = ReturnType<typeof preset>;
type Recent = {title:Caption;levels:Levels};
const recent = new WeakMap<WordTools['app'],Recent[]>();
function remember(tools:WordTools,title:Caption,levels:Levels) {
  // Keep document-specific style references out of the next document.
  if (levels.some(level=>level.styleId)) return;
  const entries = recent.get(tools.app) ?? [];
  const key = JSON.stringify(levels);
  const other = entries.filter(entry=>JSON.stringify(entry.levels)!==key);
  const bullet = levels[0]?.format==='bullet';
  recent.set(tools.app,[{title,levels},
    ...other.filter(entry=>(entry.levels[0]?.format==='bullet')===bullet).slice(0,2),
    ...other.filter(entry=>(entry.levels[0]?.format==='bullet')!==bullet)]);
}
function examples(node:HTMLElement,levels:Levels) {
  const first = itemAt(levels, 0);
  preview(node,[0,1,2].map(n=>({...first,start:first.start+n})),3,true);
}
// The document menu has one entry for both galleries. Its draft is local,
// while the actual edit is the same range command as the ribbon.
export function openWordListDialog(tools:WordTools, owner:HTMLElement, range:WordListRange, selected:Fields[],
  numbered:boolean, canContinue:boolean, restore?:()=>void) {
  const title:Caption=['项目符号和编号','Bullets and numbering'];
  const choices=opt(['bullet','项目符号','Bullets'],['decimal','编号','Numbers'],['multi','多级编号','Multilevel list']);
  if(canContinue)choices.push(...opt(['continue','继续编号','Continue numbering']));
  if(numbered)choices.push(...opt(['restart','重新编号','Restart numbering']));
  if(selected.some(p=>p.listType))choices.push(...opt(['none','无列表','None']));
  const hasStart=(draft:Values)=>['decimal','multi','restart'].includes(draft.list ?? '');
  const initial=selected.every(p=>p.listType==='bullet')?'bullet':'decimal';
  openWordSettings(tools,owner,title,[{name:title,fields:[
    {key:'list',title:['类型','Type'],options:choices,value:initial},
    {...unit('start',['起始编号','Start numbering at'],1,0,2147483647),step:1,visible:hasStart},
  ]}],d=>{
    const base={kind:'word.editList' as const,...range};
    const start=Number(d.start);
    if(hasStart(d)&&(!Number.isSafeInteger(start)||start<0||start>2147483647||!d.start?.trim()))
      throw new Error(tools.label(['请输入 0 到 2147483647 之间的整数','Enter an integer from 0 to 2147483647']));
    if(d.list==='restart')return {...base,action:'restart',start};
    if(d.list==='continue')return {...base,action:'continue'};
    if(d.list==='none')return {...base,action:'set',listType:'none'};
    const levels=preset(d.list ?? initial);
    if(hasStart(d))itemAt(levels, 0).start=start;
    return {...base,action:'set',listType:d.list==='bullet'?'bullet':'number',scope:'selected',levels};
  },(node,d)=>{
    if(d.list==='continue'||d.list==='none'||d.list==='restart'){
      const caption=choices.find(([key])=>key===d.list)?.[1];
      if(!caption)return;
      node.replaceChildren(element('strong','',tools.label(caption)+(d.list==='restart'?' '+d.start:'')));
      for(const p of selected.slice(0,3))node.append(element('p','',stringValue(p.text).slice(0,32)));
    }else{
      const levels=preset(d.list ?? initial);
      if(hasStart(d))itemAt(levels, 0).start=Number(d.start);
      if(d.list==='multi')preview(node,levels,3);
      else examples(node,levels);
    }
  },restore);
}

export function wordListGallery(tools:WordTools,range:WordListRange,styles:OfficeOption[],enabled:boolean,kind:'multi'|'bullet'|'number'='multi',
  selected:Fields[] = [], instances:Fields[] = []) {
  const command=(levels:ReturnType<typeof preset>,scope:NonNullable<WordCommand<'word.editList'>['scope']>):WordCommand<'word.editList'>=>({kind:'word.editList' as const,action:'set' as const,...range,levels,scope,
    listType:levels[0]?.format==='bullet'?'bullet':'number'});
  const customTitle:Caption = kind==='bullet'?['自定义项目符号','Customize bullets']:
    kind==='number'?['自定义编号','Customize numbering']:['自定义多级编号','Customize multilevel list'];
  function selection() {
    const current = selected[0];
    const same = selected.every(block=>block.numberingId===current?.numberingId && block.numberingLevel===current?.numberingLevel);
    const definition = object(current?.numberingDefinition);
    const marker = object(current?.listMarker);
    const font = stringValue(object(marker.textStyle).fontFamily);
    const symbol = stringValue(marker.text).replace(/[\uf020-\uf0ff]/gu,char=>wordSymbolGlyph(font,char.codePointAt(0))??char);
    return {current,same,definition,marker,font,symbol};
  }
  function custom(anchor:HTMLElement,name:string) {
    const initial=preset(name);
    const {current,same,marker,font,symbol}=selection();
    const counters=wordValues(marker.fieldCounters);
    if (kind==='bullet' && same && current?.listType==='bullet' && symbol && !marker.resourceId) {
      itemAt(initial, 0).pattern=symbol;
      itemAt(initial, 0).font=font;
    }
    const pages:Page[]=initial.map((l,i)=>{
      const key=String(i+1);
      const earlier:OfficeOption[]=Array.from({length:i},(_,j)=>[String(j+1),['第 '+(j+1)+' 级','Level '+(j+1)]]);
      const references=(v:Values)=>{
        const choice=v['previous'+key];
        const ancestors=choice==='all'?earlier.map(([id])=>id):choice?[choice]:[];
        const pattern=v['pattern'+key] ?? l.pattern;
        const current='%'+key;
        const rest=pattern.includes(current)?pattern.slice(pattern.indexOf(current)):current;
        return {['pattern'+key]:[...ancestors.map(id=>'%'+id),rest].join(v['separator'+key]??'.')};
      };
      return {name:[key+' 级','Level '+key],fields:[
        {key:'format'+key,title:['编号样式','Number style'],value:l.format,options:formats},
        ...(i?[{key:'previous'+key,title:['包含前级编号','Include previous levels'],value:'all',
          options:[...opt(['all','所有前级','All previous levels'],['','无','None']),...earlier],
          disabled:(d:Values)=>d['format'+key]==='bullet',link:references}] satisfies Field[]:[]),
        ...(i && kind==='multi'?[{key:'separator'+key,title:['分隔符','Level separator'],value:'.',
          disabled:(v:Values)=>v['format'+key]==='bullet' || !v['previous'+key],link:references}] satisfies Field[]:[]),
        {key:'pattern'+key,title:['编号格式','Number format'],value:l.pattern,required:true},
        {...unit('start'+key,['起始值','Start at'],1,0,2147483647),step:1,
          derive:(v:Values)=>v.scope==='following' && i<Number(current?.numberingLevel)
            && typeof counters[i]==='number' ? counters[i] : 1},
        {key:'restart'+key,title:['重新开始于','Restart after'],value:i,options:[['0',['从不','Never']],
          ...earlier],disabled:()=>!i},
        {key:'style'+key,title:['链接样式','Link to style'],value:'',options:styles},
        {key:'font'+key,title:['编号字体','Number font'],value:l.font},
        unit('align'+key,['编号对齐位置（磅）','Aligned at (pt)'],l.indent-l.hanging,0,720),
        unit('indent'+key,['文本缩进（磅）','Text indent (pt)'],l.indent,0,720),
        {key:'suffix'+key,title:['编号之后','Follow with'],value:l.suffix,options:suffix},
      ]};
    });
    itemAt(pages, 0).fields.unshift({key:'scope',title:['应用范围','Apply to'],value:'selected',options:scope});
    const read=(v:Values)=>initial.map((l,i)=>{
      const k=String(i+1);
      return {...l,format:v['format'+k] ?? l.format,pattern:v['pattern'+k] ?? l.pattern,start:Number(v['start'+k]),restart:Number(v['restart'+k]),
        font:v['font'+k] ?? l.font,styleId:v['style'+k] ?? '',indent:Number(v['indent'+k]),hanging:Number(v['indent'+k])-Number(v['align'+k]),suffix:v['suffix'+k] ?? l.suffix};
    });
    const dialog=openWordSettings(tools,anchor,customTitle,pages,v=>{
      const definitions=read(v);
      const invalid=definitions.findIndex((level,i)=>level.hanging<0 ||
        [...level.pattern.matchAll(/%([1-9])/gu)].some(match=>Number(match[1])>i+1));
      if (invalid>=0) throw new Error(tools.label(['第 '+(invalid+1)+' 级请核对编号引用和对齐位置，对齐位置不能超过文本缩进。',
        'Check level '+(invalid+1)+' for later-level references or alignment beyond the text indent.']));
      return command(definitions,v.scope==='entire'||v.scope==='following'?v.scope:'selected');
    },
      (frame,v)=>{frame.classList.add('word-numbering-sample');preview(frame,read(v),9)},undefined,
      v=>{ if(kind!=='multi') remember(tools,customTitle,read(v)) });
    if(kind==='multi') {
      const fields=dialog.querySelector<HTMLElement>('.word-settings-fields');
      if (!fields) return;
      const apply=element('div','word-settings-page');
      const scopeLabel=fields.querySelector('[name=scope]')?.closest('label');
      if(scopeLabel)apply.append(scopeLabel);
      fields.before(apply);
      for(const page of fields.querySelectorAll<HTMLElement>('[role=tabpanel]')) {
        const details=element('details');
        details.style.gridColumn='1/-1';
        const summary=element('summary','',tools.label(['高级','Advanced']));
        const advanced=element('div','word-settings-page');
        advanced.style.marginBlockStart='10px';
        details.append(summary,advanced);
        for(const control of page.querySelectorAll('[name]')) {
          if (/^(restart|style|font|align|indent|suffix)/u.test(control.getAttribute('name') ?? '')) {
            const label=control.closest('label');
            if(label)advanced.append(label);
          }
        }
        page.append(details);
      }
    }
  }
  const label:Caption=kind==='bullet'?['项目符号选项','Bullet options']:kind==='number'?['编号选项','Numbering options']:['多级编号','Multilevel list'];
  const trigger=tools.action(label,kind==='multi'?'list-ordered':'chevron-down',anchor=>{
    const {current,same,definition,marker,font,symbol}=selection();
    const menu=element('div','menu word-numbering-menu');
    const choices:[string,Caption][]=[['bullet',['项目符号','Bullets']],['square',['方形项目符号','Square bullets']],
      ['decimal',['编号','Numbers']],['letter',['字母编号','Letters']],['chinese',['中文多级编号','Chinese outline']],['multi',['多级编号','Decimal outline']]];
    if(kind==='multi')choices.push(['chapter',['章节条编号','Chapter, section and article']]);
    if(kind==='bullet')choices.splice(2,choices.length-2,['diamond',['菱形','Diamond']],['quartet',['四菱形','Four diamonds']],
      ['arrow',['箭头','Arrow']],['check',['对勾','Check']],['star',['空心星形','Outlined star']]);
    if(kind==='number')choices.splice(0,choices.length,['chineseNumber',['中文编号','Chinese numerals']],
      ['chineseBrackets',['中文括号编号','Parenthesized Chinese numerals']],['decimal',['编号','Numbers']],
      ['brackets',['括号编号','Parenthesized numbers']],['circled',['圆圈编号','Circled numbers']],
      ['rightBracket',['右括号编号','Right parenthesis']],['roman',['罗马数字','Roman numerals']],
      ['upperLetter',['大写字母编号','Uppercase letters']],['letter',['字母编号','Letters']]);
    menu.setAttribute('role','menu');
    menu.setAttribute('aria-label',tools.label(label));
    function choice(title:Caption,levels:Levels,section:'library'|'recent'|'outline'|'other', parent:HTMLElement=menu) {
      const name=tools.label(title);
      const item=button(section==='recent'?tools.label(['最近使用 · ','Recently used · '])+name:name,()=>{
        tools.app.popups.close();
        tools.app.act(async()=>{
          await tools.dispatch(command(levels,'selected'));
          if (kind!=='multi' && section!=='outline') remember(tools,title,levels);
        });
      });
      item.dataset.wordListChoice=section;
      if (kind!=='multi') {
        item.title=name;
        item.textContent='';
      }
      item.setAttribute('role',section!=='recent'?'menuitemradio':'menuitem');
      const outline=section==='outline'||kind==='multi';
      const template=records(instances.find(item=>item.id===current?.numberingId)?.levels);
      const matching=section!=='outline' || template.length===levels.length && levels.every((level,i)=>{
        const existing=template.find(l=>l.index===i);
        return existing?.format===level.format && existing.levelText===level.pattern &&
          stringValue(existing.paragraphStyleId)===level.styleId;
      });
      const active=outline?matching && selected.length>0 && selected.every(block=>{
        const level=levels[Number(block.numberingLevel??0)], def=object(block.numberingDefinition);
        return level && block.numberingId===current?.numberingId && level.format===def.format && level.pattern===def.levelText;
      }):same && current?.listType===kind && definition.format===itemAt(levels, 0).format &&
        definition.levelText===itemAt(levels, 0).pattern && (section==='other'||font===itemAt(levels, 0).font) &&
        (kind!=='number'||!template.length||template.every(l=>l.levelText===levels[Number(l.index)]?.pattern));
      if (section!=='recent') item.setAttribute('aria-checked',String(active));
      const example=element('span');
      if (outline) preview(example,levels,3);
      else examples(example,levels);
      item.append(example);
      parent.append(item);
    }
    const remove = button(tools.label(kind==='multi'?['取消列表','Remove list']:['无','None']),()=>{
      tools.app.popups.close();
      tools.app.act(()=>tools.dispatch({kind:'word.editList',action:'set' as const,...range,listType:'none'}));
    });
    if (kind!=='multi') {
      menu.dataset.wordListKind=kind;
      const currentLabel=element('div','word-list-current',tools.label(['当前','Current']));
      const value=element('span','',!same?tools.label(['混合','Mixed']):marker.resourceId?tools.label(['图片项目符号','Picture bullet']):
        symbol||tools.label(['无','None']));
      if (symbol && same && !marker.resourceId && font) value.style.fontFamily=font;
      currentLabel.append(value);
      menu.append(currentLabel);
      const recentChoices=(recent.get(tools.app)??[]).filter(item=>(item.levels[0]?.format==='bullet')===(kind==='bullet'));
      if (recentChoices.length) {
        menu.append(element('strong','',tools.label(['最近使用','Recently used'])));
        for (const entry of recentChoices) choice(entry.title,entry.levels,'recent');
      }
      menu.append(element('strong','',tools.label(kind==='bullet'?['项目符号库','Bullet library']:['编号库','Numbering library'])));
      remove.setAttribute('role','menuitemradio');
      remove.setAttribute('aria-checked',String(same && !current?.listType));
      if(kind==='bullet')remove.textContent='⊘';
      menu.append(remove);
    }
    for (const [key,title] of choices) choice(title,preset(key),'library');
    if(kind==='bullet') {
      // Entirely local Unicode choices. No asynchronous material catalog or
      // network placeholders can leave a blank marker in the document.
      const glyphs=Array.from('○◉▫□◇❯➤➔➜✦✪★☆☑☐►△▽◈◊✱✿✣✔✚♢❉➠✩✰');
      const addGlyphs=(parent:HTMLElement,chars:string[])=>{
        for(const glyph of chars) {
          const levels=preset('circle').map(level=>({...level,pattern:glyph}));
          choice(glyph==='○'?['空心圆','Hollow circle']:[glyph,glyph],levels,'other',parent);
        }
      };
      const heading=element('strong','word-list-extra',tools.label(['其他样式','Other styles']));
      const more=button(tools.label(['更多项目符号','More bullets']),()=>{
        const library=element('div','menu word-numbering-menu');
        library.dataset.wordListKind='bullet';
        library.setAttribute('role','menu');
        library.setAttribute('aria-label',tools.label(['更多项目符号','More bullets']));
        library.append(element('strong','',tools.label(['本机符号','Local symbols'])));
        addGlyphs(library,[...new Set([...(symbol&&current?.listType==='bullet'?[symbol]:[]),...glyphs])]);
        tools.app.popups.open(anchor,library);
        library.querySelector<HTMLButtonElement>('button[aria-checked="true"]')?.focus();
      });
      more.setAttribute('role','menuitem');
      heading.append(more);menu.append(heading);
      addGlyphs(menu,glyphs.slice(0,15));
    }
    if(kind==='number') {
      menu.append(element('strong','',tools.label(['多级编号','Multilevel list'])));
      for(const [key,title] of outlineChoices)choice(title,preset(key,styles),'outline');
      const levels=records(instances.find(item=>item.id===current?.numberingId)?.levels);
      const change=button(tools.label(['更改编号级别','Change list level']),()=>{
        tools.app.popups.menu(change,levels.map(level=>({
          label:tools.label(['第 '+(Number(level.index)+1)+' 级','Level '+(Number(level.index)+1)]),
          checked:same && current?.numberingLevel===level.index,
          run:()=>tools.app.act(()=>tools.dispatch({kind:'word.editList',...range,action:'level',targetLevel:numeric(level.index)})),
        })),{nested:true});
      });
      change.classList.add('word-list-level');
      change.disabled=!levels.length || !selected.every(b=>b.numberingId===current?.numberingId);
      change.setAttribute('aria-haspopup','menu');change.setAttribute('role','menuitem');
      menu.append(change);
    }
    const customize=button(tools.label(['自定义列表','Custom list']),()=>custom(anchor,kind==='number'?'decimal':kind));
    if(kind!=='multi')customize.textContent=tools.label(customTitle)+'…';
    customize.setAttribute('role','menuitem');
    customize.classList.add('word-list-customize');
    menu.append(customize);
    if(kind==='number'){
      const toggle=button(tools.label(['输入时应用自动编号','Automatic numbered lists as you type']),()=>{
        const value=!autoNumbering(tools.app);
        localStorage.setItem(automaticKey(tools.app),value?'on':'off');
        toggle.setAttribute('aria-checked',String(value));
      });
      toggle.classList.add('word-list-auto');
      toggle.setAttribute('role','menuitemcheckbox');
      toggle.setAttribute('aria-checked',String(autoNumbering(tools.app)));
      menu.append(toggle);
    }
    if(kind==='multi') {
      remove.setAttribute('role','menuitem');
      menu.append(remove);
    }
    menu.addEventListener('keydown',event=>{
      if (!['ArrowDown','ArrowUp','ArrowLeft','ArrowRight','Home','End'].includes(event.key)) return;
      event.preventDefault();
      event.stopPropagation();
      const items=Array.from(menu.querySelectorAll<HTMLButtonElement>('button:enabled'));
      const index=items.findIndex(item=>item===document.activeElement);
      const step=event.key==='ArrowDown'||event.key==='ArrowRight'?1:-1;
      const next=event.key==='Home'?0:event.key==='End'?items.length-1:(index+step+items.length)%items.length;
      items[next]?.focus();
    });
    tools.app.popups.open(anchor,menu);
    menu.querySelector<HTMLButtonElement>('button[aria-checked="true"]')?.focus();
  },{disabled:!enabled,compact:true});
  trigger.setAttribute('aria-haspopup','menu');
  return trigger;
}
