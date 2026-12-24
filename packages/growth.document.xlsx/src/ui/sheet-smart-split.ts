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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import {detectSeparator,type SplitSourceRow} from './sheet-split-preview.js';
type Label=(zh:string,en:string)=>string;
type Choice=(label:string,name?:string,checked?:boolean)=>{control:HTMLInputElement;field:HTMLLabelElement};

export function smartSplitControls(t:Label,choice:Choice,update:()=>void,onBreak:(at:number)=>void) {
  const root=element('div','sheet-smart-controls');
  const tabs=element('div','sheet-smart-tabs');
  const custom=element('div','sheet-smart-custom');
  const segments=element('div','sheet-smart-modes');
  const body=element('div','sheet-smart-body');
  let manual=false,mode=1;
  const joined=new Set<number>();
  const autoTab=button(t('自动分列','Automatic'),()=>select(false,mode));
  const customTab=button(t('自定义分列','Custom'),()=>select(true,mode));
  tabs.append(autoTab,customTab);
  const buttons=[t('分隔符号','Delimiters'),t('文本类型','Text type'),t('按关键字','Keywords'),t('固定宽度','Fixed width')]
    .map((label,i)=>button(label,()=>select(true,i)));
  segments.append(...buttons);
  const separators=element('div','sheet-split-section');
  const delimiter=input(t('输入分隔符号','Enter separators'));
  const quick=element('div','sheet-split-line-input');
  quick.append(element('span','muted',t('快速推荐','Quick picks')));
  for(const [name,token] of [[t('空格','Space'),' '],[t('Tab键','Tab'),'\t'],[t('换行符','Line break'),'\n']] as const){
    const pick=button(name,()=>{
      if(pick.getAttribute('aria-pressed')==='true')pick.setAttribute('aria-pressed','false');
      else pick.setAttribute('aria-pressed','true');
      update();
    });
    pick.dataset.separator=token;
    pick.setAttribute('aria-pressed','false');
    quick.append(pick);
  }
  const collapse=choice(t('连续分隔符号视为单个处理','Treat consecutive delimiters as one'),undefined,true);
  const qualifier=element('select');
  qualifier.setAttribute('aria-label',t('文本识别符号','Text qualifier'));
  qualifier.append(new Option(t('"（双引号内的数据不进行分列）','" (Ignore text in double quotes)'),'"'),
    new Option(t("'（单引号内的数据不进行分列）","' (Ignore text in single quotes)"),"'"),new Option(t('无','None'),'none'));
  separators.append(element('span','',t('输入分隔符号','Enter separators')),delimiter,quick,collapse.field,
    element('span','',t('文本识别符号','Text qualifier')),qualifier);
  delimiter.placeholder=t('最多可输入10个分隔符号','Enter up to 10 separators');
  const category=element('div','sheet-split-section');
  const kinds=([['han',t('中文','Chinese')],['digit',t('数字','Digits')],['latin',t('英文','English')]] as const)
    .map(([id,label])=>({id,...choice(label)}));
  category.append(element('span','',t('请选择需要分列的文本类型','Select the character classes to split')),
    ...kinds.map(item=>item.field));
  const keywords=element('div','sheet-split-section');
  const boxes=element('div','sheet-split-line-input');
  const terms=Array.from({length:5},(_,i)=>input(t('关键字 ','Keyword ')+(i+1)));
  for(const term of terms){term.placeholder='';term.maxLength=256}
  boxes.append(...terms);
  const keep=choice(t('保留分列关键字','Keep keywords'),undefined,true);
  const before=choice(t('关键字前','Before keyword'),'keywordSide');
  const after=choice(t('关键字后','After keyword'),'keywordSide',true);
  keywords.append(element('span','',t('按以下关键字分列','Split by these keywords')),boxes,keep.field,
    element('span','',t('分列位置','Split location')),before.field,after.field);
  const widths=element('div','sheet-split-section');
  const offset=input(t('输入创建分列线位置','Enter a break position'));
  offset.placeholder=t('输入大于0的整数','A positive integer');
  const line=element('div','sheet-split-line-input');
  line.append(offset,button(t('创建','Create'),()=>{
    const at=Number(offset.value);
    if(!Number.isInteger(at)||at<1||at>32767){offset.focus();offset.select();return}
    onBreak(at);
    offset.value='';
  }));
  widths.append(element('span','',t('输入创建分列线位置','Enter a break position')),line,
    element('span','muted',t('数据分列处可点击创建分列线，分列线可拖动或双击删除','Click to add a break, drag to move or double-click to remove.')));
  const sections=[separators,category,keywords,widths];
  body.append(...sections);
  custom.append(segments,element('strong','',t('自定义设置','Custom settings')),body);
  root.append(tabs,custom);
  for(const node of [delimiter,...terms])node.oninput=update;
  for(const node of [collapse.control,qualifier,...kinds.map(v=>v.control),keep.control,before.control,after.control]){
    node.onchange=()=>{before.control.disabled=after.control.disabled=!keep.control.checked;update()};
  }
  function select(isManual:boolean,index:number,initial=false){
    manual=isManual;mode=index;
    root.dataset.manual=String(manual);
    autoTab.setAttribute('aria-pressed',String(!manual));
    customTab.setAttribute('aria-pressed',String(manual));
    custom.hidden=!manual;
    buttons.forEach((b,i)=>{
      b.setAttribute('aria-pressed',String(mode===i));
      itemAt(sections, i).hidden=mode!==i;
    });
    if(!initial)update();
  }
  select(false,mode,true);
  return {
    root,autoTab,joined,
    fixed:()=>manual&&mode===3,
    automatic:()=>!manual,
    toggle(i:number){if(joined.has(i))joined.delete(i);else joined.add(i);update()},
    query(rows:SplitSourceRow[],breaks:number[],preview:boolean) {
      if(!manual){
        const sep=detectSeparator(rows);
        if(rows.length>1&&sep)return {delimiters:[sep],qualifier:'"',collapse:sep===' ',joinAfter:preview?[]:[...joined]};
        return {smart:{mode:'automatic' as const,joined:preview?[]:[...joined]}};
      }
      if(mode===3)return {breaks};
      if(mode===1)return {smart:{mode:'kind' as const,kinds:kinds.filter(item=>item.control.checked).map(item=>item.id)}};
      if(mode===2)return {smart:{mode:'keyword' as const,keywords:terms.map(v=>v.value).filter(Boolean),keep:keep.control.checked,before:before.control.checked}};
      const selected=Array.from(delimiter.value);
      for(const b of quick.querySelectorAll<HTMLElement>('[aria-pressed=true]'))if(b.dataset.separator!==undefined)selected.push(b.dataset.separator);
      const delimiters=[...new Set(selected)];
      if(delimiters.length>10)throw new Error(t('最多可输入10个分隔符号','Enter up to 10 separators'));
      return delimiters.length?{delimiters,collapse:collapse.control.checked,qualifier:qualifier.value,allowLineBreaks:true}:{breaks:[]};
    },
  };
}
