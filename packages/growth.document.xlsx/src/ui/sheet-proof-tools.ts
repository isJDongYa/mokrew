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
import { readSheetSettings, isSheetList } from './sheet-inputs.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const key='mokrew.sheet.proofing';
const dictionary='mokrew.sheet.localDictionary';
export const validWord=/^\p{L}[\p{L}\p{M}\p{N}'’\-]*$/u;
const token=(word:unknown):word is string=>typeof word==='string'&&word.length<=128&&validWord.test(word);
export function readProofing(){
  const accepted=new Set<string>(),replacements=new Map<string,string>();
  const preferences={suggest:true,skipCaps:true,skipNumbers:true,locale:''};
  try{
    const words:unknown=JSON.parse(localStorage.getItem(dictionary)??'[]');
    if(isSheetList(words))for(const word of words)if(token(word))accepted.add(word);
    const stored=readSheetSettings(localStorage.getItem(key));
    for(const k of ['suggest','skipCaps','skipNumbers'] as const)preferences[k]=stored?.[k]!==false;
    if(stored?.locale==='en-US')preferences.locale='en-US';
    if(isSheetList(stored.corrections))for(const pair of stored.corrections)
      if(isSheetList(pair)&&token(pair[0])&&token(pair[1])&&!accepted.has(pair[0]))replacements.set(pair[0],pair[1]);
  }catch{ /* Keep the local defaults if storage is unavailable. */ }
  const save=()=>{
    try{
      localStorage.setItem(key,JSON.stringify({...preferences,corrections:[...replacements]}));
      localStorage.setItem(dictionary,JSON.stringify([...accepted]));
      return true;
    }catch{return false}
  };
  return {accepted,replacements,preferences,save};
}

export function openSpellingLanguage(app:Workbench,anchor:HTMLElement){
  const label=(text:Caption)=>officeLabel(app,text);
  const panel=element('div','menu form-popover sheet-spelling-language');
  const title=label(['设置拼写检查语言','Set proofing language']);
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const {preferences,save}=readProofing();
  const supported=!!window.mokrew?.spellingLanguageOverride;
  const languages=element('select');
  const caption=label(['可用的拼写检查语言','Available proofing languages']);
  languages.setAttribute('aria-label',caption);
  languages.size=5;
  if(supported)languages.add(new Option(label(['英语（美国）','English (United States)']),'en-US'));
  languages.add(new Option(label(['系统默认','System default']),''));
  languages.selectedIndex=0;
  const status=element('output','muted',label(['仅使用本机词典。','Uses the local dictionary.']));
  const actions=element('footer','sheet-data-actions');
  actions.append(button(label(['设为默认','Set as default']),()=>{
    preferences.locale=languages.value;
    status.textContent=save()?label(['已设置默认语言','Default language saved'])+' · '+languages.selectedOptions[0]?.text
      :label(['无法保存语言设置','Unable to save the language setting']);
  },undefined,'primary-button'),button(label(['关闭','Close']),()=>app.popups.close(true)));
  panel.append(element('header','sheet-find-title',title),field(caption,languages),status,actions);
  app.popups.open(anchor,panel,true);
}

export function proofOptions(app:Workbench,settings:ReturnType<typeof readProofing>,changed:()=>void){
  const options=element('div','sheet-proof-options');
  for(const [key,label] of [
    ['suggest',['总提出更正建议','Always suggest corrections']],
    ['skipCaps',['忽略所有字母都大写的单词','Ignore words in uppercase']],
    ['skipNumbers',['忽略带数字的单词','Ignore words with numbers']],
  ] as const){
    const row=element('label');
    const toggle=input(officeLabel(app,label),'','checkbox');
    toggle.checked=settings.preferences[key];
    toggle.onchange=()=>{
      settings.preferences[key]=toggle.checked;
      settings.save();
      changed();
    };
    row.append(toggle,officeLabel(app,label));
    options.append(row);
  }
  return options;
}

export function openProofTools(app:Workbench,anchor:HTMLElement,check:(sheet:boolean)=>void){
  const label=(text:Caption)=>officeLabel(app,text);
  const panel=element('div','menu form-popover sheet-proof-tools');
  const title=label(['校对','Proofing']);
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const controls=element('div','sheet-proof-commands');
  const body=element('div','sheet-proof-body');
  const settings=readProofing();
  const {accepted,replacements,save}=settings;
  const status=element('output','muted');
  const word=input(label(['词语','Word'])),correction=input(label(['建议改为','Suggested correction']));
  word.maxLength=correction.maxLength=128;
  const list=element('select');
  list.setAttribute('aria-label',label(['本地词库','Local dictionary']));
  list.size=6;
  const showList=()=>{
    list.replaceChildren(...[...accepted,...replacements.keys()].sort().map(w=>new Option(
      replacements.has(w)?w+' → '+replacements.get(w):w,w)));
    const remove=button(label(['删除选中词','Remove selected word']),()=>{
      if(!list.value)return;
      accepted.delete(list.value);
      replacements.delete(list.value);
      persist();
    });
    remove.disabled=!list.length;
    list.selectedIndex=0;
    body.replaceChildren(list,remove);
  };
  function persist(){
    status.textContent=save()?label(['已更新本地词库','Local dictionary updated']):label(['无法保存词库','Unable to save the dictionary']);
    showList();
  }
  function add(wrong:boolean){
    status.textContent='';
    body.replaceChildren(field(label(wrong?['错词','Misspelling']:['正词','Accepted word']),word));
    if(wrong)body.append(field(correction.placeholder,correction));
    body.append(button(label(['添加','Add']),()=>{
      const a=word.value.trim(),b=correction.value.trim();
      if(!token(a)||wrong&&(!token(b)||a===b)){
        status.textContent=label(['请填写有效的单词，错词和建议词须不同。','Enter valid words. The suggestion must differ.']);
        return;
      }
      if(wrong){accepted.delete(a);replacements.set(a,b)}else{replacements.delete(a);accepted.add(a)}
      word.value=correction.value='';
      persist();
    },undefined,'primary-button'));
    word.focus();
  }
  const run=(whole:boolean)=>{app.popups.close();check(whole)};
  controls.append(button(label(['通用校对','Proofread selection']),()=>run(false)),
    button(label(['批量校对','Proofread sheet']),()=>run(true)),
    button(label(['添加正词','Accept a word']),()=>add(false)),button(label(['添加错词','Add a misspelling']),()=>add(true)),
    button(label(['词库管理','Dictionary']),showList),button(label(['设置','Settings']),()=>{
      body.replaceChildren(proofOptions(app,settings,()=>{}));
      status.textContent='';
    }),button(label(['关闭','Close']),()=>app.popups.close(true)));
  body.append(element('small','muted',label(['通用校对检查选区，批量校对检查当前工作表。使用本机词典和自定义词库。',
    'Check the selection or the entire sheet using local and custom dictionaries.'])));
  panel.append(element('header','sheet-find-title',title),controls,body,status);
  app.popups.open(anchor,panel,true);
}
