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
import { reviewBlocks, reviewCommand, reviewEdits } from "./slide-review-text.js";
import { pptxReadingText } from '@mokrew/pptx-shared/pptx-reading-order';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { itemAt, records } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function slideReadingText(slide: Fields): string {
  return pptxReadingText(records(slide.elements));
}

type SpellingScope = {
  pages:Fields[]; current:number; settings:boolean;
  surface:()=>HTMLElement|null;
  choose:(language:string)=>void;
  replace:(command:SlideCommand)=>Promise<void>;
  locate:(index:number)=>void;
};
const wordPattern=/\p{L}[\p{L}\p{M}\p{N}'’\-]*/gu;

function underline(surface:HTMLElement|null,issues:Set<string>) {
  const highlights = CSS.highlights;
  if(!highlights)return;
  highlights.delete('office-slide-spelling');
  if(!surface || !issues.size)return;
  const ranges = new Highlight();
  const walker = document.createTreeWalker(surface,NodeFilter.SHOW_TEXT);
  for(let node=walker.nextNode();node;node=walker.nextNode()){
    if(!node.parentElement?.closest('.slide-text-paragraph,td'))continue;
    for(const match of (node.textContent??'').matchAll(wordPattern)){
      if(!issues.has(match[0]))continue;
      const range = new Range();
      range.setStart(node,match.index);
      range.setEnd(node,match.index+match[0].length);
      ranges.add(range);
    }
  }
  if(ranges.size)highlights.set('office-slide-spelling',ranges);
}

function correction(page:Fields,word:string,change:string) {
  let replaced=false;
  for(const block of reviewBlocks(page)){
    const edits=reviewEdits(block.paragraphs,value=>value.replace(wordPattern,token=>{
      if(replaced || token!==word)return token;
      replaced=true;
      return change;
    }));
    if(edits.length)return reviewCommand(block,edits);
  }
  return undefined;
}

export async function slideSpelling(app: Workbench, options: SpellingScope, language: string, signal: AbortSignal): Promise<void> {
  const service=window.mokrew?.checkSpelling;
  if(!service || signal.aborted)return;
  const local=(chinese:string,english:string)=>officeLabel(app,[chinese,english]);
  const title=local('拼写检查','Check spelling');
  const dialog=element('dialog','office-slide-spelling');
  dialog.setAttribute('aria-label',title);
  const status=element('div','office-slide-spelling-status');
  status.setAttribute('role','status');
  const results=element('ul','office-slide-spelling-list');
  const choose=element('select');
  choose.setAttribute('aria-label',local('设置拼写检查语言','Set proofing language'));
  const locales = new Set([language,'en-US','en-GB','fr-FR','de-DE','es-ES','it-IT','zh-CN','zh-TW']);
  for(const code of locales)choose.add(new Option(code,code));
  choose.value=language;
  const scope=element('select');
  scope.setAttribute('aria-label',local('拼写检查范围','Spelling scope'));
  scope.add(new Option(local('当前页','Current slide'),'page'));
  scope.add(new Option(local('全部幻灯片','All slides'),'all'));
  let turn=0;
  const close=()=>dialog.close();
  const stop=()=>{turn++;underline(null,new Set<string>());dialog.remove();signal.removeEventListener('abort',close)};
  dialog.addEventListener('close',stop,{once:true});
  signal.addEventListener('abort',close,{once:true});
  const check=async()=>{
    const run=++turn;
    const pages=options.pages.map((page,index)=>({page,index})).filter(({index})=>scope.value==='all'||index===options.current);
    const texts=pages.map(({page})=>new Set(slideReadingText(page).match(wordPattern)??[]));
    const words=[...new Set(texts.flatMap(tokens=>[...tokens]))].filter(word=>word.length<=128);
    const marked=new Set<string>();
    const refresh=()=>{
      underline(options.surface(),marked);
      const n=results.childElementCount;
      status.textContent=n?local('发现 '+n+' 个待校对词',n+' words to review'):local('未发现拼写问题','No spelling issues found');
    };
    results.replaceChildren();
    underline(null,marked);
    status.textContent=local('正在检查…','Checking…');
    try{
      for(let from=0;from<words.length;from+=96){
        const issues=await service(words.slice(from,from+96),choose.value);
        if(run!==turn || !dialog.open)return;
        for(const {word,suggestions} of issues){
          pages.forEach(({page,index},i)=>{
            if(!itemAt(texts, i).has(word))return;
            if(index===options.current)marked.add(word);
            const row=element('li');
            row.dataset.page=String(index+1);
            const jump=button(local('第 '+(index+1)+' 页','Slide '+(index+1)),()=>{close();options.locate(index)});
            const ignore=button(local('忽略','Ignore'),()=>{
              row.remove();
              if(index===options.current)marked.delete(word);
              refresh();
            });
            row.append(jump,element('strong','',word),ignore);
            for(const suggestion of suggestions){
              const command=correction(page,word,suggestion);
              const change=button(suggestion,()=>{
                if(command)app.act(async()=>{await options.replace(command);close();options.locate(index)});
              });
              change.disabled=!command;
              change.dataset.spellingSuggestion=suggestion;
              row.append(change);
            }
            results.append(row);
          });
        }
      }
      refresh();
    }catch(error){if(run===turn)status.textContent=error instanceof Error?error.message:String(error)}
  };
  choose.addEventListener('change',()=>{options.choose(choose.value);void check()});
  scope.addEventListener('change',()=>void check());
  const controls=element('div','office-row');
  controls.append(scope,choose,button(local('检查','Check'),()=>void check()));
  dialog.append(element('strong','',title),controls,status,results,button(app.tr('close'),close));
  document.body.append(dialog);
  dialog.showModal();
  if(options.settings)choose.focus();
  else await check();
}
