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
import { type WordFieldRequest } from './word-field-controller.js';
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { chapterMoves } from '@mokrew/docx-shared/chapter-move';
import { optionalField, records, stringValue, object } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

export function createWordOutlineTools(root:HTMLElement,tools:WordTools,toggle:()=>void,contents:(anchor:HTMLElement)=>void) {
  let enabled = false, first = false, formatted = true, limit = 10;
  // A headings-only outline can be shorter than the viewport. Keep the desired
  // caret offset across that clamp, until the user scrolls or changes paragraph.
  let anchor:{id:string;desired:number;scroll:number;height:number}|undefined;
  function repaint(id:string) {
    const row=root.querySelector<HTMLElement>('[data-word-layout=outline] p[data-paragraph="'+CSS.escape(id)+'"]');
    const viewport=root.getBoundingClientRect();
    const offset=()=>row ? row.getBoundingClientRect().top-viewport.top : 0;
    const prior=anchor?.id===id && anchor.height===viewport.height && Math.abs(anchor.scroll-root.scrollTop)<1
      ? anchor.desired:undefined;
    const desired=prior??(row?.getClientRects().length ? offset():undefined);
    paint();
    if(!row || desired===undefined || desired<0 || desired>=viewport.height) {
      anchor=undefined;
      return;
    }
    if(row.getClientRects().length)root.scrollTop+=offset()-desired;
    anchor={id,desired,height:viewport.height,scroll:root.scrollTop};
  }
  const choices = Array.from({length:9},(_,i)=>[String(i+1),[String(i+1)+' 级','Level '+(i+1)]] as const);
  function paint(page = root.querySelector<HTMLElement>('[data-word-layout=outline]')) {
    if (!page || !enabled) return;
    page.toggleAttribute('data-first-line',first);
    page.toggleAttribute('data-hide-format',!formatted);
    for (const block of page.querySelectorAll<HTMLElement>('.word-outline-group,:scope > :not(.word-outline-group),.word-outline-body > :not(.word-outline-group)')) {
      const level = Number(block.querySelector<HTMLElement>(':scope > summary > p')?.dataset.wordOutlineLevel ?? 10);
      block.toggleAttribute('data-level-hidden',level > limit);
    }
  }
  function tab(word:Fields, id:string, canWrite:boolean, refresh:()=>void, settle:(command:WordFieldRequest)=>Promise<WordDocumentEditCommand>) {
    const blocks = records(word.blocks);
    const index = blocks.findIndex(block=>block.id===id && block.type==='paragraph');
    const block = blocks[index];
    const level = typeof block?.outlineLevel==='number' ? block.outlineLevel : 9;
    const allowed = block && !block.parentContentControlId && canWrite && !word.trackChanges && !object(object(word.settings).documentProtection).enforcement;
    const moves = allowed ? chapterMoves(word) : undefined;
    const change = (outlineLevel:number)=>allowed && outlineLevel>=0 && outlineLevel<=9 && outlineLevel!==level
      ? {kind:'word.setParagraphFormat' as const,paragraphId:id,paragraphFormat:{outlineLevel}}:undefined;
    function movement(name:Caption,glyph:string,step:-1 | 1) {
      const button = tools.command(name,glyph,moves?.adjacent(id,step));
      button.title=tools.label(button.disabled?['只能在本节同级标题之间移动','Move between peer headings in this section only']
        :['连同下级标题和正文一起移动','Move with subheadings and body text']);
      return button;
    }
    const tables=records(word.contentsTables);
    const updateContents=tools.form(['更新目录','Update contents'],'refresh-cw',[
      {id:'id',label:['目录','Contents'],value:stringValue(tables[0]?.id),options:tables.map((table,i)=>
        [stringValue(table.id),['目录 '+(i+1),'Table of contents '+(i+1)]] as const)},
      {id:'scope',label:['更新范围','Update scope'],value:'all',options:[
        ['all',['更新整个目录','Entire table']],['pages',['只更新页码','Page numbers only']]]},
    ],allowed&&tables.length?values=>{
      if (tables.find(t=>t.id===values.id)?.locked) throw new Error(tools.label(['目录已锁定','Table of contents is locked']));
      return settle({kind:'word.updateHeadingContents',...optionalField('tableId',values.id),...optionalField('scope',values.scope)});
    }:undefined,'position');
    const focusGroup=()=>{
      const paragraph=root.querySelector<HTMLElement>('[data-word-layout=outline] p[data-paragraph="'+CSS.escape(id)+'"]');
      return paragraph?.closest<HTMLDetailsElement>('.word-outline-group');
    };
    const group=focusGroup();
    const update = () => { repaint(id); refresh() };
    const expand = (open:boolean)=>{
      for (const group of root.querySelectorAll<HTMLDetailsElement>('.word-outline-group')) group.open=open;
    };
    return {...tools.tab('word-outline',['大纲工具','Outlining'],
      tools.group(['大纲级别','Outline level'],
        tools.command(['提升到首级','Promote to level 1'],'chevrons-left',change(0)),
        tools.command(['提升大纲级别','Promote'],'chevron-left',change(level-1)),
        tools.command(['降低大纲级别','Demote'],'chevron-right',change(level+1)),
        tools.select(['段落级别','Paragraph level'],String(level+1),[...choices,['10',['正文','Body text']]],allowed?value=>{
          const cmd=change(Number(value)-1);
          if (cmd) tools.app.act(()=>tools.dispatch(cmd));
        }:undefined),tools.command(['转为正文','Body text'],'pilcrow',change(9))),
      tools.group(['章节','Chapters'],movement(['上移章节','Move chapter up'],'arrow-up',-1),movement(['下移章节','Move chapter down'],'arrow-down',1),
        tools.action(['展开章节','Expand chapter'],'plus',()=>{if(group)group.open=true},{disabled:!group}),
        tools.action(['折叠章节','Collapse chapter'],'minus',()=>{if(group)group.open=false},{disabled:!group}),
        tools.action(['全部展开','Expand all'],'chevrons-down',()=>expand(true)),tools.action(['全部折叠','Collapse all'],'chevrons-up',()=>expand(false))),
      tools.group(['显示','Show'],tools.select(['显示级别','Show level'],String(limit),[...choices,['10',['显示全部','Show all']]],value=>{limit=Number(value);update()}),
        tools.action(['只显示首行','First line only'],'rows-2',()=>{first=!first;update()},{pressed:first}),
        tools.action(['显示格式','Show formatting'],'type',()=>{formatted=!formatted;update()},{pressed:formatted})),
      tools.group(['目录','Contents'],updateContents,tools.action(['转到目录','Go to table of contents'],'list-tree',contents)),
      tools.group(['关闭','Close'],tools.action(['关闭大纲','Close outline'],'x',toggle))),contextual:true};
  }
  return {tab,paint,enabled:()=>enabled,toggle:()=>{enabled=!enabled;anchor=undefined}};
}
