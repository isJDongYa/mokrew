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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { wordFieldBookmark } from '@mokrew/docx-shared/field-syntax';
import { button, element, field } from '@mokrew/workbench/ui/elements';
import { records, stringValue, type Fields } from '@mokrew/contracts/field-values';

type BookmarkTools = Pick<WordTools,'app'|'label'> & {
  dispatch(command: WordCommand<'word.renameBookmark' | 'word.deleteBookmark'>):Promise<void>;
};
export function bookmarkActions(tools:BookmarkTools, word:Fields, selected:()=>Fields|undefined) {
  const rename=button(tools.label(['重命名书签','Rename bookmark']),event=>{
    const mark=selected();
    if (!mark) return;
    if (!(event.currentTarget instanceof HTMLElement)) return;
    tools.app.form(event.currentTarget.getBoundingClientRect(),[
      {id:'name',label:tools.label(['书签名','Bookmark name']),value:stringValue(mark.name),selectText:true},
    ],values=>tools.dispatch({kind:'word.renameBookmark',bookmarkId:stringValue(mark.id),name:stringValue(values.name)}));
  },'pencil');
  const remove=button(tools.label(['删除书签','Delete bookmark']),event=>{
    const mark=selected();
    if (!mark) return;
    const name=stringValue(mark.name);
    const refs=records(word.fields).filter(f=>wordFieldBookmark(stringValue(f.instruction))?.name.toLowerCase()===name.toLowerCase()).length;
    if (!(event.currentTarget instanceof HTMLElement)) return;
    tools.app.popups.menu(event.currentTarget.getBoundingClientRect(),[{
      label:tools.label(['确认删除，受影响的引用域','Confirm deletion, affected fields'])+' · '+refs,
      run:()=>tools.app.act(()=>tools.dispatch({kind:'word.deleteBookmark',bookmarkId:stringValue(mark.id)})),
    }],{caption:name});
  },'trash-2');
  return [rename,remove];
}

// Keep the original selection captured by the insert form. Only an explicit
// navigation action may move it while the user is looking up existing names.
export function bookmarkControls(tools:WordTools, word:Fields, navigate?: (name:string)=>void) {
  return (form:HTMLFormElement,read:()=>Record<string,string>) => {
    const input=form.querySelector('input');
    if (!input) return;
    const submit=form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!submit) return;
    const marks=records(word.bookmarks).filter(item=>item.shadowedBy===undefined);
    const names=new Set(marks.map(item=>stringValue(item.name).toLowerCase()));
    const issue=element('span','form-popover-error');
    issue.setAttribute('role','alert');
    submit.textContent=tools.label(['添加','Add']);
    const validate=()=>{
      const name=read().text?.trim() ?? '';
      const valid=/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(name);
      const duplicate=names.has(name.toLowerCase());
      submit.disabled=!valid||duplicate;
      issue.hidden=!name || !submit.disabled;
      input.setAttribute('aria-invalid',String(!issue.hidden));
      issue.textContent=issue.hidden?'':duplicate
        ? tools.label(['已有同名书签，请换一个名称。','This bookmark name is already in use.'])
        : tools.label(['用字母或下划线开头，限 40 个字母、数字或下划线。',
          'Start with a letter or underscore. Use up to 40 letters, numbers or underscores.']);
    };
    input.addEventListener('input',validate);
    input.addEventListener('change',validate);
    form.insertBefore(issue,submit);
    validate();
    if (navigate && marks.length) {
      const list=element('select','word-bookmark-list');
      list.setAttribute('aria-label',tools.label(['已有书签','Existing bookmarks']));
      list.size=Math.min(marks.length,6);
      const show=element('input');show.type='checkbox';
      const caption=element('label');
      caption.append(show,tools.label(['隐藏书签','Hidden bookmarks']));
      const locate=()=>{
        const name=list.value;
        if (!name) return;
        tools.app.popups.close();
        queueMicrotask(()=>navigate(name));
      };
      const go=button(tools.label(['定位','Go to']),locate);
      const order=element('select');
      const sort=tools.label(['排序方式','Sort by']);
      order.setAttribute('aria-label',sort);
      order.append(new Option(tools.label(['位置','Location']),'position'),new Option(tools.label(['名称','Name']),'name'));
      const actions=element('div','actions');
      const edits=bookmarkActions(tools,word,()=>marks.find(mark=>mark.name===list.value));
      actions.append(go,...edits);
      const enable=()=>{for (const action of [go,...edits]) action.disabled=!list.value};
      const reload=()=>{
        const previous=list.value;
        list.replaceChildren();
        const items=order.value==='position'?marks:[...marks].sort((a,b)=>
          stringValue(a.name).localeCompare(stringValue(b.name),tools.app.language,{numeric:true}));
        for (const mark of items) {
          const name=stringValue(mark.name);
          if (!name || !show.checked && name.startsWith('_')) continue;
          const option=new Option(name,name);
          option.disabled=!mark.endParagraphId || mark.columnIssue==='empty';
          list.add(option);
        }
        list.value=previous;
        if (!list.value) list.selectedIndex=Array.from(list.options).findIndex(o=>!o.disabled);
        enable();
      };
      order.addEventListener('change',reload);
      show.addEventListener('change',reload);
      list.addEventListener('change',enable);
      list.addEventListener('dblclick',locate);
      reload();
      if (marks.some(item=>stringValue(item.name).startsWith('_'))) form.insertBefore(caption,submit);
      form.insertBefore(field(sort,order),submit);
      form.insertBefore(list,submit);
      form.insertBefore(actions,submit);
    }
    return undefined;
  };
}
