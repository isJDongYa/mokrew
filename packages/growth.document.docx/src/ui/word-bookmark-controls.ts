import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element } from '@mokrew/workbench/ui/elements';
import { records, stringValue, type Fields } from '@mokrew/contracts/field-values';

// Keep the original selection captured by the insert form. Only an explicit
// navigation action may move it while the user is looking up existing names.
export function bookmarkControls(tools:OfficeTools, word:Fields, navigate?: (name:string)=>void) {
  return (form:HTMLFormElement,read:()=>Record<string,string>) => {
    const input=form.querySelector('input')!;
    const submit=form.querySelector<HTMLButtonElement>('button[type=submit]')!;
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
      const reload=()=>{
        list.replaceChildren();
        for (const mark of marks) {
          const name=stringValue(mark.name);
          if (!name || !show.checked && name.startsWith('_')) continue;
          const option=new Option(name,name);
          option.disabled=!mark.endParagraphId || mark.columnIssue==='empty';
          list.add(option);
        }
        list.selectedIndex=Array.from(list.options).findIndex(o=>!o.disabled);
        go.disabled=!list.value;
      };
      show.addEventListener('change',reload);
      list.addEventListener('change',()=>{go.disabled=!list.value});
      list.addEventListener('dblclick',locate);
      reload();
      if (marks.some(item=>stringValue(item.name).startsWith('_'))) form.insertBefore(caption,submit);
      form.insertBefore(list,submit);
      form.insertBefore(go,submit);
    }
    return undefined;
  };
}
