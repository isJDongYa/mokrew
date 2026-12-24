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
import { pageStoryParagraphId } from './word-paragraphs.js';
import { optionalField, isList, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordWorkbench } from './word-workbench.js';
import type { WordPaperRange } from './word-paper-input.js';
import { wordFragmentStart, wordSourceOffset } from './word/render/word-paragraph-flow.js';
import { openWordPageNumbers, openWordPageStory, pageNumberBoundary, paperPageNumbers, wordPageStoryTarget,
  wordStoryTab, type WordPageStory, type WordStorySurface } from './word-page-story.js';

export type WordPageStoryEdit = { target:WordPageStory; page:number; field?:number; hideLayout?:boolean };

type WordStoryHost = {
  host: HTMLElement;
  documentRoot: HTMLElement;
  app: Workbench;
  wordView: WordWorkbench;
  word(): Fields;
  editing(): WordPageStoryEdit | undefined;
  pages(): HTMLElement[];
  page(): number;
  section(): string | undefined;
  wordEditable(): boolean;
  wordFocusElement(): HTMLElement | undefined;
  currentWordRange(): WordPaperRange | undefined;
  paragraphIndex(id:string): number | undefined;
  register(id:string,block:Fields,target:WordPageStory,index:number): void;
  select(id:string,offset:number): void;
  enter(region:HTMLElement,editing:WordPageStoryEdit,id:string,offset:number): void;
  close(): void;
  openPage(page:number): void;
  layout(): void;
  edit(command: WordCommand<'word.editPageStory' | 'word.setSectionLayout'>): Promise<void>;
};

export function createWordPageEditor(context:WordStoryHost) {
  const { host, app, documentRoot, wordView, currentWordRange, wordEditable, wordFocusElement } = context;
  const local = (caption: Caption) => officeLabel(app,caption);
  const canEdit = (word:Fields) => wordEditable() && !word.trackChanges && !obj(obj(word.settings).documentProtection).enforcement;
  function enterWordPageStory(region:HTMLElement, target:WordPageStory, point?:Pick<MouseEvent,'clientX'|'clientY'>, revealNumber=false) {
    if (!canEdit(context.word())) return;
    const page = Number(region.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
    const offset = point && window.document.caretRangeFromPoint(point.clientX, point.clientY);
    const storyParagraphs = [...region.querySelectorAll('p')];
    const number = revealNumber ? region.querySelector<HTMLElement>('[data-word-page-field="PAGE"]') : undefined;
    const selected = number ? storyParagraphs.find(node=>node.contains(number)) : offset && storyParagraphs.find(node => node.contains(offset.startContainer));
    const index = selected ? storyParagraphs.indexOf(selected) : 0;
    const position = selected && offset ? wordSourceOffset(selected, { node: offset.startContainer, offset: offset.startOffset }) : 0;
    const field = number ?? (point && window.document.elementFromPoint(point.clientX,point.clientY)?.closest<HTMLElement>('[data-word-page-field="PAGE"]'));
    const at = field ? [...region.querySelectorAll('[data-word-page-field="PAGE"]')].indexOf(field) : -1;
    const editing = {target, page:page || context.page(), field:at, ...optionalField('hideLayout', context.editing()?.hideLayout)};
    context.enter(region,editing,pageStoryParagraphId(target,index),position);
  }

  const wordNumbers:WordStorySurface={
    settings:target=>editPageStory(target.story,target),
    current:story=>{
      const wordStoryEdit = context.editing();
      if(wordStoryEdit&&(!story||story===wordStoryEdit.target.story))return {...wordStoryEdit.target,page:wordStoryEdit.page};
      const paper=wordStoryEdit?context.pages()[wordStoryEdit.page-1]:
        wordFocusElement()?.closest<HTMLElement>('.office-page')??context.pages()[context.page()-1];
      const region=paper?.querySelector<HTMLElement>('[data-word-story="'+(story??'footer')+'"]');
      const target=region&&wordPageStoryTarget(region);
      if(target&&paper)return {...target,page:Number(paper.dataset.documentPage)};
      return undefined;
    },
    boundary:(page,sectionId)=>{
      const sheet=context.pages()[page-1];
      if(!sheet||sheet.dataset.wordSection!==sectionId)return;
      if(context.pages()[page-2]?.dataset.wordSection!==sectionId)return [];
      const start=sheet.querySelector<HTMLElement>(':scope > :is(p,table,.word-section-flow)');
      const first=start?.matches('.word-section-flow')?start.querySelector<HTMLElement>('p[data-paragraph],table'):start;
      if(first)return pageNumberBoundary(context.word(),first,wordFragmentStart(first));
      return undefined;
    },
    reveal:(story,sectionId,page,mirror)=>{
      if(!wordEditable())return;
      const region=(p?:HTMLElement)=>{
        if(p?.dataset.wordSection!==sectionId)return;
        const area=p.querySelector<HTMLElement>('[data-word-story="'+story+'"]');
        if(mirror&&area?.dataset.wordStoryType==='first')return;
        if(area?.querySelector('[data-word-page-field="PAGE"]'))return area;
        return undefined;
      };
      const next=region(context.pages()[page-1])??context.pages().map(region).find(Boolean);
      const target=next&&wordPageStoryTarget(next);
      if(next&&target)enterWordPageStory(next,target,undefined,true);
    },
  };

  function tab(word:Fields) {
    const edit=context.editing();
    if (edit && canEdit(word)) {
      const sections=list(word.sections);
      const current=sections.findIndex(section=>section.id===edit.target.sectionId);
      const region = (side:WordPageStory['story'],offset:number,bySection=false)=>{
        const selector='[data-word-story="'+side+'"]';
        if (!bySection) {
          // Parity padding has a physical page number but no editable page story.
          let page = edit.page - 1 + offset;
          while (offset && context.pages()[page]?.hasAttribute('data-blank-section-page')) page += offset;
          return context.pages()[page]?.querySelector<HTMLElement>(selector);
        }
        const id=sections[current+offset]?.id;
        if (!id) return;
        const pages=context.pages().filter(page=>page.dataset.wordSection===id && page.querySelector(selector));
        const preferred=pages.find(page=>page.querySelector(selector)?.getAttribute('data-word-story-type')===edit.target.type);
        return (preferred??pages[0])?.querySelector<HTMLElement>(selector);
      };
      const story = wordStoryTab(wordView,edit.target,word,(delta,bySection)=>!!region(edit.target.story,delta,bySection),(side,delta,bySection)=>{
        const next = region(side,delta,bySection);
        const target = next && wordPageStoryTarget(next);
        if (next && target) {
          const page=context.pages().findIndex(p=>p.contains(next));
          if (page>=0) { context.openPage(page+1); enterWordPageStory(next,target) }
        }
      },context.close,wordNumbers,context.paragraphIndex(currentWordRange()?.start.paragraphId??'')??0,()=>{
        const point=currentWordRange()?.start;
        const paragraph=point && context.paragraphIndex(point.paragraphId);
        return paragraph !== undefined && point ? {paragraph,fieldOffset:point.offset} : undefined;
      });
      return story;
    }
    return undefined;
  }

  function openWordStory(story:WordPageStory['story'],focusPageNumber?:boolean,onPaper?:boolean) {
    const word = context.word();
    if (onPaper && canEdit(word)) {
      // A short page may be visible next to the caret's page. Use the
      // paragraph that owns the insertion point ahead of the scroll index.
      const paper = wordFocusElement()?.closest<HTMLElement>('.office-page')
        ?? context.pages()[context.page() - 1];
      const region = paper?.querySelector<HTMLElement>('[data-word-story="' + story + '"]');
      const target = region && wordPageStoryTarget(region);
      if (region && target && target.sectionId === context.section()) {
        enterWordPageStory(region, target);
        return;
      }
    }
    editPageStory(story, undefined, focusPageNumber);
  }
  function editPageStory(story: WordPageStory['story'], page?: WordPageStory, focusPageNumber?: boolean): void {
    if (!wordEditable()) return;
    const region = documentRoot.querySelector<HTMLElement>('.office-page[data-document-page="' + context.page() + '"] [data-word-story="' + story + '"]');
    const onPage = region && wordPageStoryTarget(region);
    const target = page ?? (onPage && onPage.sectionId === context.section()
      ? onPage : { sectionId: context.section() ?? 'word:section:0', story, type: 'default' });
    openWordPageStory(host, target, context.word, local, context.edit,
      error => app.act(() => { throw error }), focusPageNumber);
  }

  function mountWordPageStoryEditor(pages: readonly HTMLElement[]): void {
    const editing = context.editing();
    const word = context.word();
    const editable = canEdit(word);
    documentRoot.toggleAttribute('data-word-story-editing', Boolean(editing && editable));
    if (!editing || !editable) return;
    // A first/even-page switch changes which part owns this sheet. Resolve
    // that part before looking for the old variant elsewhere in the section.
    const here = pages[editing.page - 1]?.querySelector<HTMLElement>('[data-word-story="' + editing.target.story + '"]');
    const current = here && wordPageStoryTarget(here);
    if (current && current.sectionId === editing.target.sectionId && current.type !== editing.target.type) {
      editing.target = current;
      delete editing.field;
      context.select(pageStoryParagraphId(current, 0), 0);
    }
    const { target, page } = editing;
    const selector = '[data-word-story="' + target.story + '"][data-word-story-type="' + target.type + '"]';
    const matches = (page: HTMLElement | undefined) => {
      const region = page?.querySelector<HTMLElement>(selector);
      return region && wordPageStoryTarget(region)?.sectionId === target.sectionId ? region : undefined;
    };
    const region = matches(pages[page - 1]) ?? pages.map(matches).find(Boolean);
    if (!region) {
      documentRoot.removeAttribute('data-word-story-editing');
      return;
    }
    editing.page = pages.findIndex(sheet => sheet.contains(region)) + 1;
    // Labels are presentation only. Keep them out of story text, caret
    // offsets, accessibility names for the editable runs and print output.
    for (const sheet of pages) for (const block of sheet.querySelectorAll<HTMLElement>(':scope > [data-word-story]')) {
      block.dataset.wordStoryLabel = local(block.dataset.wordStory === 'header' ? ['页眉','Header'] : ['页脚','Footer']);
    }
    region.dataset.wordStoryActive = '';
    const sections = list(word.sections);
    const sectionIndex = sections.findIndex(item => item.id === target.sectionId);
    const section = sections[sectionIndex];
    const story = list(section?.[target.story === 'header' ? 'headers' : 'footers']).find(item => item.type === target.type);
    const paragraphs = [...region.querySelectorAll<HTMLElement>('p')];
    if (!paragraphs.length) {
      const blank = element('p');
      blank.append(element('br'));
      region.append(blank);
      paragraphs.push(blank);
    }
    const models: Fields[] = [];
    const collect = (blocks: Fields[]) => {
      for (const block of blocks) {
        if (block.type === 'paragraph') models.push(block);
        for (const row of list(block.rows)) for (const cell of list(row.cells)) collect(list(cell.blocks));
      }
    };
    collect(list(story?.blocks));
    for (const [index, node] of paragraphs.entries()) {
      const id = pageStoryParagraphId(target, index);
      const block = models[index] ?? { type:'paragraph', text: node.textContent, runs: [] };
      node.dataset.paragraph = id;
      node.dataset.wordPaperText = '';
      context.register(id,block,target,index);
    }
    const name = local(target.story === 'header' ? ['页眉', 'Header'] : ['页脚', 'Footer']);
    const variant = target.type === 'first' ? local(['首页', 'First page']) : target.type === 'even' ? local(['偶数页', 'Even pages'])
      : word.evenAndOddHeaders === true ? local(['奇数页', 'Odd pages']) : '';
    const sectionName = sectionIndex >= 0 ? local(['第 ' + (sectionIndex + 1) + ' 节', 'Section ' + (sectionIndex + 1)]) : '';
    const linked = sectionIndex > 0 && (!story || story.inherited === true);
    const inherited = linked ? local(['与上一节相同', 'Same as previous']) : '';
    const linkedSections = story?.partPath && sections.flatMap((owner,i) =>
      list(owner[target.story === 'header' ? 'headers' : 'footers']).some(s=>s.partPath===story.partPath) ? [i+1] : []);
    const sharing = isList(linkedSections) && linkedSections.length>1
      ? local(['将同步修改第 '+linkedSections.join('、')+' 节', 'Edits apply to sections '+linkedSections.join(', ')]) : '';
    const label = element('span', 'word-story-editor-label', [name, sectionName, variant, inherited, sharing].filter(Boolean).join(' · '));
    label.contentEditable = 'false';
    const close = button(local(['关闭页眉页脚编辑', 'Close header and footer editing']), context.close, 'x');
    close.contentEditable = 'false';
    const tools = element('div', 'word-story-editor-controls');
    tools.contentEditable = 'false';
    tools.append(label);
    {
      const keep = local(['链接到上一节', 'Link to previous section']);
      const changeLink = button(keep, () => app.act(async () => {
        if (context.editing() !== editing || !changeLink.isConnected || !canEdit(context.word())) return;
        changeLink.disabled = true;
        try {
          await context.edit({ ...target, kind: 'word.editPageStory', action: linked ? 'independent' : 'link' });
        } finally {
          changeLink.disabled = false;
        }
      }), linked ? 'link' : 'unlink');
      changeLink.setAttribute('aria-pressed', String(linked));
      if (!linked && sectionIndex > 0) {
        const excerpt = list(story?.blocks).map(block=>text(block.text)).join(' ').trim().slice(0,80);
        changeLink.title = local(['链接后将用上一节内容替换本节'+(excerpt?'“'+excerpt+'”':''),
          'Linking replaces this section’s content'+(excerpt?' “'+excerpt+'”':'')]);
      }
      if (sectionIndex <= 0) {
        changeLink.disabled = true;
        changeLink.title = local(['首节没有前一节','No previous section']);
      }
      changeLink.addEventListener('pointerdown', event => event.preventDefault());
      tools.append(changeLink);
    }
    tools.append(button(local(['页眉页脚设置','Header and footer settings']),()=>editPageStory(target.story,target),'settings'),close);
    region.append(tools);
    const fields = [...region.querySelectorAll<HTMLElement>('[data-word-page-field="PAGE"]')];
    {
      const margin = element('div','word-story-margin');
      margin.contentEditable = 'false';
      const layout = button(local(['段落布局','Paragraph layout']),()=>{
        context.layout();
      },'align-left');
      const menu = button(local(['段落布局菜单','Paragraph layout menu']),()=>{
        const index = context.paragraphIndex(currentWordRange()?.start.paragraphId ?? '');
        menu.setAttribute('aria-expanded','true');
        app.popups.menu(menu,[{
          label:local(['清除段落布局','Clear paragraph layout']),
          disabled:index === undefined || !models[index],
          run:()=>{
            if (index === undefined || !margin.isConnected || context.editing() !== editing) return;
            const paragraphFormat={leftIndent:null,rightIndent:null,startIndent:null,endIndent:null,firstLineIndent:null,hangingIndent:null,
              spaceBefore:null,spaceAfter:null,spaceBeforeAuto:null,spaceAfterAuto:null,lineRule:null,
              lineSpacing:null,alignment:null,snapToGrid:null};
            app.act(()=>context.edit({kind:'word.editPageStory',...target,paragraph:index,
              action:'decorate',paragraphFormat}));
          },
        },{
          label:local(['隐藏段落布局按钮','Hide paragraph layout button']),
          run:()=>{ editing.hideLayout=true; margin.remove() },
        }],{onClose:()=>menu.setAttribute('aria-expanded','false')});
      },'chevron-down');
      menu.setAttribute('aria-haspopup','menu');menu.setAttribute('aria-expanded','false');
      margin.append(layout,menu);
      if (!editing.hideLayout) region.append(margin);
      if (!fields.length) {
        const split=wordNumbers.boundary(editing.page,target.sectionId);
        const insert=paperPageNumbers(wordView.tools,word,wordNumbers,split?.length===0,split);
        insert.contentEditable='false';
        region.append(insert);
      }
      for (const control of region.querySelectorAll<HTMLElement>('.word-story-margin,.word-paper-number-trigger')) {
        control.onpointerdown=event=>{event.preventDefault();event.stopPropagation()};
        control.ondblclick=event=>event.stopPropagation();
      }
    }
    if (fields.length) {
      const controls = element('div','word-page-number-actions');
      controls.contentEditable = 'false';
      controls.hidden = true;
      const valid = () => context.editing() === editing && controls.isConnected && !controls.hidden && canEdit(context.word());
      const number = button(local(['重新编号','Restart numbering']),()=>{
        if (!valid()) return;
        app.form(number.getBoundingClientRect(),[{id:'start',label:local(['本节起始页码（留空续前节）','First page in section (blank to continue)']),
          type:'number',value:String(obj(section?.pageLayout).pageNumberStart ?? 1)}],async values=>{
          if (valid()) await context.edit({kind:'word.setSectionLayout',sectionId:target.sectionId,
            pageNumberStart:values.start?.trim()?Number(values.start):null});
        });
      });
      const remove = button(local(['删除页码','Remove page numbers']),()=>{
        if (!valid()) return;
        app.popups.menu(remove.getBoundingClientRect(),[{
          label:local(['仅删除本节此类'+name+'中的页码','Remove PAGE fields only in this section and variant'])+' · '+(variant||name),
          run:()=>{ if(valid()) app.act(()=>context.edit({kind:'word.editPageStory',...target,action:'deletePageNumbers'})) },
        },{
          label:local(['删除本节全部页码','Remove all page numbers in this section']),
          run:()=>{ if(valid()) app.act(()=>context.edit({kind:'word.editPageStory',...target,action:'deletePageNumbers',scope:'section'})) },
        },{
          label:local(['删除全文页码','Remove page numbers from the whole document']),
          run:()=>{ if(valid()) app.act(()=>context.edit({kind:'word.editPageStory',...target,action:'deletePageNumbers',scope:'document'})) },
        }]);
      });
      const settings=button(local(['页码设置','Page number settings']),()=>{
        if(valid()) openWordPageNumbers(wordView.tools,settings,word,target.sectionId,target.story,target.type);
      });
      controls.append(number,settings,remove);
      controls.onpointerdown = event=>{event.preventDefault();event.stopPropagation()};
      region.append(controls);
      const show = (index:number)=>{
        editing.field=index;
        const field=fields[index];
        controls.hidden=!field;
        if (!field) return;
        let left=Math.max(0,Math.min(region.clientWidth-controls.offsetWidth,field.offsetLeft));
        let top=target.story==='header'?field.offsetTop+field.offsetHeight+4:field.offsetTop-controls.offsetHeight-4;
        // The page number commands and the story label share the strip above
        // a footer. Leave the link, settings and close buttons reachable.
        if(top<0 && left+controls.offsetWidth+4>tools.offsetLeft){
          const beside=tools.offsetLeft-controls.offsetWidth-4;
          if(beside>=0)left=beside;
          else top=-tools.offsetHeight-controls.offsetHeight-4;
        }
        controls.style.left=left+'px';
        controls.style.top=top+'px';
      };
      region.addEventListener('pointerdown',event=>{
        if (event.target instanceof Element && !controls.contains(event.target)) {
      const field=event.target.closest<HTMLElement>('[data-word-page-field="PAGE"]');
      show(field ? fields.indexOf(field) : -1);
    }
      });
      if (editing.field !== undefined) show(editing.field);
    }
  }

  return { enter:enterWordPageStory, open:openWordStory, numbers:wordNumbers, tab, mount:mountWordPageStoryEditor };
}
