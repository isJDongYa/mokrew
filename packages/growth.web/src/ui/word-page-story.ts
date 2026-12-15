import { pageNumberText } from './word-page-number.js';
import { changes, openWordSettings, opt, wordCentimeters } from './word-settings.js';
import { wordDate } from './word-insert-tools.js';
import { button, element, input } from './dom.js';
import { records, object } from './office-ribbon.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';

type StoryKind = 'header' | 'footer';
type StoryType = 'default' | 'first' | 'even';
export type WordPageStory = { sectionId: string; story: StoryKind; type: StoryType };

export function wordPageStoryTarget(region: HTMLElement): WordPageStory | undefined {
  const sectionId = region.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection;
  const { wordStory: story, wordStoryType: type } = region.dataset;
  if (sectionId && (story === 'header' || story === 'footer') && (type === 'default' || type === 'first' || type === 'even')) {
    return { sectionId, story, type };
  }
}

export function wordPageNumberGallery(tools:OfficeTools, word:Fields, sectionId:string, enabled:boolean, area:StoryKind='footer') {
  return tools.action(['页码位置','Page number position'],'hash',
    anchor=>openWordPageNumbers(tools,anchor,word,sectionId,area),
    {disabled:!enabled || !records(word.sections).some(s=>s.id===sectionId)});
}

export function openWordPageNumbers(tools:OfficeTools,anchor:HTMLElement,word:Fields,sectionId:string,area:StoryKind,variant?:StoryType) {
  const sections=records(word.sections);
  const section=sections.find(s=>s.id===sectionId);
  if (!section) return;
  const layout=object(section.pageLayout);
  const title:Caption=variant ? ['页码设置','Page number settings'] : ['页码位置','Page number position'];
  const placement=(side:string|undefined,even:boolean)=>side==='inside' ? even?'right':'left' :
    side==='outside' ? even?'left':'right' : side;
  const variants = opt(['default','常规页','Regular pages']);
  if (section?.differentFirstPage) variants.push(...opt(['first','首页','First page']));
  if (word.evenAndOddHeaders) variants.push(...opt(['even','偶数页','Even pages']));
    openWordSettings(tools,anchor,title,[{name:['本节页码','Section page numbers'],fields:[
      {key:'story',title:['区域','Area'],value:area,options:opt(['header','页顶','Top of page'],['footer','页底','Bottom of page'])},
      {key:'side',title:['位置','Position'],value:variant?'keep':'center',options:opt(['keep','保留原位置','Keep position'],['left','左','Left'],['center','中','Center'],
        ['right','右','Right'],['inside','内侧','Inside'],['outside','外侧','Outside'],['remove','无页码','No page number'])},
      {key:'variant',title:['应用于本节','In this section'],value:variant??'default',options:variants,
        disabled:d=>d.side==='inside'||d.side==='outside'||d.side==='keep'},
      {key:'numberFormat',title:['编号格式','Number format'],value:layout.pageNumberFormat??'decimal',
        options:opt(['decimal','1, 2, 3','1, 2, 3'],['decimalZero','01, 02, 03','01, 02, 03'],['upperRoman','I, II, III','I, II, III'],
          ['lowerRoman','i, ii, iii','i, ii, iii'],['upperLetter','A, B, C','A, B, C'],['lowerLetter','a, b, c','a, b, c'],
          ['numberInDash','- 1 -, - 2 -','- 1 -, - 2 -']), disabled:d=>d.side==='remove'},
      {key:'numbering',title:['页码编号','Page numbering'],value:layout.pageNumberStart==null?'continue':'restart',
        options:opt(['continue','续前节','Continue from previous section'],['restart','重新编号','Start at']),disabled:d=>d.side==='remove'},
      {key:'start',title:['起始页码','Start at'],value:layout.pageNumberStart??1,type:'number',min:0,max:2147483647,step:1,
        required:true,disabled:d=>d.numbering!=='restart'||d.side==='remove'},
    ]}],(d,dirty)=>{
      const base={kind:'word.editPageStory',story:d.story,sectionId};
      if (d.side==='remove') return {...base,action:'deletePageNumbers',type:d.variant};
      const mirror=d.side==='inside'||d.side==='outside';
      const commands:Fields[]=[];
      const layoutChanges:Fields={};
      if (dirty.has('numberFormat')) layoutChanges.pageNumberFormat=d.numberFormat;
      if (dirty.has('numbering')||dirty.has('start')) layoutChanges.pageNumberStart=d.numbering==='restart'?Number(d.start):null;
      if (Object.keys(layoutChanges).length) commands.push({kind:'word.setSectionLayout',sectionId,...layoutChanges});
      if (d.side==='keep') return commands.length?changes(commands):undefined;
      if (mirror&&!word.evenAndOddHeaders) {
        for (const part of sections) for (const story of ['header','footer']) {
          const stories=records(part[story+'s']);
          if (stories.some(s=>s.type==='default'&&!s.inherited)&&!stories.some(s=>s.type==='even'))
            commands.push({...base,story,sectionId:part.id,action:'independent',type:'even',copyDefault:true});
        }
        commands.push({...base,action:'oddEven',enabled:true});
      }
      for (const type of mirror?['default','even']:[d.variant]) commands.push({...base,type,
        action:'insertPageNumber',alignment:placement(d.side,type==='even')});
      return changes(commands);
    },(node,d)=>{
      node.replaceChildren();
      const mirror=d.side==='inside'||d.side==='outside';
      for (const even of mirror?[true,false]:[d.variant==='even']) {
        const sheet=element('div','word-number-sample');
        sheet.style.alignItems=d.story==='header'?'start':'end';
        if (d.side!=='remove') {
          const value=d.numbering==='restart'?Number(d.start):2;
          const mark=element('strong','',pageNumberText(value+(mirror&&Boolean(value%2)===even?1:0),d.numberFormat));
          mark.style.textAlign=d.side==='keep'?'center':placement(d.side,even)??'center';
          sheet.append(mark);
        }
        node.append(sheet);
      }
      node.append(tools.label(d.side==='keep'?['仅调整本节页码格式或起始值。','Change numbering in this section without moving fields.']:d.side==='remove'?['仅删除本节所选区域的页码域，保留手工数字。','Remove PAGE fields only in this area of the section.']:
        mirror?['启用奇偶页不同，本节常规页和偶数页分别对齐。','Enable different even pages and align both sides in this section.']:
        ['替换本节所选区域的页码域。','Replace PAGE fields in this part of the section.']));
    });
}

export function wordStoryTab(tools:OfficeTools, target:WordPageStory, word:Fields, canVisit:(offset:number,bySection?:boolean)=>boolean,
  visit:(side:StoryKind,offset:number,bySection?:boolean)=>void, close:()=>void, paragraph=0) {
  const sections = records(word.sections);
  const index = sections.findIndex(section=>section.id === target.sectionId);
  const section = sections[index];
  if (!section) return;
  const command = (action:string,fields:Fields={})=>({kind:'word.editPageStory',...target,action,...fields});
  const link = (story:StoryKind, name:Caption)=>{
    const value = records(section[story === 'header'?'headers':'footers']).find(v=>v.type === target.type);
    const inherited = index > 0 && (!value || value.inherited === true);
    const action = tools.action(name,inherited?'link':'unlink',anchor=>{
      if (index <= 0) return;
      if (inherited) {
        tools.app.act(() => tools.dispatch(command('independent',{story})));
        return;
      }
      const replace = story === 'header' ? tools.label(['用上一节替换本节页眉','Replace this header with the previous header'])
        : tools.label(['用上一节替换本节页脚','Replace this footer with the previous footer']);
      tools.app.popups.menu(anchor,[
        {label: replace, run: () => tools.app.act(() => tools.dispatch(command('link',{story})))},
        {label: tools.label(['取消','Cancel']),run:()=>{}},
      ]);
    },{disabled:index<=0 || !!word.trackChanges,pressed:inherited});
    const excerpt = records(value?.blocks).map(block=>String(block.text??'')).join(' ').trim().slice(0,80);
    action.title = tools.label(index<=0?['首节没有前一节','No previous section']:inherited
      ? ['取消链接并保留上一节内容的副本','Unlink and keep a copy of the previous section']
      : ['链接后将用上一节内容替换本节'+(excerpt?'“'+excerpt+'”':''),'Linking replaces this section’s content'+(excerpt?' “'+excerpt+'”':'')]);
    return action;
  };
  const layout = object(section.pageLayout);
  const distance=(key:'headerDistance'|'footerDistance',value:number)=>{
    const margins=object(layout.margins);
    const top=Math.max(Number(margins.top??72),key==='headerDistance'?value:Number(layout.headerDistance??36));
    const bottom=Math.max(Number(margins.bottom??72),key==='footerDistance'?value:Number(layout.footerDistance??36));
    if (top+bottom>=Number(layout.height??792))
      throw new Error(tools.label(['页眉和页脚之间必须保留正文空间。','Leave space for text between the header and footer.']));
    return {kind:'word.setSectionLayout',sectionId:target.sectionId,[key]:value};
  };
  const distances = wordCentimeters(tools, [
    { name:['页眉距顶端（厘米）','Header from top (cm)'], value: Number(layout.headerDistance ?? 36),
      update:value=>distance('headerDistance',value) },
    { name:['页脚距底端（厘米）','Footer from bottom (cm)'], value: Number(layout.footerDistance ?? 36),
      update:value=>distance('footerDistance',value) },
  ],!word.trackChanges,.1);
  const tab = tools.tab('story',['页眉页脚工具','Header and footer'],
    tools.group(['导航','Navigation'],
      tools.action(['转到页眉','Go to header'],'panel-top',()=>visit('header',0),{pressed:target.story==='header'}),
      tools.action(['转到页脚','Go to footer'],'panel-bottom',()=>visit('footer',0),{pressed:target.story==='footer'}),
      tools.action(['前一节','Previous section'],'chevrons-left',()=>visit(target.story,-1,true),{disabled:!canVisit(-1,true)}),
      tools.action(['后一节','Next section'],'chevrons-right',()=>visit(target.story,1,true),{disabled:!canVisit(1,true)}),
      tools.action(['前一项','Previous'],'chevron-left',()=>visit(target.story,-1),{disabled:!canVisit(-1)}),
      tools.action(['后一项','Next'],'chevron-right',()=>visit(target.story,1),{disabled:!canVisit(1)})),
    tools.group(['节与变体','Section and variant'],link('header',['页眉同前节','Link header to previous']),link('footer',['页脚同前节','Link footer to previous']),
      tools.command(['首页不同','Different first page'],'file',command('firstPage',{enabled:!section.differentFirstPage}),{pressed:section.differentFirstPage===true}),
      tools.command(['奇偶页不同','Different odd and even pages'],'files',command('oddEven',{enabled:!word.evenAndOddHeaders}),{pressed:word.evenAndOddHeaders===true})),
    tools.group(['位置','Position'],distances,
      tools.command(['插入页码','Insert page number'],'hash',command('insertPageNumber',{paragraph})),
      wordPageNumberGallery(tools,word,target.sectionId,!word.trackChanges,target.story)),
    tools.group(['段落与域','Paragraph and fields'],
      tools.form(['页眉横线','Header rule'],'minus',[
        {id:'rule',label:['线型','Style'],value:'single',options:[['single',['单线','Single']],['double',['双线','Double']],
          ['dashed',['虚线','Dashed']],['none',['删除横线','Remove rule']]]},
      ],v=>command('decorate',{paragraph,rule:v.rule}),'position'),
      tools.form(['对齐制表位','Alignment tab'],'align-center',[
        {id:'tab',label:['对齐到页边距','Align to margins'],value:'right',options:[['left',['左','Left']],['center',['居中','Center']],['right',['右','Right']]]},
      ],v=>command('decorate',{paragraph,tab:v.tab}),'position'),
      tools.command(['插入动态日期','Insert dynamic date'],'calendar',command('decorate',{paragraph,field:'DATE',result:wordDate('yyyy-MM-dd')})),
      tools.command(['插入总页数','Insert page count'],'files',command('decorate',{paragraph,field:'NUMPAGES',result:'1'}))),
    tools.group(['关闭','Close'],tools.action(['返回正文','Return to text'],'x',close)));
  return {...tab,contextual:true};
}

export function openWordPageStory(host: HTMLElement, target: WordPageStory, current: () => Fields,
  local: (caption: Caption) => string, apply: (command: Fields) => Promise<void>, failed: (error: unknown) => void,
  focusPageNumber?: boolean): void {
  if (host.querySelector('.word-story-dialog[open]')) return;
  const title = local(target.story === 'header' ? ['页眉', 'Header'] : ['页脚', 'Footer']);
  const dialog = element('dialog', 'word-story-dialog editor-close-dialog');
  dialog.setAttribute('aria-label', title);
  dialog.dataset.wordStory = target.story;
  const bar = element('div', 'word-story-dialog-title');
  bar.append(element('strong', '', title), button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const form = element('fieldset', 'word-story-dialog-form');
  let type = target.type;
  let position = 0;
  let slot = 0;
  const choose = (label: Caption, values: { value: string; caption: string }[], selected: string,
    change: (value: string) => void) => {
    const caption = local(label);
    const row = element('label', 'word-story-field');
    row.append(element('span', '', caption));
    const select = element('select');
    select.setAttribute('aria-label', caption);
    for (const { value, caption } of values) select.add(new Option(caption, value, false, value === selected));
    select.addEventListener('change', () => change(select.value));
    row.append(select);
    return row;
  };
  const mutate = async (action: string, extra: Fields = {}) => {
    form.disabled = true;
    try {
      await apply({ ...target, type, kind: 'word.editPageStory', action, ...extra });
      if (dialog.isConnected) render();
    } catch (error) {
      failed(error);
    } finally {
      form.disabled = false;
    }
  };
  function render(): void {
    dialog.dataset.wordStoryType = type;
    const word = current();
    const sections = records(word.sections);
    const sectionIndex = sections.findIndex(item => item.id === target.sectionId);
    const section = sections[sectionIndex];
    if (!section) { dialog.close(); return }
    const story = records(section[target.story === 'header' ? 'headers' : 'footers']).find(item => item.type === type);
    const previous = sectionIndex > 0;
    const inherited = previous && (!story || story.inherited === true);
    const types: { value: StoryType; caption: string }[] = [
      { value: 'default', caption: local(['默认／奇数页', 'Default / odd pages']) },
      { value: 'first', caption: local(['首页', 'First page']) },
      { value: 'even', caption: local(['偶数页', 'Even pages']) },
    ];
    const status = element('div', 'word-story-status muted', local(['第 ' + (sectionIndex + 1) + ' 节', 'Section ' + (sectionIndex + 1)]));
    const variants = element('div', 'word-story-options');
    const toggle = (caption: Caption, checked: boolean, action: string) => {
      const name = local(caption);
      const field = element('label');
      const control = input(name, '', 'checkbox');
      control.setAttribute('aria-label', name);
      control.checked = checked;
      control.addEventListener('change', () => { void mutate(action, { enabled: control.checked }) });
      field.append(control, element('span', '', name));
      return field;
    };
    variants.append(toggle(['首页不同', 'Different first page'], section.differentFirstPage === true, 'firstPage'),
      toggle(['奇偶页不同', 'Different odd and even pages'], word.evenAndOddHeaders === true, 'oddEven'));
    const pageType = choose(['页面类型', 'Page type'], types, type, value => {
      if (value !== 'default' && value !== 'first' && value !== 'even') return;
      type = value;
      position = slot = 0;
      render();
    });
    const links = element('div', 'word-story-options');
    {
      const link = toggle(['链接到上一节', 'Link to previous section'], inherited, inherited ? 'independent' : 'link');
      link.querySelector('input')!.disabled = !previous;
      links.append(link);
    }
    const paragraphs = Array.isArray(story?.textParagraphs) ? story.textParagraphs as unknown[][] : [];
    const texts = paragraphs[position] ?? [];
    const value = texts[slot];
    const oldText = typeof value === 'string' ? value : '';
    const editRow = element('label', 'word-story-field');
    const editLabel = local(['内容', 'Contents']);
    const edit = input(editLabel, oldText);
    edit.setAttribute('aria-label', editLabel);
    const applyText = button(local(['应用文字', 'Apply text']), () => { void mutate('setText', { paragraph: position, slot, text: edit.value }) });
    applyText.disabled = true;
    edit.addEventListener('input', () => { applyText.disabled = edit.value === oldText });
    edit.addEventListener('keydown', event => {
      if (event.key === 'Enter' && !event.isComposing && !applyText.disabled) applyText.click();
    });
    editRow.append(element('span', '', editLabel), edit);
    const actionBar = element('div', 'word-story-actions');
    const pageNumber = button(local(['插入页码字段', 'Insert page number field']), () => { void mutate('insertPageNumber', { paragraph: position }) });
    pageNumber.dataset.wordStoryPageNumber = '';
    actionBar.append(applyText, pageNumber);
    form.replaceChildren(status, variants, pageType, links);
    if (paragraphs.length > 1) form.append(choose(['段落', 'Paragraph'], paragraphs.map((_, index) => ({
      value: String(index), caption: String(index + 1),
    })), String(position), value => { position = Number(value); slot = 0; render() }));
    if (texts.length > 1) form.append(choose(['文字片段', 'Text segment'], texts.map((value, index) => ({
      value: String(index), caption: String(index + 1) + ' · ' + String(value).trim().slice(0, 36),
    })), String(slot), value => { slot = Number(value); render() }));
    form.append(editRow, actionBar);
  }
  dialog.append(bar, form);
  host.append(dialog);
  dialog.addEventListener('close', () => dialog.remove(), { once: true });
  dialog.showModal();
  render();
  form.querySelector<HTMLElement>(focusPageNumber ? '[data-word-story-page-number]' : '.word-story-field input')?.focus();
}
