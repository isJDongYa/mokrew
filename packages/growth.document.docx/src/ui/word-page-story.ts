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
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { wordMenuBranch, type WordMenuEntry } from './word-native-menu.js';
import { wordSplitButton } from './word-split-button.js';
import { pageNumberText } from '@mokrew/docx-shared/note-numbering';
import { wordChapterNumbers } from '@mokrew/docx-shared/chapter-numbering';
import { changes, flag, openWordSettings, opt, wordCentimeters } from './word-settings.js';
import { chooseWordPicture } from './word-picture.js';
import type { WordWorkbench } from './word-workbench.js';
import { wordDate } from './word-insert-tools.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { stringValue, optionalField, itemAt, isList, records, object, strings, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

type StoryKind = 'header' | 'footer';
type StoryAction = WordCommand<'word.editPageStory'>['action'];
type StoryFields = Partial<Omit<WordCommand<'word.editPageStory'>,'action'|'kind'>>;
type StoryType = 'default' | 'first' | 'even';
export type WordPageStory = { sectionId: string; story: StoryKind; type: StoryType };

export function wordPageStoryTarget(region: HTMLElement): WordPageStory | undefined {
  const sectionId = region.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection;
  const { wordStory: story, wordStoryType: type } = region.dataset;
  if (sectionId && (story === 'header' || story === 'footer') && (type === 'default' || type === 'first' || type === 'even')) {
    return { sectionId, story, type };
  }
  return undefined;
}

export type WordStorySurface = {
  settings(target:WordPageStory):void;
  current(story?:StoryKind): (WordPageStory & { page:number }) | undefined;
  boundary(page:number,sectionId:string):WordDocumentEditCommand[]|undefined;
  reveal(story:StoryKind,sectionId:string,page:number,mirror:boolean):void;
};

export function wordInsertHeader(tools:WordTools,word:Fields,surface:WordStorySurface|undefined,
  enabled:boolean,open:()=>void) {
  const title:Caption=['页眉','Header'];
  const trigger=tools.action(title,'panel-top',open);
  return wordMenuBranch(trigger,(section,activate)=>{
    const actions:WordMenuEntry[]=[{section,group:tools.label(['页眉和页脚','Headers and footers']),
      label:tools.label(title),run:()=>activate(trigger)}];
    const current=surface?.current('header');
    if(!current)return actions;
    const {type,sectionId}=current;
    const sections=records(word.sections);
    const index=sections.findIndex(s=>s.id===sectionId);
    if(index<0)return actions;
    const source=records(sections[index]?.headers).find(s=>s.type===type);
    const paragraphs=records(source?.blocks).filter(b=>b.type==='paragraph');
    // A rule belongs to the page's own header variant, never the body caret.
    const edges=paragraphs.map(p=>object(object(object(p.paragraphFormat).borders).bottom));
    const last=edges.findLastIndex(b=>!!b.style&&b.style!=='none'&&b.style!=='nil');
    const edge=edges[last];
    const paragraph=last>=0?last:Math.max(0,paragraphs.length-1);
    const color=typeof edge?.color==='string'&&/^#[0-9a-f]{6}$/iu.test(edge.color)?edge.color:'#000000';
    const where=tools.label(['第 '+(index+1)+' 节','Section '+(index+1)])+' · '+tools.label(
      type==='first'?['首页页眉','First page header']:type==='even'?['偶数页页眉','Even page header']:
        word.evenAndOddHeaders?['奇数页页眉','Odd page header']:['页眉','Header']);
    const linked=source?.inherited?tools.label([' · 同前节',' · Linked to previous']):'';
    const caption:Caption=['页眉横线颜色','Header rule color'];
    actions.push({section,group:tools.label(['页眉横线','Header rule']),subgroup:tools.label(caption),
      label:tools.label(['更多颜色','More colors']),disabled:!enabled||!!word.trackChanges,run:()=>{
        openWordSettings(tools,trigger,caption,[{name:[where+linked,where+linked],fields:[
          {key:'ruleColor',title:['横线颜色','Rule color'],type:'color',value:color},
        ]}],v=>{
          if(!v.ruleColor||edge&&color.toLowerCase()===v.ruleColor.toLowerCase())return;
          return {kind:'word.editPageStory' as const,sectionId,story:'header',type,action:'decorate',paragraph,
            ...(!edge?{rule:'single'}:{}),ruleColor:v.ruleColor};
        },(node,v)=>{
          const line=element('div');
          line.style.borderBottom='2px solid '+v.ruleColor;
          node.replaceChildren(element('span','',where+linked),line);
          if(!edge)node.append(tools.label(['确认后将在页眉中添加单线。','Confirm to add a single line to the header.']));
        });
      }});
    return actions;
  });
}

const placement=(side:string|undefined,even:boolean)=>side==='inside' ? even?'right':'left' :
  side==='outside' ? even?'left':'right' : side;

// Both the gallery and the detailed dialog must submit the same atomic edit.
function numberCommands(word:Fields,base:{kind:'word.editPageStory';sectionId:string;story:StoryKind},variant:string,side:string|undefined) {
  const commands: WordDocumentEditCommand[]=[];
  const mirror=side==='inside'||side==='outside';
  if (mirror&&!word.evenAndOddHeaders) {
    for (const part of records(word.sections)) for (const story of ['header','footer'] as const) {
      const stories=records(part[story+'s']);
      if (stories.some(s=>s.type==='default'&&!s.inherited)&&!stories.some(s=>s.type==='even'))
        commands.push({...base,story,sectionId:stringValue(part.id),action:'independent',type:'even',copyDefault:true});
    }
    commands.push({...base,action:'oddEven',enabled:true});
  }
  for (const type of mirror?['default','even']:[variant]) commands.push({...base,type,
    action:'insertPageNumber',...optionalField('alignment',placement(side,type==='even'))});
  return commands;
}

function numberPosition(section:Fields,story:StoryKind,type:StoryType,evenAndOdd:boolean) {
  const alignment=(slot:StoryType)=>{
    const source=records(section[story+'s']).find(s=>s.type===slot);
    const line=records(source?.blocks).find(p=>records(p.runs).some(run=>run.field==='PAGE'));
    return line ? object(line.paragraphFormat).alignment ?? 'left' : undefined;
  };
  if(type!=='first'&&evenAndOdd){
    const odd=alignment('default'),even=alignment('even');
    if(odd==='left'&&even==='right')return 'inside';
    if(odd==='right'&&even==='left')return 'outside';
  }
  return alignment(type);
}

export function wordNumberPresets(tools:WordTools,word:Fields,surface:WordStorySurface,enabled:boolean,arrow=false) {
  const name=tools.label(['页码预设','Page number presets']);
  const controls=()=>{
    const target=surface.current();
    const section=records(word.sections).find(s=>s.id===target?.sectionId);
    if(!target||!section)return;
    const {sectionId,page,type}=target;
    const positions=[['left','左侧','left'],['center','中间','center'],['right','右侧','right'],
      ['inside','内侧','inside'],['outside','外侧','outside']] as const;
    const at=(story:StoryKind)=>numberPosition(section,story,type,!!word.evenAndOddHeaders);
    const other=target.story==='header'?'footer':'header';
    const current=at(target.story)?target.story:at(other)?other:target.story;
    const apply=(story:StoryKind,side:string)=>{
      const base={kind:'word.editPageStory' as const,sectionId,story};
      tools.app.act(async()=>{
        await tools.dispatch(changes(numberCommands(word,base,type,side)));
        surface.reveal(story,sectionId,page,side==='inside'||side==='outside');
      });
    };
    const settings=(documentWide=false)=>openWordPageNumbers(tools,trigger,word,sectionId,current,type,
      surface.boundary(page,sectionId),documentWide);
    const erase=()=>tools.app.act(()=>tools.dispatch({kind:'word.editPageStory',story:current,sectionId,type,action:'deletePageNumbers'}));
    return {positions,at,current,apply,settings,erase};
  };
  const trigger=tools.action(['页码预设','Page number presets'],arrow?'chevron-down':'hash',anchor=>{
    const options=controls();
    if(!options)return;
    const {positions,at,current,apply,settings,erase}=options;
    const panel=element('div','menu word-number-presets');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',name);
    panel.append(element('span','',tools.label(['预设样式','Presets'])));
    const grid=element('div','word-number-grid');
    panel.append(grid);
    const close=()=>tools.app.popups.close();
    for(const story of ['header','footer'] as const) {
      const top=story==='header';
      const selected=at(story);
      for(const [side,zh,en] of positions) {
        const title=tools.label([(top?'页眉':'页脚')+zh,(top?'Header ':'Footer ')+en]);
        const mirror=side==='inside'||side==='outside';
        const tile=button(title,()=>{
          close();
          apply(story,side);
        });
        tile.dataset.story=story;
        tile.dataset.position=side;
        tile.setAttribute('aria-pressed',String(current===story&&selected===side));
        const sample=element('span','word-number-preview');
        sample.setAttribute('aria-hidden','true');
        for(const even of mirror?[true,false]:[false]){
          const sheet=element('span');
          const mark=element('span','',even?'2':'1');
          mark.style.textAlign=placement(side,even)??'center';
          sheet.append(mark);
          sample.append(sheet);
        }
        tile.prepend(sample);
        grid.append(tile);
      }
    }
    const more=button(tools.label(['页码…','Page numbers…']),()=>{
      close();
      settings();
    });
    const remove=button(tools.label(['删除页码','Remove page numbers']),()=>{
      close();
      erase();
    });
    const empty=element('span','word-number-blank');
    empty.setAttribute('aria-hidden','true');
    remove.prepend(empty);
    remove.disabled=!at(current);
    remove.title=tools.label(['仅移除本节当前页型的'+(current==='footer'?'页脚':'页眉')+'页码，保留普通文字',
      'Remove PAGE fields from this '+current+' variant in this section only']);
    remove.setAttribute('aria-pressed',String(remove.disabled));
    panel.append(more,remove);
    const buttons=[...grid.querySelectorAll('button')];
    panel.addEventListener('keydown',event=>{
      const index=buttons.findIndex(button=>button===event.target);
      const delta=({ArrowUp:-5,ArrowDown:5,ArrowLeft:-1,ArrowRight:1})[event.key];
      if(index<0||!delta)return;
      event.preventDefault();
      event.stopPropagation();
      buttons[index+delta]?.focus();
    });
    tools.app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>{
      trigger.setAttribute('aria-expanded','false');
    });
    trigger.setAttribute('aria-expanded','true');
    (buttons.find(b=>b.dataset.story===current&&b.ariaPressed==='true')??buttons[0])?.focus({preventScroll:true});
  },{disabled:!enabled,compact:arrow});
  trigger.setAttribute('aria-haspopup','dialog');
  trigger.setAttribute('aria-expanded','false');
  return wordMenuBranch(trigger,section=>{
    const options=controls();
    if(!options)return [];
    const {positions,at,current,apply,settings,erase}=options;
    const group=tools.label(['页码','Page number']);
    const entries:WordMenuEntry[]=[{
      section,group,label:tools.label(['无页码','No page number']),disabled:!at(current),run:erase,
    }];
    for(const story of ['header','footer'] as const) {
      const top=story==='header';
      for(const [side,zh,en] of positions) {
        const suffix=({left:'居左',right:'居右',center:'居中',inside:zh,outside:zh})[side];
        const label=tools.label([(top?'顶端':'底端')+suffix,(top?'Top ':'Bottom ')+en]);
        entries.push({section,group,label,separated:side==='left',checked:at(story)===side,run:()=>apply(story,side)});
      }
    }
    entries.push({section,group,label:tools.label(['页码…','Page numbers…']),separated:true,run:()=>settings(true)});
    return entries;
  });
}

export function wordPageNumberGallery(tools:WordTools, word:Fields, sectionId:string, enabled:boolean, area:StoryKind='footer') {
  return tools.action(['页码位置','Page number position'],'hash',
    anchor=>openWordPageNumbers(tools,anchor,word,sectionId,area),
    {disabled:!enabled || !records(word.sections).some(s=>s.id===sectionId)});
}

export function openWordPageNumbers(tools:WordTools,anchor:HTMLElement,word:Fields,sectionId:string,area:StoryKind,
  variant?:StoryType,boundary?: WordDocumentEditCommand[],documentWide=false) {
  const sections=records(word.sections);
  const section=sections.find(s=>s.id===sectionId);
  if (!section) return;
  const layout=object(section.pageLayout);
  const title:Caption=variant ? ['页码设置','Page number settings'] : ['页码位置','Page number position'];
  const variants = opt(['default','常规页','Regular pages']);
  if (section?.differentFirstPage) variants.push(...opt(['first','首页','First page']));
  if (word.evenAndOddHeaders) variants.push(...opt(['even','偶数页','Even pages']));
  const scopes=opt(['document','整篇文档','Whole document']);
  if(boundary)scopes.push(...opt(['following','本页及之后','This page onwards']));
  scopes.push(...opt(['section','本节','This section']));
  const chapterOptions=opt(['off','不含章节号','No chapter number']);
  for(let i=1;i<=9;i++)chapterOptions.push(...opt([String(i),'标题 '+i,'Heading '+i]));
  const blocks=records(word.blocks);
  const exampleIds=blocks.slice(Number(section.startBlockIndex),Number(section.endBlockIndex)).map(p=>String(p.id));
  openWordSettings(tools,anchor,title,[{name:['页码设置','Page numbering'],fields:[
      {key:'scope',title:['应用范围','Apply to'],value:documentWide?'document':'section',options:scopes},
      {key:'story',title:['区域','Area'],value:area,options:opt(['header','页顶','Top of page'],['footer','页底','Bottom of page'])},
      {key:'side',title:['位置','Position'],value:variant?'keep':'center',options:opt(['keep','保留原位置','Keep position'],['left','左','Left'],['center','中','Center'],
        ['right','右','Right'],['inside','内侧','Inside'],['outside','外侧','Outside'],['remove','无页码','No page number'])},
      {key:'variant',title:['应用于本节','In this section'],value:variant??'default',options:variants,
        disabled:d=>d.scope!=='section'||d.side==='inside'||d.side==='outside'||d.side==='keep'},
      {key:'numberFormat',title:['编号格式','Number format'],value:layout.pageNumberFormat??'decimal',
        options:opt(['decimal','1, 2, 3','1, 2, 3'],['decimalZero','01, 02, 03','01, 02, 03'],['upperRoman','I, II, III','I, II, III'],
          ['lowerRoman','i, ii, iii','i, ii, iii'],['upperLetter','A, B, C','A, B, C'],['lowerLetter','a, b, c','a, b, c'],
          ['chineseCounting','一、二、三','一, 二, 三'],['chineseLegalSimplified','壹、贰、叁','壹, 贰, 叁'],
          ['decimalFullWidth','１、２、３','１, ２, ３'],['decimalEnclosedCircle','①、②、③','①, ②, ③'],
          ['numberInDash','- 1 -, - 2 -','- 1 -, - 2 -']), disabled:d=>d.side==='remove'},
      {key:'chapterStyle',title:['章节起始样式','Chapter starts with'],value:layout.pageChapterStyle??'off',
        options:chapterOptions,disabled:d=>d.side==='remove'},
      {key:'chapterSeparator',title:['章节分隔符','Chapter separator'],value:layout.pageChapterSeparator??'hyphen',
        options:opt(['hyphen','‑','‑'],['period','.','.'],['colon',':',':'],['enDash','–','–'],['emDash','—','—']),
        disabled:d=>d.chapterStyle==='off'||d.side==='remove'},
      {key:'numbering',title:['页码编号','Page numbering'],value:layout.pageNumberStart==null?'continue':'restart',
        options:opt(['continue','续前节','Continue from previous section'],['restart','重新编号','Start at']),disabled:d=>d.side==='remove'},
      {key:'start',title:['起始页码','Start at'],value:layout.pageNumberStart??1,type:'number',min:0,max:2147483647,step:1,
        required:true,disabled:d=>d.numbering!=='restart'||d.side==='remove'},
    ]}],(d,dirty)=>{
      const renumber=dirty.has('numbering')||dirty.has('start');
      // Other sections can use a different format even when the chosen value
      // equals the current section's default.
      const format=dirty.has('numberFormat')||renumber&&d.scope!=='section'?d.numberFormat:undefined;
      const restart=renumber?d.numbering==='restart'?Number(d.start):null:undefined;
      const chapter=dirty.has('chapterStyle')||dirty.has('chapterSeparator')
        ? {pageChapterStyle:d.chapterStyle==='off'?null:Number(d.chapterStyle),
          pageChapterSeparator:d.chapterStyle==='off'?null:d.chapterSeparator} : undefined;
      if(d.side==='keep'&&format===undefined&&restart===undefined&&!chapter)return;
      if ((d.story!=='header'&&d.story!=='footer') || !d.variant || !d.side || !d.scope) return;
    const actions=scopedNumbers(word,sections.indexOf(section),d.story,d.variant,d.side,d.scope,boundary,format,restart,chapter);
      if(actions.length)return changes(actions);
      return undefined;
    },(node,d)=>{
      node.replaceChildren();
      const mirror=d.side==='inside'||d.side==='outside';
      const chapter=d.chapterStyle==='off'?undefined:wordChapterNumbers(blocks,{...section,pageLayout:{
        pageChapterStyle:Number(d.chapterStyle),pageChapterSeparator:d.chapterSeparator,
      }})?.(exampleIds,'').current;
      for (const even of mirror?[true,false]:[d.variant==='even']) {
        const sheet=element('div','word-number-sample');
        sheet.style.alignItems=d.story==='header'?'start':'end';
        if (d.side!=='remove') {
          const value=d.numbering==='restart'?Number(d.start):2;
          const mark=element('strong','',(chapter??'')+pageNumberText(value+(mirror&&Boolean(value%2)===even?1:0),d.numberFormat));
          mark.style.textAlign=d.side==='keep'?'center':placement(d.side,even)??'center';
          sheet.append(mark);
        }
        node.append(sheet);
      }
      const label=scopes.find(([value])=>value===d.scope)?.[1];
      if(label)node.append(element('strong','',tools.label(label)));
      if(d.side!=='remove'&&d.chapterStyle!=='off'&&!chapter)node.append(element('span','',tools.label([
        '本节没有匹配的编号标题，页码将省略章节号。','No matching numbered heading in this section. The page number will omit the chapter.',
      ])));
      node.append(tools.label(d.side==='keep'?['仅调整页码格式或起始值，保留页码位置。','Change numbering without moving fields.']:
        d.side==='remove'?['删除所选区域的页码域，保留手工数字。','Remove PAGE fields in the selected area, preserving literal numbers.']:
        mirror?['启用奇偶页不同，常规页和偶数页分别对齐。','Enable different even pages and align both sides.']:
        ['替换所选区域的页码域。','Replace PAGE fields in the selected area.']));
    });
}

export function wordStoryTab(view:WordWorkbench, target:WordPageStory, word:Fields, canVisit:(offset:number,bySection?:boolean)=>boolean,
  visit:(side:StoryKind,offset:number,bySection?:boolean)=>void, close:()=>void, numbers:WordStorySurface, paragraph=0,
  insertionPoint?:()=>{paragraph:number;fieldOffset:number}|undefined) {
  const {tools}=view;
  const sections = records(word.sections);
  const index = sections.findIndex(section=>section.id === target.sectionId);
  const section = sections[index];
  if (!section) return;
  const command = <Action extends StoryAction>(action:Action, fields:StoryFields={}) =>
    ({...target,kind:'word.editPageStory' as const,...fields,action});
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
        {label: replace, run: () => tools.app.act(() => tools.dispatch(command('link',{story,discardDetached:true})))},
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
    return {kind:'word.setSectionLayout' as const,sectionId:target.sectionId,[key]:value};
  };
  const distances = wordCentimeters(tools, [
    { name:['页眉距顶端（厘米）','Header from top (cm)'], value: Number(layout.headerDistance ?? 36),
      update:value=>distance('headerDistance',value) },
    { name:['页脚距底端（厘米）','Footer from bottom (cm)'], value: Number(layout.footerDistance ?? 36),
      update:value=>distance('footerDistance',value) },
  ],!word.trackChanges,.1);
  const options = tools.action(['页眉页脚选项','Header and footer options'],'settings',anchor=>{
    openWordSettings(tools,anchor,['页眉页脚选项','Header and footer options'],[{
      name:['页面类型','Page type'],fields:[
        flag('first',['首页不同','Different first page'],section.differentFirstPage===true),
        flag('even',['奇偶页不同','Different odd and even pages'],word.evenAndOddHeaders===true),
      ],
    }],(draft,dirty)=>{
      const edits: WordDocumentEditCommand[]=[];
      if (dirty.has('first')) edits.push(command('firstPage',{enabled:draft.first==='true'}));
      if (dirty.has('even')) edits.push(command('oddEven',{enabled:draft.even==='true'}));
      return edits.length ? changes(edits) : undefined;
    },node=>{node.textContent=tools.label(['首页设置仅影响第 '+(index+1)+' 节，奇偶页设置对整篇文档生效。',
      'First page applies to section '+(index+1)+'. Odd and even pages apply to the document.'])});
  },{disabled:!!word.trackChanges});
  const picture:HTMLButtonElement = tools.menu(['图片','Picture'],'image',word.trackChanges?[]:[{
    label:tools.label(['本地图片…','Local picture…']),
    run:()=>chooseWordPicture(view,picture,{},data=>{
      const width=Number(data.width),height=Number(data.height);
      const scale=Math.min(1,144/width,36/height);
      tools.app.act(()=>tools.dispatch(command('decorate',{paragraph,picture:{...data,width:width*scale,height:height*scale}})));
    }),
  }]);
  const dates=tools.action(['日期和时间','Date and time'],'calendar',anchor=>{
    const point=insertionPoint?.();
    const now=new Date();
    const masks=['yyyy-MM-dd','yyyy年M月d日','yyyy/MM/dd','yyyy-MM-dd HH:mm','HH:mm:ss','HH:mm'];
    openWordSettings(tools,anchor,['日期和时间','Date and time'],[{
      name:['日期和时间','Date and time'],fields:[
        {key:'mask',title:['显示格式','Format'],value:itemAt(masks, 0),options:masks.map(mask=>[mask,[wordDate(mask,now),wordDate(mask,now)]] as const)},
        flag('update',['自动更新','Update automatically'],true),
      ],
    }],v=>command('decorate',{paragraph,...point,field:'DATE',...optionalField('dateFormat',v.mask),result:wordDate(v.mask ?? itemAt(masks,0)),fixed:v.update!=='true'}),
    (node,v)=>{node.textContent=wordDate(v.mask ?? itemAt(masks,0),now)+' · '+(v.update==='true'?v.mask:tools.label(['固定文字','Plain text']))});
  },{disabled:!!word.trackChanges});
  const automatic = tools.menu(['自动图文集','AutoText'],'hash',[
    tools.item(['－ 页码 －','– Page number –'],command('decorate',{paragraph,pageText:'dash'})),
    tools.item(['第 X 页','Page X'],command('decorate',{paragraph,pageText:'current'})),
    tools.item(['共 Y 页','Y pages'],command('decorate',{paragraph,pageText:'total'})),
    tools.item(['第 X 页 共 Y 页','Page X of Y'],command('decorate',{paragraph,pageText:'both'})),
  ]);
  const switchStory=(story:StoryKind)=>{
    const header=story==='header',glyph=header?'panel-top':'panel-bottom';
    const edit=()=>visit(story,0);
    const title:Caption=header?['删除页眉','Delete header']:['删除页脚','Delete footer'];
    const slots=(part:Fields)=>records(part[story+'s']);
    const remove=()=>openWordSettings(tools,main,title,[{name:title,fields:[
      {key:'scope',title:['删除范围','Remove from'],value:'variant',options:opt(
        ['variant','本节当前页型','Current page type in this section'],['section','本节所有页型','All page types in this section'],
        ['document','整篇文档','Entire document'])},
    ]}],v=>{
      const owners=v.scope==='document' ? sections.slice().reverse() : [section];
      const edits=owners.flatMap(part=>slots(part).filter(source=>v.scope!=='variant'||source.type===target.type)
        .map(source=>command('clearStory',{story,sectionId:stringValue(part.id),type:stringValue(source.type)})));
      if (!edits.length) throw new Error(tools.label(['所选范围内没有可删除的内容。','Nothing to remove in this range.']));
      return changes(edits);
    },(node,v)=>{
      const variant=target.type==='first'?'首页':target.type==='even'?'偶数页':word.evenAndOddHeaders?'奇数页':'常规页';
      const range=v.scope==='document'?'整篇文档':'第 '+(index+1)+' 节'+(v.scope==='variant'?' · '+variant:' · 所有页型');
      node.textContent=tools.label([range+'。将清除所选范围内的'+(header?'页眉':'页脚')+'文字、页码和对象，正文不变。',
        'Remove text, page numbers and objects in this range. Body text is unchanged.']);
    });
    const main=tools.action(header?['转到页眉','Go to header']:['转到页脚','Go to footer'],glyph,edit,{pressed:target.story===story});
    return wordSplitButton(main,
      tools.menu(header?['页眉菜单','Header menu']:['页脚菜单','Footer menu'],glyph,[
        {label:tools.label(header?['编辑页眉','Edit header']:['编辑页脚','Edit footer']),run:edit},
        {label:tools.label(title),run:remove,disabled:!!word.trackChanges||!sections.some(part=>slots(part).length)},
        {label:tools.label(['页眉页脚设置','Header and footer settings']),run:()=>numbers.settings({...target,story})},
      ],true,'position'));
  };
  const tab = tools.tab('story',['页眉页脚工具','Header and footer'],
    tools.group(['导航','Navigation'],
      switchStory('header'),switchStory('footer'),
      tools.action(['前一节','Previous section'],'chevrons-left',()=>visit(target.story,-1,true),{disabled:!canVisit(-1,true)}),
      tools.action(['后一节','Next section'],'chevrons-right',()=>visit(target.story,1,true),{disabled:!canVisit(1,true)}),
      tools.action(['前一项','Previous'],'chevron-left',()=>visit(target.story,-1),{disabled:!canVisit(-1)}),
      tools.action(['后一项','Next'],'chevron-right',()=>visit(target.story,1),{disabled:!canVisit(1)})),
    tools.group(['节与变体','Section and variant'],link('header',['页眉同前节','Link header to previous']),link('footer',['页脚同前节','Link footer to previous']),
      tools.command(['首页不同','Different first page'],'file',command('firstPage',{enabled:!section.differentFirstPage}),{pressed:section.differentFirstPage===true}),
      tools.command(['奇偶页不同','Different odd and even pages'],'files',command('oddEven',{enabled:!word.evenAndOddHeaders}),{pressed:word.evenAndOddHeaders===true})),
    tools.group(['位置','Position'],distances,
      tools.command(['插入页码','Insert page number'],'hash',command('insertPageNumber',{paragraph})),
      wordNumberPresets(tools,word,numbers,!word.trackChanges),
      wordPageNumberGallery(tools,word,target.sectionId,!word.trackChanges,target.story)),
    tools.group(['段落与域','Paragraph and fields'],
      tools.form(['页眉横线','Header rule'],'minus',[
        {id:'rule',label:['线型','Style'],value:'single',options:[['single',['单线','Single']],['double',['双线','Double']],
          ['dotted',['点线','Dotted']],['dashed',['虚线','Dashed']],['dotDash',['点划线','Dash-dot']],
          ['triple',['三线','Triple']],['thickThinMediumGap',['上粗下细','Thick over thin']],['thinThickMediumGap',['上细下粗','Thin over thick']],
          ['wave',['单波浪线','Wave']],['doubleWave',['双波浪线','Double wave']],['dashDotStroked',['斜纹','Slanted dash']],
          ['threeDEmboss',['立体线','Embossed']],['none',['无线型','No line']]]},
        {id:'color',label:['横线颜色','Rule color'],value:'#000000',type:'color'},
      ],v=>command('decorate',{paragraph,...optionalField('rule',v.rule),...optionalField('ruleColor',v.color)}),'position'),
      tools.form(['对齐制表位','Alignment tab'],'align-center',[
        {id:'tab',label:['对齐到页边距','Align to margins'],value:'right',options:[['left',['左','Left']],['center',['居中','Center']],['right',['右','Right']]]},
      ],v=>command('decorate',{paragraph,...optionalField('tab',v.tab)}),'position'),
      tools.command(['插入动态日期','Insert dynamic date'],'calendar',command('decorate',{paragraph,field:'DATE',result:wordDate('yyyy-MM-dd')})),
      tools.command(['插入总页数','Insert page count'],'files',command('decorate',{paragraph,field:'NUMPAGES',result:'1'}))),
    tools.group(['选项','Options'],options,automatic,picture,dates),
    tools.group(['关闭','Close'],tools.action(['返回正文','Return to text'],'x',close)));
  return {...tab,contextual:true};
}

export function openWordPageStory(host: HTMLElement, target: WordPageStory, current: () => Fields,
  local: (caption: Caption) => string, apply: (command: WordCommand<'word.editPageStory'>) => Promise<void>, failed: (error: unknown) => void,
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
  type Change = {action:'oddEven'|'firstPage'|'link'|'independent';enabled:boolean}
    | {action:'setText';paragraph:number;slot:number;text:string}
    | {action:'insertPageNumber';paragraph:number};
  const mutate = async (change:Change) => {
    form.disabled = true;
    try {
      await apply({ ...target, type, kind:'word.editPageStory', ...change });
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
    const toggle = (caption: Caption, checked: boolean, action: 'firstPage'|'oddEven'|'link'|'independent') => {
      const name = local(caption);
      const field = element('label');
      const control = input(name, '', 'checkbox');
      control.setAttribute('aria-label', name);
      control.checked = checked;
      control.addEventListener('change', () => { void mutate({action,enabled: control.checked}) });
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
      const check=link.querySelector('input');
      if(check)check.disabled = !previous;
      links.append(link);
    }
    const paragraphs = isList(story?.textParagraphs) ? story.textParagraphs : [];
    const paragraph = paragraphs[position];
    const texts = strings(paragraph) ? paragraph : [];
    const oldText = texts[slot] ?? '';
    const editRow = element('label', 'word-story-field');
    const editLabel = local(['内容', 'Contents']);
    const edit = input(editLabel, oldText);
    edit.setAttribute('aria-label', editLabel);
    const applyText = button(local(['应用文字', 'Apply text']), () => { void mutate({action:'setText',paragraph:position,slot,text:edit.value}) });
    applyText.disabled = true;
    edit.addEventListener('input', () => { applyText.disabled = edit.value === oldText });
    edit.addEventListener('keydown', event => {
      if (event.key === 'Enter' && !event.isComposing && !applyText.disabled) applyText.click();
    });
    editRow.append(element('span', '', editLabel), edit);
    const actionBar = element('div', 'word-story-actions');
    const pageNumber = button(local(['插入页码字段', 'Insert page number field']), () => { void mutate({action:'insertPageNumber',paragraph:position}) });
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

// Reuse the page boundary instead of combining a manual break with a new
// next-page section. The fragment start is measured before the break is removed.
export function pageNumberBoundary(word:Fields,first:HTMLElement|undefined,start:number):WordDocumentEditCommand[]|undefined {
  const paragraphId=first?.dataset.paragraph;
  if(!first||!paragraphId)return;
  const blocks=records(word.blocks);
  const index=blocks.findIndex(p=>p.id===paragraphId);
  const paragraph=blocks[index],previous=blocks[index-1];
  if(!paragraph||paragraph.parentContentControlId)return;
  const ops: WordDocumentEditCommand[]=[];
  let offset=start;
  if(first.dataset.wordHardBreakBefore==='page'){
    if(first.dataset.wordHardBreakParagraph!==paragraphId)return;
    const id=first.dataset.wordHardBreakOrdinal;
    if(id!==undefined){
      const ordinal=Number(id);
      const mark=records(paragraph.runs).find(run=>run.hardBreakOrdinal===ordinal&&object(run.break).kind==='page');
      if(!mark||typeof mark.text!=='string'||mark.text.length>offset)return;
      offset-=mark.text.length;
      ops.push({kind:'word.deleteHardBreak' as const,paragraphId,ordinal,breakType:'page'});
    }else ops.push({kind:'word.setParagraphFormat' as const,paragraphId,paragraphFormat:{pageBreakBefore:false}});
  }
  const boundary=offset===0&&previous?.type==='paragraph'&&!previous.parentContentControlId
    ? {afterParagraphId:stringValue(previous.id)} : {paragraphId,offset};
  ops.push({kind:'word.insertSectionBreak' as const,...boundary,sectionStart:'nextPage'});
  return ops;
}

// A boundary is empty on the first page of a section and unavailable when
// no editable body fragment owns the top of this page. Never move an edit
// onto another page if the anchor cannot be resolved.
function scopedNumbers(word:Fields,index:number,story:StoryKind,variant:string,side:string,scope:string,
  boundary?: WordDocumentEditCommand[],format?:string,start?:number|null,chapter?:Fields):WordDocumentEditCommand[] {
  const sections=records(word.sections);
  if(!sections[index]||scope==='following'&&!boundary)return [];
  const split=scope==='following'&&!!boundary?.length;
  const commands: WordDocumentEditCommand[]=split?[...boundary]:[];
  const mirror=side==='inside'||side==='outside';
  const first=scope==='document'?0:index;
  let even=!!word.evenAndOddHeaders;
  // The newly inserted section inherits its neighbours' page stories. If
  // mirroring is enabled, copy the real later owners using their shifted ids.
  const owners=split?sections.map((s,i)=>i<=index?s:{...s,id:'word:section:'+(i+1)}):sections;
  for(let i=first;i<(scope==='section'?first+1:sections.length);i++){
    const section=itemAt(sections, i);
    const layout=object(section.pageLayout);
    const sectionId='word:section:'+(i+Number(split));
    const base={kind:'word.editPageStory' as const,story,sectionId};
    if(side!=='remove'){
      const patch:Fields={};
      if(chapter)for(const [key,value] of Object.entries(chapter)){
        if((layout[key]??null)!==value)patch[key]=value;
      }
      if(format!==undefined&&(layout.pageNumberFormat??'decimal')!==format)patch.pageNumberFormat=format;
      // Set an explicit start only once. Every later section continues it.
      const number=i===first?start:null;
      if(start!==undefined&&((layout.pageNumberStart??null)!==number||split&&i===first))patch.pageNumberStart=number;
      if(Object.keys(patch).length)commands.push({kind:'word.setSectionLayout' as const,sectionId,...patch});
    }
    if(side==='keep')continue;
    const types=scope==='section'?(mirror&&variant==='first'?['default','first']:[variant]):
      ['default',...(even&&!mirror?['even']:[]),...(section.differentFirstPage?['first']:[])];
    for(const type of types){
      if(side==='remove'){
        const source=records(section[story+'s']).find(s=>s.type===type);
        if(records(source?.blocks).some(block=>records(block.runs).some(run=>run.field==='PAGE')))
          commands.push({...base,action:'deletePageNumbers',type});
        continue;
      }
      const position=mirror&&type==='first'?placement(side,false):side;
      commands.push(...numberCommands({...word,sections:owners,evenAndOddHeaders:even},base,type,position));
      if(mirror)even=true;
    }
  }
  // Do not split a section for a no-op removal.
  return split&&commands.length===boundary.length?[]:commands;
}

// Keep the paper insertion point visible while the user tries positions.
// Only the confirmation button writes to the document, in one undo step.
export function paperPageNumbers(tools:WordTools,word:Fields,surface:WordStorySurface,atSectionStart:boolean,
  split?:WordDocumentEditCommand[]) {
  const label=(pair:Caption)=>tools.label(pair);
  const title=label(['插入页码','Insert page number']);
  const trigger=button(title,()=>{
    const target=surface.current();
    const sections=records(word.sections);
    const index=sections.findIndex(section=>section.id===target?.sectionId);
    if(!target||index<0||!trigger.isConnected)return;
    const panel=element('div','menu word-paper-numbers');
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',title);
    const formats=[
      ['decimal','1, 2, 3…'],['numberInDash','- 1 -, - 2 -, - 3 -…'],
      ['decimalZero','01, 02, 03…'],['upperRoman','I, II, III…'],['lowerRoman','i, ii, iii…'],
      ['upperLetter','A, B, C…'],['lowerLetter','a, b, c…'],
    ];
    const current=String(object(itemAt(sections, index).pageLayout).pageNumberFormat??'decimal');
    let format=formats.find(f=>f[0]===current)??itemAt(formats, 0);
    const menu=button(itemAt(format, 1),()=>{
      const list=element('div','menu word-paper-number-styles');
      list.setAttribute('role','menu');
      for(const f of formats){
        const item=button(itemAt(f, 1),()=>{
          format=f;menu.textContent=itemAt(f, 1);
          tools.app.popups.close(true);
        });
        item.setAttribute('role','menuitemradio');
        item.setAttribute('aria-checked',String(f===format));
        list.append(item);
      }
      tools.app.popups.open(menu,list,false,false,'right',()=>menu.setAttribute('aria-expanded','false'));
      menu.setAttribute('aria-expanded','true');
      list.querySelector<HTMLElement>('[aria-checked="true"]')?.focus({preventScroll:true});
    });
    menu.setAttribute('aria-haspopup','menu');menu.setAttribute('aria-expanded','false');
    menu.setAttribute('aria-label',label(['页码样式','Page number style']));
    const style=element('label','',label(['样式','Style']));
    style.append(menu);panel.append(style);
    const choices=element('div','word-paper-positions');
    const positions=[['left','左侧','Left'],['center','居中','Center'],['right','右侧','Right'],
      ['outside','双面打印 1','Outside'],['inside','双面打印 2','Inside']] as const;
    let side='center';
    for(const [id,zh,en] of positions){
      const tile=button(label([zh,en]),()=>{
        side=id;
        for(const other of choices.querySelectorAll('button'))other.setAttribute('aria-pressed',String(other===tile));
      });
      tile.dataset.story=target.story;tile.dataset.position=id;
      tile.setAttribute('aria-pressed',String(side===id));
      const sample=element('span','word-number-preview');sample.setAttribute('aria-hidden','true');
      for(const even of id==='inside'||id==='outside'?[true,false]:[false]){
        const sheet=element('span'),mark=element('span','',even?'2':'1');
        mark.style.textAlign=placement(id,even)??'center';sheet.append(mark);sample.append(sheet);
      }
      tile.prepend(sample);choices.append(tile);
    }
    panel.append(element('span','',label(['位置','Position'])),choices);
    const scope=element('fieldset');
    scope.append(element('legend','',label(['应用范围','Apply to'])));
    for(const [key,zh,en] of [['document','整篇文档','Whole document'],['following','本页及之后','This page onwards'],
      ['section','本节','This section']] as const){
      const item=element('label'),option=input(label([zh,en]),key,'radio');
      option.name='word-paper-scope';option.checked=key==='document';
      if(key==='following'&&!split&&!atSectionStart) {
        option.disabled=true;
        item.title=label(['本页没有可分节的正文段落','No body paragraph available to start a section on this page']);
      }
      item.append(option,label([zh,en]));scope.append(item);
    }
    const row=element('div','word-story-actions');
    const confirm=button(label(['确定','OK']),()=>{
      const selected=scope.querySelector<HTMLInputElement>('input:checked')?.value;
      if(!trigger.isConnected||!selected||surface.current()?.sectionId!==target.sectionId)return;
      const commands=scopedNumbers(word,index,target.story,target.type,side,selected,
        atSectionStart?[]:split,format[0]);
      if(!commands.length)return;
      const mirror=side==='inside'||side==='outside';
      const owner='word:section:'+(index+Number(selected==='following'&&!atSectionStart));
      tools.app.popups.close();
      tools.app.act(async()=>{
        await tools.dispatch(changes(commands));
        surface.reveal(target.story,owner,target.page,mirror&&target.type!=='first');
      });
    });
    row.append(button(label(['取消','Cancel']),()=>tools.app.popups.close(true)),confirm);
    panel.append(scope,row);
    tools.app.popups.open(trigger,panel,true,false,'bottom',()=>trigger.setAttribute('aria-expanded','false'));
    trigger.setAttribute('aria-expanded','true');menu.focus({preventScroll:true});
  },'hash','word-paper-number-trigger');
  trigger.dataset.caption=title;trigger.setAttribute('aria-expanded','false');
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}
