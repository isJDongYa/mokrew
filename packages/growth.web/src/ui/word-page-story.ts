import { wordSplitButton } from './word-split-button.js';
import { pageNumberText } from './word-page-number.js';
import { changes, flag, openWordSettings, opt, wordCentimeters } from './word-settings.js';
import { chooseWordPicture } from './word-picture.js';
import type { OfficeView } from './office-workbench.js';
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

export type WordStorySurface = {
  settings(target:WordPageStory):void;
  current(): (WordPageStory & { page:number }) | undefined;
  reveal(story:StoryKind,sectionId:string,page:number,mirror:boolean):void;
};

const placement=(side:string|undefined,even:boolean)=>side==='inside' ? even?'right':'left' :
  side==='outside' ? even?'left':'right' : side;

// Both the gallery and the detailed dialog must submit the same atomic edit.
function numberCommands(word:Fields,base:Fields,variant:string|undefined,side:string|undefined) {
  const commands:Fields[]=[];
  const mirror=side==='inside'||side==='outside';
  if (mirror&&!word.evenAndOddHeaders) {
    for (const part of records(word.sections)) for (const story of ['header','footer']) {
      const stories=records(part[story+'s']);
      if (stories.some(s=>s.type==='default'&&!s.inherited)&&!stories.some(s=>s.type==='even'))
        commands.push({...base,story,sectionId:part.id,action:'independent',type:'even',copyDefault:true});
    }
    commands.push({...base,action:'oddEven',enabled:true});
  }
  for (const type of mirror?['default','even']:[variant]) commands.push({...base,type,
    action:'insertPageNumber',alignment:placement(side,type==='even')});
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

export function wordNumberPresets(tools:OfficeTools,word:Fields,surface:WordStorySurface,enabled:boolean,arrow=false) {
  const name=tools.label(['页码预设','Page number presets']);
  const trigger=tools.action(['页码预设','Page number presets'],arrow?'chevron-down':'hash',anchor=>{
    const target=surface.current();
    const section=records(word.sections).find(s=>s.id===target?.sectionId);
    if(!target||!section)return;
    const {sectionId,page,type}=target;
    const panel=element('div','menu word-number-presets');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',name);
    panel.append(element('span','',tools.label(['预设样式','Presets'])));
    const grid=element('div','word-number-grid');
    panel.append(grid);
    const positions=[['left','左侧','left'],['center','中间','center'],['right','右侧','right'],
      ['inside','内侧','inside'],['outside','外侧','outside']] as const;
    const at=(story:StoryKind)=>numberPosition(section,story,type,!!word.evenAndOddHeaders);
    const other=target.story==='header'?'footer':'header';
    const current=at(target.story)?target.story:at(other)?other:target.story;
    const close=()=>tools.app.popups.close();
    for(const story of ['header','footer'] as const) {
      const top=story==='header';
      const selected=at(story);
      for(const [side,zh,en] of positions) {
        const title=tools.label([(top?'页眉':'页脚')+zh,(top?'Header ':'Footer ')+en]);
        const mirror=side==='inside'||side==='outside';
        const tile=button(title,()=>{
          close();
          const base={kind:'word.editPageStory',sectionId,story};
          tools.app.act(async()=>{
            await tools.dispatch(changes(numberCommands(word,base,type,side)));
            surface.reveal(story,sectionId,page,mirror);
          });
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
      openWordPageNumbers(tools,trigger,word,sectionId,current,type);
    });
    const remove=button(tools.label(['删除页码','Remove page numbers']),()=>{
      close();
      tools.app.act(()=>tools.dispatch({kind:'word.editPageStory',story:current,sectionId,type,action:'deletePageNumbers'}));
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
      const index=buttons.indexOf(event.target as HTMLButtonElement);
      const delta=({ArrowUp:-5,ArrowDown:5,ArrowLeft:-1,ArrowRight:1} as Record<string,number>)[event.key];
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
  return trigger;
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
      const commands:Fields[]=[];
      const layoutChanges:Fields={};
      if (dirty.has('numberFormat')) layoutChanges.pageNumberFormat=d.numberFormat;
      if (dirty.has('numbering')||dirty.has('start')) layoutChanges.pageNumberStart=d.numbering==='restart'?Number(d.start):null;
      if (Object.keys(layoutChanges).length) commands.push({kind:'word.setSectionLayout',sectionId,...layoutChanges});
      if (d.side==='keep') return commands.length?changes(commands):undefined;
      return changes([...commands,...numberCommands(word,base,d.variant,d.side)]);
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

export function wordStoryTab(view:OfficeView, target:WordPageStory, word:Fields, canVisit:(offset:number,bySection?:boolean)=>boolean,
  visit:(side:StoryKind,offset:number,bySection?:boolean)=>void, close:()=>void, numbers:WordStorySurface, paragraph=0,
  insertionPoint?:()=>{paragraph:number;fieldOffset:number}|undefined) {
  const {tools}=view;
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
    return {kind:'word.setSectionLayout',sectionId:target.sectionId,[key]:value};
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
      const edits:Fields[]=[];
      if (dirty.has('first')) edits.push(command('firstPage',{enabled:draft.first==='true'}));
      if (dirty.has('even')) edits.push(command('oddEven',{enabled:draft.even==='true'}));
      return edits.length ? changes(edits) : undefined;
    },node=>{node.textContent=tools.label(['首页设置仅影响第 '+(index+1)+' 节，奇偶页设置对整篇文档生效。',
      'First page applies to section '+(index+1)+'. Odd and even pages apply to the document.'])});
  },{disabled:!!word.trackChanges});
  const picture:HTMLButtonElement = tools.menu(['图片','Picture'],'image',word.trackChanges?[]:[{
    label:tools.label(['本地图片…','Local picture…']),
    run:()=>chooseWordPicture(view,picture,{},false,data=>{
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
        {key:'mask',title:['显示格式','Format'],value:masks[0]!,options:masks.map(mask=>[mask,[wordDate(mask,now),wordDate(mask,now)]] as const)},
        flag('update',['自动更新','Update automatically'],true),
      ],
    }],v=>command('decorate',{paragraph,...point,field:'DATE',dateFormat:v.mask,result:wordDate(v.mask!),fixed:v.update!=='true'}),
    (node,v)=>{node.textContent=wordDate(v.mask!,now)+' · '+(v.update==='true'?v.mask:tools.label(['固定文字','Plain text']))});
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
        .map(source=>command('clearStory',{story,sectionId:part.id,type:source.type})));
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
      ],v=>command('decorate',{paragraph,rule:v.rule,ruleColor:v.color}),'position'),
      tools.form(['对齐制表位','Alignment tab'],'align-center',[
        {id:'tab',label:['对齐到页边距','Align to margins'],value:'right',options:[['left',['左','Left']],['center',['居中','Center']],['right',['右','Right']]]},
      ],v=>command('decorate',{paragraph,tab:v.tab}),'position'),
      tools.command(['插入动态日期','Insert dynamic date'],'calendar',command('decorate',{paragraph,field:'DATE',result:wordDate('yyyy-MM-dd')})),
      tools.command(['插入总页数','Insert page count'],'files',command('decorate',{paragraph,field:'NUMPAGES',result:'1'}))),
    tools.group(['选项','Options'],options,automatic,picture,dates),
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

// Reuse the page boundary instead of combining a manual break with a new
// next-page section. The fragment start is measured before the break is removed.
export function pageNumberBoundary(word:Fields,first:HTMLElement|undefined,start:number):Fields[]|undefined {
  const paragraphId=first?.dataset.paragraph;
  if(!first||!paragraphId)return;
  const blocks=records(word.blocks);
  const index=blocks.findIndex(p=>p.id===paragraphId);
  const paragraph=blocks[index],previous=blocks[index-1];
  if(!paragraph||paragraph.parentContentControlId)return;
  const ops:Fields[]=[];
  let offset=start;
  if(first.dataset.wordHardBreakBefore==='page'){
    if(first.dataset.wordHardBreakParagraph!==paragraphId)return;
    const id=first.dataset.wordHardBreakOrdinal;
    if(id!==undefined){
      const ordinal=Number(id);
      const mark=records(paragraph.runs).find(run=>run.hardBreakOrdinal===ordinal&&object(run.break).kind==='page');
      if(!mark||typeof mark.text!=='string'||mark.text.length>offset)return;
      offset-=mark.text.length;
      ops.push({kind:'word.deleteHardBreak',paragraphId,ordinal,breakType:'page'});
    }else ops.push({kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{pageBreakBefore:false}});
  }
  const boundary=offset===0&&previous?.type==='paragraph'&&!previous.parentContentControlId
    ? {afterParagraphId:previous.id} : {paragraphId,offset};
  ops.push({kind:'word.insertSectionBreak',...boundary,sectionStart:'nextPage'});
  return ops;
}

// Keep the paper insertion point visible while the user tries positions.
// Only the confirmation button writes to the document, in one undo step.
export function paperPageNumbers(tools:OfficeTools,word:Fields,surface:WordStorySurface,atSectionStart:boolean,
  split?:Fields[]) {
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
    const current=String(object(sections[index]!.pageLayout).pageNumberFormat??'decimal');
    let format=formats.find(f=>f[0]===current)??formats[0]!;
    const menu=button(format[1]!,()=>{
      const list=element('div','menu word-paper-number-styles');
      list.setAttribute('role','menu');
      for(const f of formats){
        const item=button(f[1]!,()=>{
          format=f;menu.textContent=f[1]!;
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
      const insert=selected==='following'&&!atSectionStart;
      if(insert&&!split)return;
      const commands:Fields[]=insert?[...split!]:[];
      const mirror=side==='inside'||side==='outside';
      let even=!!word.evenAndOddHeaders;
      const owner='word:section:'+(index+Number(insert));
      for(let i=0;i<sections.length;i++){
        if(selected!=='document'&&(i<index||(selected==='section'&&i!==index)))continue;
        const section=sections[i]!;
        const sectionId='word:section:'+(i+Number(insert));
        const base={kind:'word.editPageStory',story:target.story,sectionId};
        if((object(section.pageLayout).pageNumberFormat??'decimal')!==format[0])
          commands.push({kind:'word.setSectionLayout',sectionId,pageNumberFormat:format[0]});
        const variants=selected==='section'?(mirror&&target.type==='first'?['default','first']:[target.type]):['default',...(even&&!mirror?['even']:[]),
          ...(section.differentFirstPage?['first']:[])];
        for(const type of variants){
          const position=mirror&&type==='first'?placement(side,false):side;
          commands.push(...numberCommands({...word,evenAndOddHeaders:even},base,type,position));
          if(mirror)even=true;
        }
      }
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
