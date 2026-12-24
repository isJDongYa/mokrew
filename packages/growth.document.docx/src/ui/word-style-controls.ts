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
import { readWordPreference, wordValues } from './word-values.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { omitUndefined, itemAt, isList, object, records, strings, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeField, OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { alignments } from '@mokrew/document/ui/office-workbench';
import { wordStylePriorityOrder, wordStylePriority } from './word-paragraph-layout.js';

const styleTypes: readonly OfficeOption[] = [
  ['paragraph', ['段落', 'Paragraph']], ['character', ['字符', 'Character']],
  ['table', ['表格', 'Table']], ['numbering', ['编号', 'Numbering']],
];
const inheritance: OfficeOption = ['', ['继承', 'Inherit']];
const toggleOptions: readonly OfficeOption[] = [inheritance, ['on', ['开启', 'On']], ['off', ['关闭', 'Off']]];
const noParent: OfficeOption = ['', ['无父样式', 'No parent style']];
const styleOption = (style: Fields): OfficeOption => {
  const name = stringValue(style.name ?? style.id);
  return [stringValue(style.id), [name, name]];
};
const toggleValue = (value: unknown) => value === true ? 'on' : value === false ? 'off' : '';

export type WordStyleSource = { ids:string[]; paragraph:Fields; run:Fields };
type StyleEdit = WordCommand<'word.updateStyle'>;
type StyleRun = NonNullable<StyleEdit['runFormat']>;
type StyleParagraph = NonNullable<StyleEdit['paragraphFormat']>;
export type WordStylePreset = Pick<StyleRun,'fontFamily'|'fontSize'|'color'|'bold'|'italic'>;

function styleRun(source:Fields, uniform:(key:string)=>boolean=()=>true):StyleRun {
  const result:StyleRun={};
  for (const key of ['fontFamily','color','underlineStyle','highlightName','verticalAlign'] as const) {
    if (uniform(key)&&typeof source[key]==='string') result[key]=source[key];
  }
  for (const key of ['fontSize','characterSpacing'] as const) {
    if (uniform(key)&&typeof source[key]==='number') result[key]=source[key];
  }
  for (const key of ['bold','italic','strike'] as const) {
    if (uniform(key)&&typeof source[key]==='boolean') result[key]=source[key];
  }
  return result;
}

function styleParagraph(source:Fields, includeOutline:boolean):StyleParagraph {
  const result:{-readonly [K in keyof StyleParagraph]:StyleParagraph[K]}={};
  const {alignment,lineRule,outlineLevel}=source;
  if (alignment==='left'||alignment==='right'||alignment==='center'||alignment==='justify'
      ||alignment==='start'||alignment==='end'||alignment==='distribute') result.alignment=alignment;
  if (lineRule==='auto'||lineRule==='exact'||lineRule==='atLeast') result.lineRule=lineRule;
  if (includeOutline&&typeof outlineLevel==='number') result.outlineLevel=outlineLevel;
  for (const key of ['spaceBefore','spaceAfter','lineSpacing','leftIndent','rightIndent','firstLineIndent','hangingIndent'] as const) {
    if (typeof source[key]==='number') result[key]=source[key];
  }
  for (const key of ['bidi','keepWithNext','keepLines','widowControl','pageBreakBefore'] as const) {
    if (typeof source[key]==='boolean') result[key]=source[key];
  }
  return result;
}

function deletionReason(word:Fields,styles:Fields[],item:Fields):Caption|undefined {
  if (item.default || !item.customStyle) return ['内置样式和文档默认样式不能删除','Built-in and default styles cannot be deleted'];
  const id=item.id;
  const dependent=styles.find(s=>s.id!==id && s.basedOn===id);
  if (dependent) {
    const name=stringValue(dependent.name??dependent.id);
    return ['正被“'+name+'”继承','Inherited by '+name];
  }
  if(styles.some(s=>s.id!==id && (s.link===id || s.next===id))) return ['正被其他样式链接或用作后续样式','Used as a linked or following style'];
  const used=(content:unknown):boolean=>records(content).some(block=>
    block.styleId===id || records(block.runs).some(run=>run.styleId===id) ||
    records(block.rows).some(row=>records(row.cells).some(cell=>used(cell.blocks))));
  if (used(word.blocks)) return ['正文或表格正在使用此样式','Used in the body or a table'];
  if (records(object(word.numbering).abstracts).some(rule=>rule.styleLink===id || rule.numberingStyleLink===id)) {
    return ['编号定义正在使用此样式','Used by a numbering definition'];
  }
  const stories=records(word.sections).flatMap(s=>[...records(s.headers),...records(s.footers)]);
  if ([...stories,...records(word.footnotes),...records(word.endnotes),...records(word.comments)].some(s=>used(s.blocks))) {
    return ['页眉、页脚、注释或批注正在使用此样式','Used in a header, footer, note or comment'];
  }
  return undefined;
}
const fold=(value:string)=>value.trim().normalize('NFKC').toLocaleLowerCase();
export function paragraphStyleCreator(tools:WordTools,styles:Fields[],current:string,source:()=>WordStyleSource|undefined) {
  let active:WordStyleSource|undefined;
  const candidates=styles.filter(style=>style.type==='paragraph' && !style.inheritanceCycle);
  const defaults=candidates.find(style=>style.default) ?? candidates.find(style=>style.id==='Normal');
  const parent=candidates.find(style=>style.id===current) ?? defaults;
  const following=candidates.find(style=>style.id===parent?.next) ?? defaults;
  const validate=(name:string)=>{
    if (!name || name.length>253 || /[\u0000-\u001f\u007f]/u.test(name)) return tools.label(['请输入 1 到 253 个字符的样式名称','Enter a style name of 1 to 253 characters']);
    if (styles.some(style=>style.type==='paragraph' && fold(stringValue(style.name??style.id))===fold(name)))
      return tools.label(['已存在同名段落样式','This paragraph style name already exists']);
    return undefined;
  };
  return tools.form(['新建样式','New style'],'plus',[
    {id:'name',label:['样式名称','Style name']},
    {id:'basedOn',label:['父样式','Parent style'],value:stringValue(parent?.id),options:[noParent,...candidates.map(styleOption)]},
    {id:'next',label:['后续段落样式','Following paragraph style'],value:stringValue(following?.id),options:[
      ['',['相同样式','Same style']],...candidates.map(styleOption)]},
    {id:'apply',label:['创建后','After creation'],value:source()?.ids.length?'apply':'only',options:[
      ['apply',['应用于当前段落','Apply to selected paragraphs']],['only',['仅创建样式','Create only']]]},
  ],fields=>{
    const name=(fields.name ?? '').trim(),problem=validate(name);
    if (problem) throw new Error(problem);
    const base=name.normalize('NFKC').replace(/[^\p{L}\p{N}_-]/gu,'').slice(0,200)||'Style';
    const occupied=new Set(styles.map(item=>fold(stringValue(item.id))));
    let styleId=base, suffix=1;
    while (occupied.has(fold(styleId))) styleId=base+(++suffix);
    const sample=active;
    const create:WordCommand<'word.createStyle'>={kind:'word.createStyle',styleId,styleType:'paragraph',name,quickFormat:true,
      ...(fields.basedOn?{basedOn:fields.basedOn}:{}),next:fields.next||styleId};
    if (sample) {
      const runFormat=styleRun(sample.run);
      const paragraphFormat=styleParagraph(sample.paragraph,true);
      if(Object.keys(runFormat).length)create.runFormat=runFormat;
      if(Object.keys(paragraphFormat).length)create.paragraphFormat=paragraphFormat;
    }
    if (fields.apply!=='apply' || !sample?.ids.length) return create;
    return {kind:'document.batch',commands:[create,...sample.ids.map(paragraphId=>
      ({kind:'word.setParagraphFormat' as const,paragraphId,paragraphFormat:{styleId}}))]};
  },'position',(form,read)=>{
    active=source();
    const feedback=element('output');
    feedback.setAttribute('role','status');
    const ok=form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!ok) return;
    const check=()=>{
      const warning=validate((read().name ?? '').trim());
      feedback.textContent=warning||'';
      ok.disabled=!!warning;
    };
    form.insertBefore(feedback,ok);
    form.addEventListener('input',check);
    form.addEventListener('change',check);
    check();
    return undefined;
  });
}

export function wordStyleControls(tools: WordTools, word: Fields, currentStyleId: string, source?:()=>WordStyleSource|undefined): HTMLElement[] {
  const definitions = records(object(word.styleSheet).styles);
  const byPriority = wordStylePriorityOrder(word);
  const sorted = [...definitions].sort((a, b) => byPriority
    ? wordStylePriority(a) - wordStylePriority(b)
    : Number(Boolean(b.customStyle)) - Number(Boolean(a.customStyle)) || stringValue(a.name).localeCompare(stringValue(b.name)));
  const named = sorted.map(styleOption);
  const displayName = (style: Fields) => {
    const type = styleTypes.find(([id]) => id === style.type)?.[1];
    return stringValue(style.name ?? style.id) + (type ? ' · ' + tools.label(type) : '');
  };
  const create = source ? paragraphStyleCreator(tools,sorted,currentStyleId,source) : tools.form(['新建样式', 'New style'], 'plus', [
    { id: 'name', label: ['样式名称', 'Style name'] },
    { id: 'type', label: ['样式类型', 'Style type'], value: 'paragraph', options: styleTypes },
  ], fields => ({ kind: 'word.createStyle', name: fields.name, styleType: fields.type, ...(fields.type === 'paragraph' ? { quickFormat: true } : {}) }));

  const edit = tools.action(['修改样式', 'Modify style'], 'pencil', anchor => {
    tools.app.popups.menu(anchor, sorted.map(style => ({ label: displayName(style), run: () => {
      const fields = editFields(style, definitions);
      tools.app.form(anchor, fields.map(field => omitUndefined({ ...field, label: tools.label(field.label),
        step: field.id === 'priority' ? '1' : field.type === 'number' ? 'any' : undefined,
        options: field.options?.map(([value, label]) => ({ value, label: tools.label(label) })),
      })), values => tools.dispatch(styleUpdate(style, fields, values)), undefined, form => {
        form.classList.add('word-modify-style');
        return undefined;
      });
    } })));
  }, { disabled: !sorted.length });

  const deletable = sorted;
  const remove = tools.form(['删除未使用样式', 'Delete unused style'], 'trash-2', [
    { id: 'id', label: ['要删除的样式', 'Style to delete'], value: '', options: [['', ['选择样式', 'Choose a style']], ...deletable.map(styleOption)] },
  ], deletable.length ? fields => {
    const item=deletable.find(style => style.id === fields.id);
    if (!item) throw new Error(tools.label(['请选择未使用的样式', 'Choose an unused style']));
    const reason=deletionReason(word,definitions,item);
    if (reason) throw new Error(tools.label(reason));
    return { kind: 'word.deleteStyle', styleId: fields.id };
  } : undefined,'position',(form,read)=>{
    const feedback=element('output');
    feedback.setAttribute('role','status');
    const ok=form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!ok) return;
    const check=()=>{
      const item=deletable.find(style=>style.id===read().id);
      const reason=item && deletionReason(word,definitions,item);
      feedback.textContent=reason?tools.label(reason):'';
      ok.disabled=!!reason || !item;
    };
    form.insertBefore(feedback,ok);
    form.addEventListener('change',check);
    form.addEventListener('input',check);
    check();
    return undefined;
  });
  const inherited = object(word.styleSheet).inheritanceCycles;
  const cycles = isList(inherited) ? inherited.filter(strings) : [];
  const diagnosis = tools.menu(['样式继承问题', 'Style inheritance issues'], 'triangle-alert', cycles.map(cycle => ({
    label: [...cycle, cycle[0]].map(id => named.find(([value]) => value === id)?.[1][0] ?? String(id)).join(' → '),
    disabled: true, run: () => {},
  })));
  const current = definitions.find(style => style.id === currentStyleId);
  if (current?.inheritanceCycle) edit.dataset.hint = tools.label(['所选样式存在继承环', 'The selected style has an inheritance cycle']);
  return [create, edit, remove, ...(cycles.length ? [diagnosis] : [])];
}

export function updateWordStyleFromSelection(tools: WordTools, word: Fields, current: string, paragraph: Fields,
  selection: { format: Fields; uniform: (key: string) => boolean }) {
  const styles = records(object(word.styleSheet).styles);
  const style = styles.find(item => item.id === current && item.type === 'paragraph');
  if (!style || style.inheritanceCycle) return;
  const names = new Set([current]);
  for (const id of names) {
    for (const child of styles) if (child.type === 'paragraph' && child.basedOn === id) names.add(stringValue(child.id));
  }
  const affected = (blocks: Fields[]): number => blocks.reduce((total, block) => total + (block.type === 'table'
    ? records(block.rows).reduce((n, row) => n + records(row.cells).reduce((m, cell) => m + affected(records(cell.blocks)), 0), 0)
    : Number(block.type === 'paragraph' && names.has(stringValue(block.styleId)))), 0);
  const count = affected(records(word.blocks));
  const runFormat = styleRun(selection.format,selection.uniform);
  const paragraphFormat = styleParagraph(paragraph,false);
  const title = stringValue(style.name || style.id);
  const next = styles.find(item => item.id === style.nextStyle);
  // Reflow can replace the style tile while the context menu is open.
  return (anchor: HTMLElement) => tools.app.popups.menu(anchor.getBoundingClientRect(), [
    { label: tools.label(['引用及继承此样式的段落','Paragraphs using this style']) + ' · ' + count, disabled: true, run: () => {} },
    { label: tools.label(['派生样式','Based on this style']) + ' · ' + (names.size - 1), disabled: true, run: () => {} },
    { label: tools.label(['后续样式','Following style']) + ' · ' + stringValue(next?.name ?? next?.id ?? title), disabled: true, run: () => {} },
    tools.item(['根据选区更新样式','Update style to match selection'], { kind:'word.updateStyle', styleId:current, paragraphFormat, runFormat }),
  ], { caption: title });
}

function editFields(style: Fields, definitions: Fields[]): OfficeField[] {
  const r = object(style.runFormat);
  const p = object(style.paragraphFormat);
  const type = stringValue(style.type);
  const id = stringValue(style.id);
  const named = (choose: (item: Fields) => boolean): OfficeOption[] => definitions.filter(choose).map(styleOption);
  const relation = (id: string, label: Caption, value: unknown, options: OfficeOption[]): OfficeField => ({
    id, label, value: options.some(([valueOption]) => valueOption === value) ? stringValue(value) : '', options,
  });
  return [
    { id: 'name', label: ['样式名称', 'Style name'], value: stringValue(style.name) },
    ...(type === 'numbering' ? [] : [relation('basedOn', ['父样式', 'Parent style'], style.basedOn,
      [noParent, ...named(item => item.id !== id && item.type === type)])]),
    ...(type === 'paragraph' ? [relation('next', ['后续段落样式', 'Following paragraph style'], style.next,
      [['', ['无', 'None']], ...named(item => item.type === 'paragraph')])] : []),
    ...(['paragraph', 'character'].includes(type) ? [relation('link', ['链接样式', 'Linked style'], style.link,
      [['', ['无链接', 'Unlinked']], ...named(item => item.type === (type === 'paragraph' ? 'character' : 'paragraph') && (!item.link || item.link === id))])] : []),
    ...(type === 'character' ? [] : [
      relation('alignment', ['样式段落对齐', 'Paragraph alignment'], p.alignment,
        [inheritance, ...alignments.map(([id, label]): OfficeOption => [id, label]), ['start', ['起始', 'Start']], ['end', ['末尾', 'End']]]),
      { id: 'spaceBefore', label: ['样式段前距（pt）', 'Space before (pt)'], type: 'number', value: stringValue(p.spaceBefore) },
      { id: 'spaceAfter', label: ['样式段后距（pt）', 'Space after (pt)'], type: 'number', value: stringValue(p.spaceAfter) },
    ] satisfies OfficeField[]),
    { id: 'fontFamily', label: ['样式字体', 'Style font'], value: stringValue(r.fontFamily) },
    { id: 'fontSize', label: ['样式字号（pt）', 'Style font size (pt)'], type: 'number', value: stringValue(r.fontSize) },
    { id: 'color', label: ['样式字体颜色（#RRGGBB）', 'Style font color (#RRGGBB)'], value: stringValue(r.color) },
    { id: 'bold', label: ['样式粗体', 'Style bold'], value: toggleValue(r.bold), options: toggleOptions },
    { id: 'italic', label: ['样式斜体', 'Style italic'], value: toggleValue(r.italic), options: toggleOptions },
    { id: 'quickFormat', label: ['快速样式', 'Quick style'], value: toggleValue(style.quickFormat), options: toggleOptions },
    { id: 'priority', label: ['显示优先级', 'Display priority'], type: 'number', value: stringValue(style.priority) },
  ];
}

function styleUpdate(style: Fields, fields: readonly OfficeField[], values: Record<string, string>) {
  type Style = WordCommand<'word.updateStyle'>;
  type Format<T> = {-readonly [K in keyof T]:T[K]};
  const command:Style = { kind: 'word.updateStyle', styleId: stringValue(style.id) };
  const runFormat:Format<NonNullable<Style['runFormat']>> = {};
  const paragraphFormat:Format<NonNullable<Style['paragraphFormat']>> = {};
  for (const { id, value } of fields) {
    const next = values[id]?.trim() ?? '';
    if (next === (value ?? '')) continue;
    switch(id) {
      case 'alignment':
        if (!next) paragraphFormat.alignment=null;
        else if (next==='left'||next==='right'||next==='center'||next==='justify'||next==='distribute'||next==='start'||next==='end')
          paragraphFormat.alignment=next;
        break;
      case 'spaceBefore': case 'spaceAfter': paragraphFormat[id]=next?Number(next):null; break;
      case 'fontFamily': case 'color': runFormat[id]=next||null; break;
      case 'fontSize': runFormat.fontSize=next?Number(next):null; break;
      case 'bold': case 'italic': runFormat[id]=next?next==='on':null; break;
      case 'priority': command.priority=next?Number(next):null; break;
      case 'quickFormat': command.quickFormat=next?next==='on':null; break;
      case 'basedOn': case 'next': case 'link': command[id]=next||null; break;
      case 'name': command.name=next; break;
    }
  }
  if (Object.keys(runFormat).length) command.runFormat = runFormat;
  if (Object.keys(paragraphFormat).length) command.paragraphFormat = paragraphFormat;
  return command;
}

// Templates change paragraph style definitions. Direct formatting is never flattened.
export function wordStyleSetStorage(tools:WordTools,word:Fields){
  const styles=records(object(word.styleSheet).styles??word.styles).filter(style=>style.type==='paragraph');
  const ids=['Normal','Title','Heading1','Heading2'];
  const aliases=[['normal','正文'],['title','标题','文档标题'],['heading1','标题1','一级标题'],['heading2','标题2','二级标题']];
  const normalized=(value:unknown)=>stringValue(value).toLowerCase().replace(/\s+/gu,'');
  const targets=aliases.map(names=>styles.find(style=>names.includes(normalized(style.id))||names.includes(normalized(style.name))));
  const key=tools.app.storage(':word:style-set');
  const clean=(value:unknown):WordStylePreset=>{
    const {fontSize,fontFamily,color,bold,italic}=object(value);
    return styleRun({fontSize,fontFamily,color,bold,italic});
  };
  const saved=targets.map(style=>clean(style?.runFormat));
  const catalog=key+':named';
  type Entry={name:string;formats:WordStylePreset[]};
  function readNamed():Entry[]{
    let value:unknown;
    try { value=readWordPreference(catalog) } catch { return [] }
    return records(value).flatMap(row=>typeof row.name==='string'&&isList(row.formats)&&row.formats.length===ids.length
      ? [{name:row.name,formats:row.formats.map(clean)}]:[]);
  }
  function save(anchor:HTMLElement) {
    const conflict=(name:string)=>readNamed().some(row=>normalized(row.name)===normalized(name));
    const error=(name:string)=>!name ? tools.label(['请输入样式集名称。','Enter a style set name.'])
      : name.length>100 ? tools.label(['名称不能超过 100 个字符。','Use at most 100 characters.'])
      : conflict(name) ? tools.label(['已有同名样式集，请更换名称。','A style set with this name already exists.']) : '';
    tools.app.form(anchor.getBoundingClientRect(),[{id:'name',label:tools.label(['样式集名称','Style set name'])}],fields=>{
      const name=(fields.name ?? '').trim(),problem=error(name);
      if(problem)throw new Error(problem);
      localStorage.setItem(catalog,JSON.stringify([...readNamed(),{name,formats:saved}]));
      // Keep the previous one-click "My style set" shortcut readable.
      localStorage.setItem(key,JSON.stringify(saved));
    },tools.label(['保存到本机','Save locally']),(form,read)=>{
      const feedback=element('output'),ok=form.querySelector<HTMLButtonElement>('button[type=submit]');
      if (!ok) return;
      feedback.setAttribute('role','status');
      const check=()=>{const message=error((read().name ?? '').trim());feedback.textContent=message;ok.disabled=!!message};
      form.insertBefore(feedback,ok);form.addEventListener('input',check);form.addEventListener('change',check);check();
      return undefined;
    });
  }
  return {key,targets,ids,clean,readNamed,available:saved.some(style=>Object.keys(style).length),save};
}

export function wordStyleTemplates(tools:WordTools,word:Fields) {
  const storage=wordStyleSetStorage(tools,word);
  const {ids,targets,readNamed}=storage;
  const presets:[Caption,string,number[],string[]][]=[
    [['简洁','Simple'],'#23538c',[11,24,18,15],['一级标题','二级标题']],
    [['中文标题','Chinese headings'],'#374357',[12,22,16,14],['一、标题','（一）标题']],
    [['分级标题','Numbered headings'],'#008078',[11,22,17,14],['1. 标题','1.1. 标题']],
    [['通用办公','Office'],'#305496',[12,22,16,14],['一级标题','二级标题']],
    [['行政公文','Official document'],'#222222',[16,22,16,16],['一、标题','（一）标题']],
    [['论文','Thesis'],'#141414',[12,18,15,14],['1. 标题','1.1. 标题']],
  ];
  const builtins=presets.map(([name,color,sizes,examples])=>{
    const formats=sizes.map((fontSize,i)=>({fontSize,...(i?{bold:true,color}:{}),
      ...(name[0]==='行政公文'?{fontFamily:i?'黑体':'仿宋'}:name[0]==='论文'?{fontFamily:'宋体'}:{})}));
    return {key:name[1],name:tools.label(name),formats,color,sizes,examples};
  });
  const entries=()=>[...builtins,...readNamed().map(({name,formats})=>({
    key:'local:'+name,name:tools.label(['我的 · ','My · '])+name,formats,
  }))];
  function command(formats:WordStylePreset[]) {
    const commands=formats.flatMap((runFormat,i):WordCommand<'word.updateStyle'|'word.createStyle'>[]=>{
      if(!Object.keys(runFormat).length)return [];
      const existing=targets[i];
      const id=itemAt(ids,i);
      return existing ? [{kind:'word.updateStyle',styleId:stringValue(existing.id)||id,runFormat}]
        : [{kind:'word.createStyle',styleId:id,name:id,styleType:'paragraph',quickFormat:true,runFormat}];
    });
    if(commands.length)return {kind:'document.batch' as const,commands};
    return undefined;
  }
  const names=targets.map((style,i)=>style?.id??ids[i]);
  const sample=(block:Fields,formats:WordStylePreset[])=>{
    const index=names.indexOf(block.styleId??names[0]);
    const para=element('p');
    para.dataset.styleId=stringValue(block.styleId)||'Normal';
    const runs=records(block.runs);
    for(const run of runs){
      const span=element('span','',stringValue(run.text));
      const style={...run,...(index>=0?formats[index]:{}),...object(run.directFormat)};
      if(typeof style.fontSize==='number')span.style.fontSize=style.fontSize+'pt';
      if(typeof style.fontFamily==='string')span.style.fontFamily=style.fontFamily;
      if(typeof style.color==='string')span.style.color=style.color;
      if(typeof style.bold==='boolean')span.style.fontWeight=style.bold?'bold':'normal';
      if(typeof style.italic==='boolean')span.style.fontStyle=style.italic?'italic':'normal';
      para.append(span);
    }
    if(!runs.length)para.textContent=stringValue(block.text);
    return para;
  };
  return {storage,builtins,entries,command,sample};
}

export function wordStyleSets(tools:WordTools,word:Fields,disabled:boolean){
  const open=(anchor:HTMLElement)=>{
    const {storage,builtins,entries,command,sample:paragraph}=wordStyleTemplates(tools,word);
    const {key,targets,clean,available,save:store}=storage;
    const panel=element('div','menu word-style-sets');
    panel.setAttribute('aria-label',tools.label(['样式集','Style sets']));
    const grid=element('div','word-set-grid');
    panel.append(grid);
    const apply=(formats:WordStylePreset[])=>tools.app.act(async()=>{
      const request=command(formats);
      if(!request)return;
      tools.app.popups.close();
      await tools.dispatch(request);
    });
    const current=(formats:WordStylePreset[])=>formats.every((format,i)=>Object.entries(format).every(([k,v])=>
      object(targets[i]?.runFormat)[k]===v));
    for(const {name,formats,color,sizes,examples} of builtins){
      const tile=button(name,()=>apply(formats));
      tile.replaceChildren();
      tile.setAttribute('aria-pressed',String(current(formats)));
      [tools.label(['文档标题','Document title']),...examples].forEach((value,i)=>{
        const span=element('span','',value);
        span.style.fontSize=Math.min(19,itemAt(sizes, i+1)*.85)+'px';span.style.color=color;tile.append(span);
      });
      tile.append(element('small','',name));
      grid.append(tile);
    }
    const mine=button(tools.label(['我的样式集','My style set']),()=>{
      const stored=readWordPreference(key);
      if(isList(stored))apply(wordValues(stored).slice(0,4).map(clean));
    });
    mine.disabled=!localStorage.getItem(key);
    const save=button(tools.label(['保存此文档为我的样式集','Save this document as my style set']),()=>store(save));
    save.disabled=!available;
    const more=button(tools.label(['更多本机样式集','More local style sets']),()=>{
      const choices=entries();
      const dialog=element('div','menu word-style-sets word-local-sets');
      dialog.setAttribute('role','dialog');
      dialog.setAttribute('aria-label',tools.label(['本机样式集','Local style sets']));
      const list=element('select','office-select');
      list.setAttribute('aria-label',tools.label(['样式集名称','Style set name']));
      choices.forEach(({name},i)=>list.add(new Option(name,String(i))));
      const matched=choices.findIndex(choice=>current(choice.formats));
      if(matched>=0)list.selectedIndex=matched;
      const preview=element('div','word-set-preview');
      const paragraphs=records(word.blocks).filter(b=>b.type==='paragraph'&&stringValue(b.text).trim());
      const sample=()=>{
        const choice=choices[list.selectedIndex];
        if(!choice)return;
        const elements=paragraphs.map(b=>paragraph(b,choice.formats));
        preview.replaceChildren(...elements);preview.scrollTop=0;
      };
      list.addEventListener('change',sample);sample();
      const ok=button(tools.label(['应用样式集','Apply style set']),()=>{const choice=choices[list.selectedIndex];if(choice)return apply(choice.formats)});
      const cancel=button(tools.label(['取消','Cancel']),()=>tools.app.popups.close());
      dialog.append(list,preview,ok,cancel);
      tools.app.popups.open(anchor,dialog);
    });
    panel.append(more,mine,save);
    tools.app.popups.open(anchor,panel,true,false,'bottom');
  };
  return tools.action(['样式集','Style sets'],'layout-grid',open,{disabled});
}
