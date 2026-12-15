import {button,element} from './dom.js';
import { object, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeOption, OfficeTools } from './office-ribbon.js';
import { alignments } from './office-workbench.js';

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

export function wordStyleControls(tools: OfficeTools, word: Fields, currentStyleId: string): HTMLElement[] {
  const definitions = records(object(word.styleSheet).styles);
  const sorted = [...definitions].sort((a, b) => Number(Boolean(b.customStyle)) - Number(Boolean(a.customStyle))
    || stringValue(a.name).localeCompare(stringValue(b.name)));
  const named = sorted.map(styleOption);
  const displayName = (style: Fields) => {
    const type = styleTypes.find(([id]) => id === style.type)?.[1];
    return stringValue(style.name ?? style.id) + (type ? ' · ' + tools.label(type) : '');
  };
  const create = tools.form(['新建样式', 'New style'], 'plus', [
    { id: 'name', label: ['样式名称', 'Style name'] },
    { id: 'type', label: ['样式类型', 'Style type'], value: 'paragraph', options: styleTypes },
  ], fields => ({ kind: 'word.createStyle', name: fields.name, styleType: fields.type, ...(fields.type === 'paragraph' ? { quickFormat: true } : {}) }));

  const edit = tools.action(['修改样式', 'Modify style'], 'pencil', anchor => {
    tools.app.popups.menu(anchor, sorted.map(style => ({ label: displayName(style), run: () => {
      const fields = editFields(style, definitions);
      tools.app.form(anchor, fields.map(field => ({ ...field, label: tools.label(field.label),
        step: field.type === 'number' ? 'any' : undefined,
        options: field.options?.map(([value, label]) => ({ value, label: tools.label(label) })),
      })), values => tools.dispatch(styleUpdate(style, fields, values)));
    } })));
  }, { disabled: !sorted.length });

  const deletable = sorted.filter(style => style.default !== true);
  const remove = tools.form(['删除未使用样式', 'Delete unused style'], 'trash-2', [
    { id: 'id', label: ['要删除的样式', 'Style to delete'], value: '', options: [['', ['选择样式', 'Choose a style']], ...deletable.map(styleOption)] },
  ], deletable.length ? fields => {
    if (!deletable.some(style => style.id === fields.id)) throw new Error(tools.label(['请选择未使用的样式', 'Choose an unused style']));
    return { kind: 'word.deleteStyle', styleId: fields.id };
  } : undefined);
  const cycles = Array.isArray(object(word.styleSheet).inheritanceCycles) ? object(word.styleSheet).inheritanceCycles as unknown[][] : [];
  const diagnosis = tools.menu(['样式继承问题', 'Style inheritance issues'], 'triangle-alert', cycles.map(cycle => ({
    label: [...cycle, cycle[0]].map(id => named.find(([value]) => value === id)?.[1][0] ?? String(id)).join(' → '),
    disabled: true, run: () => {},
  })));
  const current = definitions.find(style => style.id === currentStyleId);
  if (current?.inheritanceCycle) edit.dataset.hint = tools.label(['所选样式存在继承环', 'The selected style has an inheritance cycle']);
  return [create, edit, remove, ...(cycles.length ? [diagnosis] : [])];
}

export function updateWordStyleFromSelection(tools: OfficeTools, word: Fields, current: string, paragraph: Fields,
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
  const runFormat = Object.fromEntries(['fontFamily','fontSize','bold','italic','strike','color','underlineStyle',
    'characterSpacing','verticalAlign','highlightName'].filter(key => selection.uniform(key) && selection.format[key] != null)
    .map(key => [key, selection.format[key]]));
  const paragraphFormat = Object.fromEntries(['alignment','spaceBefore','spaceAfter','lineSpacing','lineRule','leftIndent',
    'rightIndent','firstLineIndent','hangingIndent','bidi','keepWithNext','keepLines','widowControl','pageBreakBefore']
    .filter(key => paragraph[key] != null).map(key => [key, paragraph[key]]));
  const title = stringValue(style.name || style.id);
  const next = styles.find(item => item.id === style.nextStyle);
  return (anchor: HTMLElement) => tools.app.popups.menu(anchor, [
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
      { id: 'spaceBefore', label: ['样式段前距（pt）', 'Space before (pt)'] as Caption, type: 'number', value: stringValue(p.spaceBefore) },
      { id: 'spaceAfter', label: ['样式段后距（pt）', 'Space after (pt)'] as Caption, type: 'number', value: stringValue(p.spaceAfter) },
    ]),
    { id: 'fontFamily', label: ['样式字体', 'Style font'], value: stringValue(r.fontFamily) },
    { id: 'fontSize', label: ['样式字号（pt）', 'Style font size (pt)'], type: 'number', value: stringValue(r.fontSize) },
    { id: 'color', label: ['样式字体颜色（#RRGGBB）', 'Style font color (#RRGGBB)'], value: stringValue(r.color) },
    { id: 'bold', label: ['样式粗体', 'Style bold'], value: toggleValue(r.bold), options: toggleOptions },
    { id: 'italic', label: ['样式斜体', 'Style italic'], value: toggleValue(r.italic), options: toggleOptions },
    { id: 'quickFormat', label: ['快速样式', 'Quick style'], value: toggleValue(style.quickFormat), options: toggleOptions },
  ];
}

function styleUpdate(style: Fields, fields: readonly OfficeField[], values: Record<string, string>): Fields {
  const command: Fields = { kind: 'word.updateStyle', styleId: style.id };
  const runFormat: Fields = {};
  const paragraphFormat: Fields = {};
  for (const { id, value, type } of fields) {
    const next = values[id]?.trim() ?? '';
    if (next === (value ?? '')) continue;
    const patch = !next ? null : type === 'number' ? Number(next) : ['bold', 'italic', 'quickFormat'].includes(id) ? next === 'on' : next;
    if (['alignment', 'spaceBefore', 'spaceAfter'].includes(id)) paragraphFormat[id] = patch;
    else if (['fontFamily', 'fontSize', 'color', 'bold', 'italic'].includes(id)) runFormat[id] = patch;
    else command[id] = id === 'name' ? next : patch;
  }
  if (Object.keys(runFormat).length) command.runFormat = runFormat;
  if (Object.keys(paragraphFormat).length) command.paragraphFormat = paragraphFormat;
  return command;
}

// Templates change paragraph style definitions. Direct formatting is never flattened.
export function wordStyleSets(tools:OfficeTools,word:Fields,disabled:boolean){
  const styles=records(object(word.styleSheet).styles??word.styles).filter(style=>style.type==='paragraph');
  const ids=['Normal','Title','Heading1','Heading2'];
  const aliases=[['normal','正文'],['title','标题','文档标题'],['heading1','标题1','一级标题'],['heading2','标题2','二级标题']];
  const normalized=(value:unknown)=>stringValue(value).toLowerCase().replace(/\s+/gu,'');
  const targets=aliases.map(names=>styles.find(style=>names.includes(normalized(style.id))||names.includes(normalized(style.name))));
  const key=tools.app.storage(':word:style-set');
  const presets:[Caption,string,number[],string[]][]=[
    [['简洁','Simple'],'#23538c',[11,24,18,15],['一级标题','二级标题']],
    [['中文标题','Chinese headings'],'#374357',[12,22,16,14],['一、标题','（一）标题']],
    [['分级标题','Numbered headings'],'#008078',[11,22,17,14],['1. 标题','1.1. 标题']],
    [['通用办公','Office'],'#305496',[12,22,16,14],['一级标题','二级标题']],
    [['行政公文','Official document'],'#222222',[16,22,16,16],['一、标题','（一）标题']],
    [['论文','Thesis'],'#141414',[12,18,15,14],['1. 标题','1.1. 标题']],
  ];
  const keys=['fontSize','fontFamily','color','bold','italic'];
  const clean=(value:unknown)=>Object.fromEntries(Object.entries(object(value)).filter(([k,v])=>
    keys.includes(k) && (typeof v==='string'||typeof v==='number'||typeof v==='boolean')));
  const open=(anchor:HTMLElement)=>{
    const panel=element('div','menu word-style-sets');
    panel.setAttribute('aria-label',tools.label(['样式集','Style sets']));
    const grid=element('div','word-set-grid');
    panel.append(grid);
    const apply=(formats:Fields[])=>tools.app.act(async()=>{
      const commands=formats.flatMap((runFormat,i)=>{
        if(!Object.keys(runFormat).length)return [];
        const existing=targets[i];
        return [{kind:existing?'word.updateStyle':'word.createStyle',styleId:existing?.id??ids[i],
          ...(existing?{}:{name:ids[i],styleType:'paragraph',quickFormat:true}),runFormat}];
      });
      if(!commands.length)return;
      tools.app.popups.close();
      await tools.dispatch({kind:'document.batch',commands});
    });
    for(const [name,color,sizes,examples] of presets){
      const formats=sizes.map((fontSize,i)=>({fontSize,...(i?{bold:true,color}:{}),
        ...(name[0]==='行政公文'?{fontFamily:i?'黑体':'仿宋'}:name[0]==='论文'?{fontFamily:'宋体'}:{})}));
      const tile=button(tools.label(name),()=>apply(formats));
      tile.replaceChildren();
      [tools.label(['文档标题','Document title']),...examples].forEach((value,i)=>{
        const span=element('span','',value);
        span.style.fontSize=Math.min(19,sizes[i+1]!*.85)+'px';span.style.color=color;tile.append(span);
      });
      tile.append(element('small','',tools.label(name)));
      grid.append(tile);
    }
    const mine=button(tools.label(['我的样式集','My style set']),()=>{
      const stored=JSON.parse(localStorage.getItem(key)??'[]');
      if(Array.isArray(stored))apply(stored.slice(0,4).map(clean));
    });
    mine.disabled=!localStorage.getItem(key);
    const save=button(tools.label(['保存此文档为我的样式集','Save this document as my style set']),()=>{
      localStorage.setItem(key,JSON.stringify(targets.map(style=>clean(style?.runFormat))));
      mine.disabled=false;mine.focus();
    });
    save.disabled=!targets.some(style=>Object.keys(clean(style?.runFormat)).length);
    panel.append(mine,save);
    tools.app.popups.open(anchor,panel,true,false,'bottom');
  };
  return tools.action(['样式集','Style sets'],'layout-grid',open,{disabled});
}
