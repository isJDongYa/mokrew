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
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { readWordPreference, wordValues } from './word-values.js';
import { wordFieldTarget } from '@mokrew/docx-shared/bookmark-fields';
import { captionReferenceParts, referenceNumber } from '@mokrew/docx-shared/reference-number';
import { button, element } from '@mokrew/workbench/ui/elements';
import { wordMissingReferences } from './word-formatting-marks.js';
import { optionalField, itemAt, isList, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { changes, flag, openWordSettings, opt, type Values } from './word-settings.js';

const levels:OfficeOption[] = Array.from({length:9},(_,i)=>[String(i+1),[String(i+1),String(i+1)]]);
const labelOf = (name:string):Caption => [name,name];
const captionLabel = (block:Fields) => records(block.runs).map(run=>/^SEQ\s+["]?([^\s"]+)/iu.exec(stringValue(run.field))?.[1]).find(Boolean);
function sequenceLabel(value:number,style:string) {
  if (style==='ARABIC') return String(value);
  let result='';
  if (style.toLowerCase()==='roman') {
    for (const [amount,symbol] of [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],
      [10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']] as const) while (value>=amount) {result+=symbol;value-=amount}
  } else while (value>0) {value--;result=String.fromCharCode(65+value%26)+result;value=Math.trunc(value/26)}
  return style===style.toLowerCase()?result.toLowerCase():result;
}

// The parser exposes inline drawings separately from the paragraph that owns them.
// Only offer to move a single, immediately adjacent figure caption. An ambiguous
// match must leave the existing paragraphs alone.
export function wordPictureCaptionDialog(tools:WordTools,anchor:HTMLElement,word:Fields,paragraphId:string,drawingId:string) {
  const insert=()=>wordCaptionDialog(tools,anchor,word,paragraphId,{objectKind:'picture',objectId:drawingId});
  const body=records(word.blocks).filter(b=>b.type==='paragraph'||b.type==='table');
  const index=body.findIndex(b=>b.id===paragraphId);
  if(index<0 || records(body[index]?.runs).filter(run=>run.image).length!==1)return insert();
  const matches=[-1,1].flatMap(step=>{
    const block=body[index+step];
    if(block?.type!=='paragraph')return [];
    const fields=records(word.fields).filter(field=>field.paragraphId===block.id && /^SEQ\s/iu.test(stringValue(field.instruction)));
    const value=stringValue(block.text);
    const number=stringValue(fields[0]?.result);
    const prefix=/^\s*(图|Figure)\s*/iu.exec(value);
    if(fields.length!==1 || !number || !prefix || !value.slice(prefix[0].length).startsWith(number)
      || !/^SEQ\s+"?(?:图|Figure)"?(?:\s|$)/iu.test(stringValue(fields[0]?.instruction)))return [];
    return [{id:block.id,placement:step<0?'before':'after',value,label:prefix[1],number}];
  });
  if(matches.length!==1)return insert();
  const existing=itemAt(matches, 0);
  const dialog=openWordSettings(tools,anchor,['题注','Caption'],[{name:['已有题注','Existing caption'],fields:[
    {key:'label',title:['标签','Label'],value:existing.label,disabled:()=>true},
    {key:'number',title:['编号','Number'],value:existing.number,disabled:()=>true},
    {key:'placement',title:['位置','Placement'],value:existing.placement,
      options:opt(['before','在所选对象上方','Above selection'],['after','在所选对象下方','Below selection'])},
  ]}],d=>d.placement===existing.placement?undefined:
    {kind:'word.moveParagraphs',paragraphIds:[stringValue(existing.id)],targetParagraphId:paragraphId,position:d.placement==='before'?'before':'after'},
  node=>{node.textContent=existing.value});
  dialog.querySelector('.word-settings-footer')?.prepend(button(tools.label(['另插题注…','Insert another…']),()=>{
    dialog.close();
    insert();
  }));
}

export function wordCaptionDialog(tools:WordTools,anchor:HTMLElement,word:Fields,paragraphId:string,
  target:{objectKind:string;objectId:string}) {
  const table=target.objectKind==='table';
  const categories=[tools.label(['图','Figure']),tools.label(['表','Table']),tools.label(['公式','Equation'])];
  const blocks=records(word.blocks);
  const key='mokrew.word.caption-labels.v1';
  const normalize=(label:string)=>label.normalize('NFC').toLowerCase();
  const valid=(label:string)=>/^[\p{L}_][\p{L}\p{M}\p{N}_-]{0,39}$/u.test(label);
  const builtins=new Set([...categories,'图','图表','表','公式','Figure','Table','Equation'].map(normalize));
  const custom=new Set<string>();
  const removed=new Set<string>();
  try {
    const saved=object(readWordPreference(key));
    for(const [items,target] of [[saved.labels,custom],[saved.removed,removed]] as const)
      for(const item of wordValues(items))if(typeof item==='string'&&valid(item))target.add(item);
  } catch { /* A damaged local preference must not prevent inserting a caption. */ }
  const labels=[...new Set([...categories,tools.label(['图表','Chart']),...custom,...blocks.map(captionLabel)
    .filter((s):s is string=>!!s && !removed.has(normalize(s)))])];
  const numbers=['ARABIC','ROMAN','roman','ALPHABETIC','alphabetic'].map((v,i):OfficeOption=>
    [v,labelOf(itemAt(['1, 2, 3','I, II, III','i, ii, iii','A, B, C','a, b, c'], i))]);
  const invalid=()=>new Error(tools.label(['标签须以字母或下划线开头，最多 40 个字符，不能包含空格。','Use up to 40 letters, digits, underscores or hyphens. Start with a letter or underscore.']));
  const actual=(d:Values)=>d.label||d.custom?.trim()||'';
  const dialog=openWordSettings(tools,anchor,['题注','Insert caption'],[{name:['题注','Caption'],fields:[
    {key:'label',title:['标签','Label'],value:categories[table?1:target.objectKind==='equation'?2:0],
      options:[...labels.map((s):OfficeOption=>[s,labelOf(s)]),['',['新建标签','New label']]]},
    {key:'custom',title:['新标签','New label'],disabled:d=>!!d.label},
    {key:'placement',title:['位置','Placement'],disabled:()=>target.objectKind==='paragraph',value:table?'before':'after',
      options:opt(['before','在所选对象上方','Above selection'],['after','在所选对象下方','Below selection'])},
    {key:'format',title:['编号','Numbering'],value:'ARABIC',options:numbers},
    {key:'restartLevel',title:['按标题重新编号','Restart after heading'],value:'',options:[
      ['',['连续编号','Continuous']],...levels.map(([id]):OfficeOption=>[id,['标题 '+id,'Heading '+id]])]},
    flag('omitLabel',['不含标签','Exclude label'],false),flag('omitSpace',['不含空格','Omit space'],false,d=>d.omitLabel==='true'),
    {key:'text',title:['题注文字','Caption text']},
  ]}],d=>{
    if (!valid(actual(d))) throw invalid();
    return {kind:'word.insertCaption',paragraphId,...target,label:actual(d),placement:d.placement??'after',...optionalField('format',d.format),text:d.text??'',
      ...(d.restartLevel ? {restartLevel:Number(d.restartLevel)} : {}),
      omitLabel:d.omitLabel==='true',omitSpace:d.omitSpace==='true'};
  },(node,d)=>{
    const location=blocks.findIndex(b=>b.id===(table?target.objectId:paragraphId));
    let count=0;
    for (const block of blocks.slice(0,location<0?blocks.length:location+(d.placement==='before'?0:1))) {
      if (d.restartLevel && block.outlineLevel === Number(d.restartLevel)-1) count=0;
      for (const run of records(block.runs)) {
        const field=stringValue(run.field);
        if (captionLabel({runs:[run]})?.toLowerCase()!==actual(d).toLowerCase() || run.fieldContinuation) continue;
        const reset=/\\r\s+(\d+)/iu.exec(field);
        if (reset) count=Number(reset[1]);
        else if (!/\\c\b/iu.test(field)) count++;
      }
    }
    node.textContent=(d.omitLabel==='true'?'':actual(d)+(d.omitSpace==='true'?'':' '))+sequenceLabel(count+1,d.format ?? 'decimal')
      +(d.text?.trim()?' — '+d.text.trim():'');
  },undefined,d=>{
    // Label management is a local preference, separate from the document's SEQ fields.
    // Apply the draft only after a successful caption command, never on cancel.
    const name=actual(d);
    if(!builtins.has(normalize(name)))custom.add(name);
    removed.delete(normalize(name));
    try {localStorage.setItem(key,JSON.stringify({labels:[...custom],removed:[...removed]}))} catch { /* local storage unavailable */ }
  });
  const select=dialog.querySelector<HTMLSelectElement>('select[name=label]');
  if (!select) return;
  const format=dialog.querySelector<HTMLSelectElement>('select[name=format]');
  if (!format) return;
  const set=(field:HTMLSelectElement,value:string)=>{
    field.value=value;
    field.dispatchEvent(new Event('change',{bubbles:true}));
  };
  const add=button(tools.label(['新建标签','New label']),()=>{
    openWordSettings(tools,add,['新建标签','New label'],[{name:['标签','Label'],fields:[
      {key:'name',title:['标签名称','Label name'],required:true},
    ]}],draft=>{
      const name=(draft.name ?? '').trim();
      if(!valid(name))throw invalid();
      if([...select.options].some(option=>normalize(option.value)===normalize(name)))
        throw new Error(tools.label(['该标签已存在。','This label already exists.']));
      custom.add(name);
      removed.delete(normalize(name));
      select.add(new Option(name,name),select.options.length-1);
      set(select,name);
      return undefined;
    });
  });
  const remove=button(tools.label(['删除标签','Delete label']),()=>{
    if (!select.value || builtins.has(normalize(select.value))) return;
    const name=select.value;
    custom.delete(name);
    removed.add(normalize(name));
    select.remove(select.selectedIndex);
    set(select,itemAt(categories, table?1:target.objectKind==='equation'?2:0));
  });
  const syncDelete=()=>{remove.disabled=!select.value||builtins.has(normalize(select.value))};
  select.addEventListener('input',syncDelete);
  select.addEventListener('change',syncDelete);
  syncDelete();
  const numbering=button(tools.label(['编号…','Numbering…']),()=>{
    openWordSettings(tools,numbering,['题注编号','Caption numbering'],[{name:['编号','Numbering'],fields:[
      {key:'numberStyle',title:['格式','Format'],value:format.value,options:numbers},
    ]}],draft=>{set(format,draft.numberStyle ?? 'decimal');return undefined},
    (node,draft)=>{node.textContent=[1,2,3].map(n=>sequenceLabel(n,draft.numberStyle ?? 'decimal')).join(', ')});
  });
  dialog.querySelector('.word-settings-footer')?.prepend(add,remove,numbering);
}

function pageLabel(pane:Element|null,id:string) {
  const node = pane?.querySelector<HTMLElement>('.document-body [data-paragraph="'+ CSS.escape(id)+'"]');
  const owner = node?.closest<HTMLElement>('[data-document-page]');
  return owner?.dataset.pageLabel ?? owner?.dataset.wordPageLabel ?? owner?.dataset.documentPage;
}

export function wordContentsDialog(tools:WordTools,anchor:HTMLElement,word:Fields,paragraphId:string,table:Fields|undefined,
  settle:(command:WordFieldRequest)=>Promise<WordDocumentEditCommand>,figures=false,insertion?:Fields) {
  const pane=anchor.closest('.document-pane');
  const options = object(table?.headingOptions);
  const ignored = new Set([...records(word.contentsTables),...records(word.manualContents)].flatMap(tab=>
    isList(tab.ownerParagraphIds)?tab.ownerParagraphIds:isList(tab.paragraphIds)?tab.paragraphIds:[]));
  const blocks = records(word.blocks).filter(block=>block.type==='paragraph' && !ignored.has(block.id));
  const used = new Set(blocks.map(block=>block.styleId));
  const mappings = records(options.styles);
  const styles = records(word.styles).filter(style=>style.type==='paragraph' && (used.has(style.id)||mappings.some(m=>m.name===style.name)));
  const styleLevels:OfficeOption[]=[['',['不映射','None']],...levels];
  const captions = [...new Set(blocks.map(captionLabel).filter((s):s is string=>!!s))];
  const useFigureOptions=figures||!!options.entryId||!!options.styleOnly;
  const figureLabels=[...new Set([...captions,...['表','图','图表','公式']])];
  const settings = (values:Values)=>({
    pages:values.pages==='true',alignRight:values.right==='true',...optionalField('leader',values.leader),hyperlinks:values.links==='true',
    ...optionalField('entryId',values.fromEntry==='true'?values.entryId:undefined),
    styleOnly:values.fromStyle==='true',
    ...optionalField('caption', values.fromEntry==='true'||values.fromStyle==='true'?'':values.caption),
    styles:values.fromStyle==='true'?(values.figureStyle ? [{styleId:values.figureStyle,level:1}] : []):
      styles.flatMap(style=>values['style-'+style.id] ? [{styleId:stringValue(style.id),level:Number(values['style-'+style.id])}]:[]),
  });
  openWordSettings(tools,anchor,figures?['图表目录','Table of figures']:['目录设置','Table of contents settings'],[
    {name:figures?['图表目录','Table of figures']:['目录','Contents'],fields:[
      {key:'caption',disabled:d=>d.fromEntry==='true'||d.fromStyle==='true',title:figures?['题注标签','Caption label']:['收录内容','Entries'],value:options.caption??(figures?figureLabels[0]:''),
        options:[['',figures?['无','None']:['标题和样式','Headings and styles']],...(figures?figureLabels:captions).map((s):OfficeOption=>[s,labelOf(s)])]},
      {key:'depth',visible:()=>!figures,title:['显示级数','Show levels'],value:wordValues(options.levels)[1]??3,options:levels,disabled:v=>!!v.caption},
      flag('pages',['显示页码','Show page numbers'],!options.omit),
      flag('right',['页码右对齐','Right align page numbers'],table?.alignRight!==false,v=>v.pages!=='true'),
      {key:'leader',title:['制表符前导符','Tab leader'],value:table?.leader??'dot',
        options:opt(['dot','……','……'],['hyphen','----','----'],['underscore','____','____'],['none','无','None']),
        disabled:v=>v.pages!=='true'||v.right!=='true'},
      flag('links',['使用超链接','Use hyperlinks'],options.hyperlinks!==false),
    ],...(useFigureOptions ? {options:{name:['选项…','Options…'],title:['图表目录选项','Table of figures options'],footer:true,fields:[
      {...flag('fromStyle',['样式','Style'],!!options.styleOnly),link:(d):Values=>d.fromStyle==='true'?{fromEntry:'false'}:{}},
      {key:'figureStyle',title:['题注样式','Caption style'],options:styles.map(s=>[stringValue(s.id),labelOf(stringValue(s.name??s.id))]),
        value:styles.find(s=>mappings.some(m=>m.name===s.name)||s.id==='Caption')?.id??styles[0]?.id,disabled:d=>d.fromStyle!=='true'},
      {...flag('fromEntry',['目录项域','Table entry fields'],!!options.entryId),link:(d):Values=>d.fromEntry==='true'?{fromStyle:'false'}:{}},
      {key:'entryId',title:['标识符','Identifier'],value:options.entryId??'A',disabled:d=>d.fromEntry!=='true',
        options:[...'ABCDEFGHIJKLMNOPQRSTUVWXYZ'].map(v=>[v,labelOf(v)])},
    ]}} : {})},
    ...useFigureOptions?[]:[{name:['样式映射','Style mapping'] as const,fields:styles.map(style=>({key:'style-'+style.id,title:labelOf(stringValue(style.name??style.id)),
      value:mappings.find(item=>item.name===(style.name??style.id))?.level??'',options:styleLevels,disabled:(v:Values)=>!!v.caption}))}],
  ],values=>settle({...(table?{kind:'word.updateHeadingContents',tableId:stringValue(table.id),scope:'all'}:
    {kind:'word.insertHeadingContents',afterParagraphId:paragraphId,...insertion}),depth:Number(values.depth),contentsOptions:settings(values)}),(preview,values)=>{
    const draft=settings(values);
    preview.classList.add('word-contents-preview');
    preview.replaceChildren();
    for (const block of blocks) {
      const mapped=draft.styles.find(style=>style.styleId===block.styleId);
      const entry=draft.entryId&&records(word.fields).find(f=>f.paragraphId===block.id&&/^TC\s/iu.test(stringValue(f.instruction))&&
        /\\f\s+"?([a-z])/iu.exec(stringValue(f.instruction))?.[1]?.toUpperCase()===draft.entryId);
      const text=entry?/^TC\s+"([^"]+)"/iu.exec(stringValue(entry.instruction))?.[1]??'':
        (isList(block.runs)?records(block.runs).filter(r=>!r.hidden&&!r.noteReference).map(r=>stringValue(r.text)).join(''):
          stringValue(block.text)).replace(/\s+/gu,' ').trim();
      const level = draft.entryId?entry?1:0:draft.styleOnly?mapped?.level??0:draft.caption ? captionLabel(block)===draft.caption?1:0
        : mapped?.level ?? (typeof block.outlineLevel==='number' && block.outlineLevel<Number(values.depth) ? block.outlineLevel+1 : 0);
      if (!level || !text) continue;
      const row=element('div');
      row.style.paddingInlineStart=(level-1)*14+'pt';
      const title=element('span','',text);
      if (draft.hyperlinks) title.style.textDecoration='underline';
      row.append(title);
      if (draft.pages) {
        const leader=element('i');
        if (draft.alignRight) {
          leader.style.flex='1';
          if (draft.leader!=='none') leader.style.borderBottom='1px '+(draft.leader==='hyphen'?'dashed':draft.leader==='dot'?'dotted':'solid');
        }
        row.append(leader,element('span','',pageLabel(pane,stringValue(block.id))??'–'));
      }
      preview.append(row);
    }
    if (!preview.childElementCount) preview.textContent=tools.label(['没有匹配条目','No matching entries']);
    const submit=preview.closest('form')?.querySelector<HTMLButtonElement>('button[type=submit]');
    if (submit) submit.disabled=!preview.childElementCount;
  });
}

function referenceTarget(instruction: unknown) {
  const target = wordFieldTarget(instruction);
  if (target && ['REF','PAGEREF','NOTEREF'].includes(target.command)) return target.name.toLowerCase();
  return undefined;
}

export function sourceTools(tools:WordTools,word:Fields,paragraphId:string,locate?: (id:string)=>void) {
  const blocks=records(word.blocks);
  const bookmarks=records(word.bookmarks);
  const fields=records(word.fields).filter(f=>f.sourcePartPath===word.documentPart);
  const unresolved=wordMissingReferences(word);
  const missing=fields.filter(f=>unresolved.has(stringValue(f.id)));
  const controls:HTMLElement[]=[];
  if (missing.length && locate) {
    const label=['定位失效引用','Find missing reference'] as const;
    controls.push(missing.length===1 ? tools.action(label,'map-pin',()=>locate(stringValue(itemAt(missing, 0).id))) :
      tools.menu(label,'map-pin',missing.map((field,index)=>({
        label:(index+1)+' · '+stringValue(field.result).slice(0,60)+' · '+stringValue(field.instruction),
        run:()=>locate(stringValue(field.id)),
      }))));
  }
  const source=blocks.find(block=>block.type==='paragraph' && block.id===paragraphId);
  const caption=source?.styleId==='Caption' && captionLabel(source);
  const attached=bookmarks.filter(b=>b.startParagraphId===paragraphId);
  if (!source || !(caption || attached.length && (source.listMarker || typeof source.outlineLevel==='number'))
    || word.trackChanges || object(object(word.settings).documentProtection).enforcement || source.contentControl) return controls;
  const toc=new Set(records(word.contentsTables).flatMap(t=>isList(t.paragraphIds)?t.paragraphIds:[]));
  const markers=[...bookmarks,...records(word.comments)];
  if (toc.has(paragraphId) || markers.some(m=>m.startParagraphId!==m.endParagraphId &&
    (m.startParagraphId===paragraphId || m.endParagraphId===paragraphId))) return controls;
  const index=blocks.indexOf(source);
  const sections=records(word.sections);
  if (sections.slice(0,-1).some(s=>s.endBlockIndex===index+1)) return controls;
  const names=new Set(attached.map(b=>stringValue(b.name).toLowerCase()));
  const references=fields.filter(f=>!toc.has(f.paragraphId) && names.has(referenceTarget(f.instruction)??''));
  const destinations:OfficeOption[]=blocks.flatMap((b,i)=>b.type==='paragraph' && b!==source && !b.contentControl &&
    !toc.has(b.id) && stringValue(b.text).trim()?[[stringValue(b.id),labelOf((i+1)+' · '+stringValue(b.text).slice(0,76))] as const]:[]);
  if (!destinations.length) return controls;
  const allowDelete=!!caption && !records(word.comments).some(c=>c.startParagraphId===paragraphId)
    && !records(source.runs).some(run=>run.drawing || run.image || run.noteReference || run.revision || run.contentControl)
    && !fields.some(f=>f.paragraphId===paragraphId && f.locked);
  const title=caption ? ['管理题注','Manage caption'] as const : ['移动引用源','Move reference source'] as const;
  controls.push(tools.action(title,'move',anchor=>openWordSettings(tools,anchor,title,[{name:title,fields:[
    {key:'operation',title:['操作','Action'],value:'before',options:[...opt(['before','移到段落之前','Move before paragraph'],
      ['after','移到段落之后','Move after paragraph']),...(allowDelete?opt(['delete','删除题注','Delete caption']):[])]},
    {key:'destination',title:['目标段落','Destination'],options:destinations,visible:v=>v.operation!=='delete'},
  ]}],v=>v.operation==='delete' && allowDelete ? {kind:'word.deleteParagraph',paragraphId} :
    {kind:'word.moveParagraphs',paragraphIds:[paragraphId],targetParagraphId:v.destination??'',position:v.operation==='after'?'after':'before'},
    (preview,v)=>{
      const removing=v.operation==='delete';
      preview.textContent=stringValue(source.text)+'\n'+tools.label(['交叉引用','Cross-references'])+' × '+references.length
        + (removing && references.length ? '\n'+tools.label(['删除后可用“定位失效引用”逐项检查。','Use Find missing reference after deletion.']) : '')
        + (caption ? '\n'+tools.label(['更新整个目录时将按新顺序编号。','Update the entire table to renumber the captions.']) : '');
    })));
  return controls;
}

type Candidate = { key:string; id:string; title:string; text:string; kind:string; number?:string; captionFieldId?:string; sequence?:string; labelNumber?:string; description?:string; bookmark?:string; bookmarkText?:()=>string; note?:string; from?:number; to?:number };
export function wordCrossReference(tools:WordTools,anchor:HTMLElement,word:Fields,paragraphId:string,offset:number) {
  const blocks = records(word.blocks);
  const pane=anchor.closest('.document-pane');
  const entries:Candidate[]=[];
  const sequences = new Map(records(word.fields).filter(f=>f.sourcePartPath===word.documentPart &&
    /^SEQ\s/iu.test(stringValue(f.instruction)) && !f.hiddenByParent && !f.preserveReason).map(f=>[f.id,f]));
  const positions=new Map<string,number>();
  const sources=new Map<string,Fields>();
  let tableIndex=0;
  // Keep inline bookmark offsets in the same paragraph order as REF evaluation,
  // including paragraphs inside table cells. Relative references use block order.
  const ordered: Fields[]=[];
  const paragraphIndex = new Map<string,number>();
  const collect=(b:Fields,index:number)=>{
    const id=stringValue(b.id);
    if (id) {
      positions.set(id,index);
      sources.set(id,b);
      if (b.type==='paragraph') {
        paragraphIndex.set(id,ordered.length);
        ordered.push(b);
      }
    }
    if (b.type==='table') for (const row of records(b.rows)) for (const cell of records(row.cells)) {
      for (const child of records(cell.blocks)) collect(child,index);
    }
  };
  blocks.forEach(collect);
  const kinds = opt(['list','编号项','Numbered item'],['heading','标题','Heading'],['bookmark','书签','Bookmark'],
    ['footnote','脚注','Footnote'],['endnote','尾注','Endnote'],['table','表格','Table'],['picture','图','Figure'],['equation','公式','Equation'],['caption','题注','Caption']);
  const add=(candidate:Omit<Candidate,'key'>)=>entries.push({...candidate,key:candidate.kind+'-'+entries.length});
  const position = (id:string)=>positions.get(id)??-1;
  for (const b of blocks) {
    if (b.type==='table') {
      const rows=records(b.rows);
      const cells=rows.flatMap(row=>records(row.cells));
      // Without a SEQ caption, use an actual paragraph as the table's link destination.
      const paragraphs=cells.flatMap(cell=>records(cell.blocks)).filter(p=>p.type==='paragraph');
      tableIndex++;
      const source=paragraphs.find(p=>stringValue(p.text).trim() && p.id!==paragraphId);
      if (source) {
        const text=stringValue(source.text);
        const title=tools.label(['表格 ','Table '])+tableIndex+' · '+rows.length+' × '+records(rows[0]?.cells).length+' · '+text.slice(0,70);
        add({id:stringValue(source.id),text,title,kind:'table'});
      }
      continue;
    }
    if (b.type!=='paragraph'||b.id===paragraphId) continue;
    const id=stringValue(b.id),text=stringValue(b.text).trim();
    const number=referenceNumber(b, sources.get(paragraphId), 'n');
    const base={id,title:text.slice(0,110),text,...optionalField('number', number)};
    if (typeof b.outlineLevel==='number'&&b.outlineLevel<9&&text) add({...base,kind:'heading'});
    if (b.listMarker && b.listType!=='bullet' && object(b.listMarker).numberFormat!=='bullet' && text) add({...base,kind:'list',title:[number,base.title].filter(Boolean).join(' ')});
    const label=captionLabel(b);
    if (label) {
      const field = b.styleId==='Caption' && records(b.runs).map(run=>sequences.get(run.fieldId)).find(Boolean);
      const caption = field ? {...base,captionFieldId:stringValue(field.id),sequence:stringValue(field.result),
        ...captionReferenceParts(records(b.runs),stringValue(field.id))} : base;
      add({...caption,kind:/^(?:table|表)/iu.test(label)?'table':/^(?:equation|公式)/iu.test(label)?'equation':'picture'});
      add({...caption,kind:'caption'});
    }
    let runStart=0;
    for (const run of records(b.runs)) {
      const runEnd=runStart+stringValue(run.text).length;
      const ref=object(run.noteReference);
      if (ref.noteId!==undefined) {
        const kind=stringValue(ref.noteType);
        const note=records(word[kind+'s']).find(n=>n.id===ref.noteId);
        const title=records(note?.blocks).map(p=>stringValue(p.text)).join(' ')||text;
        const key=kind+':'+stringValue(ref.noteId);
        const label=pane?.querySelector<HTMLElement>('.document-body [data-word-note-ref="'+CSS.escape(key)+'"]')?.textContent;
        if (label) add({...base,kind,note:label,title:label+' · '+title.slice(0,110)});
      }
      if (run.math || run.equation) {
        const expression=stringValue(object(run.math??run.equation).linear)||stringValue(run.text);
        add({...base,kind:'equation',title:expression||text||tools.label(['公式','Equation']),
          text:expression||text,from:runStart,to:runEnd});
      }
      runStart=runEnd;
    }
  }
  for (const item of records(word.bookmarks)) {
    const name=stringValue(item.name),id=stringValue(item.startParagraphId);
    const first=paragraphIndex.get(id),last=paragraphIndex.get(stringValue(item.endParagraphId));
    if (!name || id===paragraphId || first===undefined || last===undefined || last<first || item.endOffset===undefined) continue;
    const fragment=(index:number)=>stringValue(itemAt(ordered, index).text).slice(
      index===first?numeric(item.startOffset):0,index===last?numeric(item.endOffset):undefined);
    // Do not allocate a whole multi-page selection for each menu item.
    let excerpt='';
    for (let i=first; i<=last && excerpt.length<60; i++) {
      const part=fragment(i).trim();
      if (part) excerpt+=(excerpt?' ':'')+part.slice(0,60);
    }
    let value:string|undefined;
    const bookmarkText=()=>value??=Array.from({length:last-first+1},(_,i)=>fragment(first+i)).join('\n');
    add({kind:'bookmark',id,bookmark:name,title:name+(excerpt?' · '+excerpt.slice(0,60):''),text:excerpt,bookmarkText});
  }
  const selected=(v:Values)=>entries.find(e=>v.target===e.key&&e.kind===v.kind);
  const numberSwitch=(mode?:string)=>mode==='number'?'n':mode==='fullNumber'?'w':mode==='relativeNumber'?'r':undefined;
  const result=(e:Candidate,mode='text')=>{
    const numbering=numberSwitch(mode);
    return mode==='labelNumber' || mode==='description' ? e[mode] : mode==='captionNumber'?e.sequence:mode==='page'?pageLabel(pane,e.id) : mode==='relative'
    ? position(e.id)<position(paragraphId)?tools.label(['上方','above']):tools.label(['下方','below'])
    :numbering?referenceNumber(sources.get(e.id),sources.get(paragraphId),numbering):mode==='note'?e.note:e.bookmarkText?.()??e.text;
  };
  openWordSettings(tools,anchor,['交叉引用','Cross-reference'],[{name:['引用目标','Reference target'],submitName:['插入','Insert'],fields:[
    {key:'kind',title:['引用类型','Reference type'],options:kinds,value:'list',link:v=>({
      target:entries.find(e=>e.kind===v.kind)?.key??'',mode:v.kind==='list'?'page':['footnote','endnote'].includes(v.kind ?? '')?'note':'text',
    })},
    {key:'target',title:['引用目标','Reference target'],required:true,choices:v=>[['',['请选择','Select an item']],
      ...entries.filter(e=>e.kind===v.kind).map((e):OfficeOption=>[e.key,labelOf(e.title)])]},
    {key:'mode',title:['引用内容','Insert reference to'],value:'page',choices:v=>[
      ...(['footnote','endnote'].includes(v.kind ?? '')?opt(['note',v.kind==='footnote'?'脚注编号':'尾注编号','Note number']):
        opt(['text',v.kind==='heading'?'标题文字':v.kind==='bookmark'?'书签文字':selected(v)?.captionFieldId || v.kind==='caption'?'整项题注':'段落文字','Text'])),
      ...(selected(v)?.sequence?opt(['captionNumber','仅题注编号','Caption number only']):[]),
      ...(selected(v)?.labelNumber?opt(['labelNumber','仅标签和编号','Only label and number']):[]),
      ...(selected(v)?.description?opt(['description','仅题注文字','Only caption text']):[]),
      ...opt(['page','页码','Page number'],['relative','上方或下方','Above/below']),
      ...(selected(v)?.number?opt(['relativeNumber','段落编号（相对上下文）','Paragraph number (relative context)'],
        ['number','段落编号（无上下文）','Paragraph number (no context)'],['fullNumber','段落编号（完整上下文）','Paragraph number (full context)']):[])]},
    flag('link',['插入为超链接','Insert as hyperlink'],true),
  ]}],v=>{
    const entry=selected(v);
    if (!entry) return;
    if (entry.captionFieldId && (v.mode==='captionNumber'||v.mode==='text'||v.mode==='labelNumber'||v.mode==='description')) {
      return {kind:'word.insertCaptionReference',paragraphId,offset,captionFieldId:entry.captionFieldId,
        referencePart:v.mode==='captionNumber'?'number':v.mode==='text'?'full':v.mode,hyperlink:v.link==='true'};
    }
    const name=entry.bookmark??'_Ref'+crypto.randomUUID().replaceAll('-','');
    const source=sources.get(entry.id);
    const command:WordCommand<'word.insertField'> = {kind:'word.insertField',paragraphId,offset,representation:'simple',
      instruction:(v.mode==='page'?'PAGEREF ':v.mode==='note'?'NOTEREF ':'REF ')+name+
        (v.mode==='relative'?' \\p':numberSwitch(v.mode)?' \\'+numberSwitch(v.mode):'')+(v.link==='true'?' \\h':''),
      result:result(entry,v.mode)??''};
    return entry.bookmark?command:changes([{kind:'word.insertBookmark',name,startParagraphId:entry.id,startOffset:entry.from??0,
      endParagraphId:entry.id,endOffset:entry.to??stringValue(source?.text).length},command]);
  },(preview,v)=>{
    const entry=selected(v);
    preview.textContent=entry ? [entry.title,tools.label(['第 ','Page '])+(pageLabel(pane,entry.id)??'–'),result(entry,v.mode)].join(' · '):
      tools.label(['选择目标以预览引用内容','Select a target to preview']);
  });
}
