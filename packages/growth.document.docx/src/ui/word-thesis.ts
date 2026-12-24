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
import { element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import { optionalField, isList, type Fields, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { cm, openWordSettings, opt, type Values } from './word-settings.js';
import { wordStyleTemplates, type WordStylePreset } from './word-style-controls.js';

type Binding={school:string;major:string;style:string};
const option=(name:string):OfficeOption=>[name,[name,name]];
const valid=(name:unknown):name is string=>typeof name==='string' && !!name.trim() && name.length<=100;
const normalized=(name:string)=>name.trim().normalize('NFC').toLowerCase();
const create=(d:Values)=>d.action==='register';
const remove=(d:Values)=>d.action==='remove';

// Store references to existing local style sets. No document text or source path belongs in the catalog.
export function openWordThesis(tools:WordTools,anchor:HTMLElement,word:Fields,hold?:()=> (()=>void)|undefined) {
  const label=(name:Caption)=>tools.label(name);
  const {storage,entries,command,sample}=wordStyleTemplates(tools,word);
  const templates=entries();
  const names=new Map(templates.map(({key,name})=>[key,name]));
  const key=storage.key+':thesis';
  function read():Binding[] {
    const data=localStorage.getItem(key);
    if(!data)return [];
    const rows:unknown=JSON.parse(data);
    if(!isList(rows))throw new Error(label(['本机模板清单无效。','Invalid local template list.']));
    return rows.map(row=>{
      const {school,major,style}=object(row);
      if(!valid(school)||!valid(major)||typeof style!=='string')
        throw new Error(label(['本机模板清单无效。','Invalid local template list.']));
      return {school,major,style};
    });
  }
  const rows=read();
  const schools=[...new Set(rows.map(row=>row.school))].map(option);
  const resolve=(d:Values)=>!create(d)&&rows.find(row=>row.school===d.school&&row.major===d.major);
  const name=(style:string):OfficeOption=>{
    const text=names.get(style)??label(['原样式集不可用','Original style set unavailable']);
    return [style,[text,text]];
  };
  const visible=(d:Values)=>!create(d);
  const selected=(d:Values)=>templates.find(template=>template.key===d.style);
  const preview=thesisPreview(tools,word,sample);
  const actions:OfficeOption[]=opt(['apply','应用到当前文稿','Apply to this document'],['register','登记本机模板','Register local template']);
  if(rows.length)actions.push(['remove',['移除本机模板','Remove local template']]);
  const dialog=openWordSettings(tools,anchor,['论文排版','Thesis layout'],[{
    name:['本机模板','Local templates'],
    submitDisabled:d=>create(d)?!valid(d.schoolName)||!valid(d.majorName):remove(d)?!resolve(d):!selected(d),
    fields:[
      {key:'action',title:['操作','Action'],options:actions,value:'apply'},
      {key:'school',title:['院校','Institution'],value:'',visible,
        choices:d=>remove(d)?schools:[...opt(['','通用','General']),...schools]},
      {key:'major',title:['专业','Program'],value:'',visible,disabled:d=>!d.school,
        choices:d=>d.school?rows.filter(row=>row.school===d.school).map(row=>option(row.major)):opt(['','不限','All'])},
      {key:'schoolName',title:['院校名称','Institution name'],visible:create,required:true},
      {key:'majorName',title:['专业名称','Program name'],visible:create,required:true},
      {key:'style',title:['本机样式集','Local style set'],value:'Thesis',disabled:d=>!!resolve(d),choices:d=>{
        const binding=resolve(d);
        return binding?[name(binding.style)]:templates.map(template=>name(template.key));
      }},
      {key:'scope',title:['预览','Preview'],value:'first',options:opt(['first','首节段落','First section'],
        ['contents','目录','Contents'],['references','参考文献','References'])},
    ],
  }],d=>{
    const template=selected(d);
    if(d.action==='apply')return template&&command(template.formats);
    const current=read();
    if(create(d)){
      const school=(d.schoolName ?? '').trim(),major=(d.majorName ?? '').trim();
      if(!template||!valid(school)||!valid(major))throw new Error(label(['请填写院校和专业。','Enter an institution and a program.']));
      const found=current.filter(row=>normalized(row.school)===normalized(school));
      if(found.some(row=>normalized(row.major)===normalized(major)))
        throw new Error(label(['该院校和专业已有模板。','A template already exists for this institution and program.']));
      current.push({school:found[0]?.school??school,major,style:template.key});
    }else{
      const index=current.findIndex(row=>row.school===d.school&&row.major===d.major&&row.style===d.style);
      if(index<0)throw new Error(label(['本机模板有变，请重新打开。','Local templates changed. Reopen this dialog.']));
      current.splice(index,1);
    }
    localStorage.setItem(key,JSON.stringify(current));
    return undefined;
  },(node,d)=>{
    const action=create(d)?label(['只在本机保存院校、专业与样式集的对应关系。','Save this association locally without editing the document.'])
      :remove(d)?label(['只移除本机对应关系，保留样式集和原文。','Remove only the association. Keep the style set and document.'])
      :label(['更新全文的正文、文档标题、一级和二级标题样式。保留直接格式。','Update Normal, Title, Heading 1 and Heading 2 throughout the document. Keep direct formatting.']);
    preview(node,d.scope ?? '',selected(d)?.formats,action);
  },hold?.());
  dialog.classList.add('word-thesis');
}

function thesisPreview(tools:WordTools,word:Fields,sample:ReturnType<typeof wordStyleTemplates>['sample']) {
  const label=(name:Caption)=>tools.label(name);
  const body=records(word.blocks);
  const first=records(word.sections)[0],layout=object(first?.pageLayout);
  const visible=(p:Fields)=>p.type==='paragraph'&&!!stringValue(p.text).trim();
  const paragraphs=body.filter(visible);
  const lead=body.slice(0,typeof first?.endBlockIndex==='number'?first.endBlockIndex:body.length).filter(visible);
  const tables=[...records(word.contentsTables),...records(word.manualContents)];
  const owners=new Set(tables.flatMap(tab=>isList(tab.ownerParagraphIds)?tab.ownerParagraphIds:
    isList(tab.paragraphIds)?tab.paragraphIds:[]));
  const contents=paragraphs.filter(b=>owners.has(b.id));
  const headings=paragraphs.filter(b=>!owners.has(b.id)&&typeof b.outlineLevel==='number'&&b.outlineLevel<3);
  const sources=records(object(word.bibliography).sources);
  const fields=records(word.fields).filter(f=>/^\s*BIBLIOGRAPHY\b/iu.test(stringValue(f.instruction)));
  const ids=new Set(fields.map(f=>f.paragraphId));
  const references=paragraphs.filter(b=>ids.has(b.id)||/^(?:bibliography|参考文献)$/iu.test(stringValue(b.styleId)));
  const size=typeof layout.width==='number'&&typeof layout.height==='number'?
    ' · '+cm(layout.width)+' × '+cm(layout.height)+' cm':'';
  let last:{scope:string;formats?:WordStylePreset[];action:string}|undefined;
  return (node:HTMLElement,scope:string,formats:WordStylePreset[]|undefined,action:string)=>{
    if(last?.scope===scope && last.formats===formats && last.action===action)return;
    last={scope,...optionalField('formats', formats),action};
    const sheet=element('div','word-thesis-sheet');
    sheet.dataset.scope=scope;
    sheet.tabIndex=0;
    let caption='';
    if(scope==='first'){
      caption=label(['首节 · '+lead.length+' 个非空段落','First section · '+lead.length+' nonempty paragraphs'])+size;
      for(const block of lead.slice(0,30))sheet.append(sample(block,formats??[]));
      if(lead.length>30)caption+=label([' · 预览前 30 段',' · First 30 shown']);
      if(!lead.length)sheet.textContent=label(['首节没有可预览的正文。','No body text in this section.']);
    }else if(scope==='contents'){
      caption=tables.length?label(['已有目录 · 保留目录域和专用样式','Existing contents · Fields and TOC styles are preserved'])
        :label(['未插入目录 · 按前三个大纲级别预览，不新建目录','No table of contents · Preview of three outline levels only']);
      const items=tables.length?contents:headings;
      for(const block of items.slice(0,50)){
        const row=element('p','',stringValue(block.text));
        if(!tables.length&&typeof block.outlineLevel==='number')row.style.paddingInlineStart=block.outlineLevel+'em';
        sheet.append(row);
      }
      if(items.length>50)caption+=label([' · 预览前 50 项',' · First 50 shown']);
      if(!items.length)sheet.textContent=label(['没有可预览的目录项。','No entries to preview.']);
    }else{
      caption=label(['参考文献 · '+sources.length+' 条来源 · 保留引文、文献域和专用样式',
        'References · '+sources.length+' sources · Keep citations, bibliography fields and dedicated styles']);
      for(const block of references.slice(0,50))sheet.append(sample(block,formats??[]));
      if(!references.length)sheet.textContent=label(['未识别出参考文献段落，不会自动生成。','No bibliography paragraphs found. None will be generated.']);
      if(references.length>50)caption+=label([' · 预览前 50 项',' · First 50 shown']);
    }
    sheet.setAttribute('aria-label',caption);
    node.replaceChildren(element('div','word-thesis-caption',caption),sheet,element('div','word-thesis-caption',action));
  };
}
