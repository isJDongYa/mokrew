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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { button } from '@mokrew/workbench/ui/elements';
import { defaultWordNoteFormat, pageNumberText } from '@mokrew/docx-shared/note-numbering';
import {wordFragmentStart,wordSourceOffset} from './word/render/word-paragraph-flow.js';
import { optionalField, itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import {changes,flag,openWordSettings,opt,unit,wordLauncher,type Field,type Values} from './word-settings.js';

export function wordNoteTools(tools:WordTools,word:Fields,sectionId:string,paragraphId:string,offset:number,canInsert:boolean) {
  const sections=records(word.sections);
  const current=sections.find(s=>s.id===sectionId)??sections[0];
  const disabled=word.trackChanges===true||object(object(word.settings).documentProtection).enforcement===true;
  const types=['footnote','endnote'] as const;
  const title=(foot:boolean):Caption=>foot?['脚注','Footnote']:['尾注','Endnote'];
  const convert=types.map(type=>{
    const foot=type==='footnote';
    const notes=records(word[type+'s']).filter(n=>n.paragraphId);
    return tools.form(foot?['脚注转尾注','Convert footnote to endnote']:['尾注转脚注','Convert endnote to footnote'],'replace',[{
      id:'id',label:title(foot),options:notes.map(n=>{
        const label=stringValue(n.text).trim().replace(/\s+/gu,' ').slice(0,90)||stringValue(n.id);
        return [stringValue(n.id),[label,label]] as const;
      }),value:stringValue((notes.find(n=>n.paragraphId===paragraphId)??notes[0])?.id),
    }],notes.length&&!disabled?v=>({kind:foot?'word.convertFootnoteToEndnote':'word.convertEndnoteToFootnote',noteId:v.id}):undefined);
  });
  const settings=wordLauncher(tools,['脚注和尾注','Footnotes and endnotes'],anchor=>{
    const pages=types.map(type=>{
      const foot=type==='footnote';
      const props={...object(object(word.noteNumbering)[type]),...object(object(current?.noteNumbering)[type])};
      const fields:Field[]=[
        {key:type+'Position',title:['位置','Position'],value:props.position??(foot?'pageBottom':'docEnd'),
          options:foot?opt(['pageBottom','页面底端','Bottom of page'],['beneathText','文字下方','Below text']):
            opt(['sectEnd','节的结尾','End of section'],['docEnd','文档结尾','End of document'])},
        {key:type+'Symbol',title:['符号','Symbol'],value:'',
          options:opt(['','自动编号','Automatic'],...['*','†','‡','§','※','★','①','②','③'].map((m):[string,string,string]=>[m,m,m])),
          link:d=>({[type+'Mark']:d[type+'Symbol'] ?? ''})},
        {key:type+'Mark',title:['自定义标记','Custom mark'],value:''},
        flag(type+'Brackets',['添加方括号','Enclose mark in brackets'],false),
        {key:type+'Format',disabled:d=>!!d[type+'Mark'],title:['编号格式','Number format'],value:props.format??defaultWordNoteFormat(type),
          options:opt(['decimal','1, 2, 3','1, 2, 3'],['lowerRoman','i, ii, iii','i, ii, iii'],['upperRoman','I, II, III','I, II, III'],
            ['lowerLetter','a, b, c','a, b, c'],['upperLetter','A, B, C','A, B, C'],['decimalZero','01, 02, 03','01, 02, 03'],
            ['decimalEnclosedCircle','①, ②, ③','①, ②, ③'],['decimalFullWidth','１, ２, ３','１, ２, ３'],['numberInDash','- 1 -, - 2 -','- 1 -, - 2 -'])},
        {...unit(type+'Start',['起始编号','Start at'],props.start??1,1,32767),step:1,disabled:d=>!!d[type+'Mark']},
        {key:type+'Restart',disabled:d=>!!d[type+'Mark'],title:['编号方式','Numbering'],value:props.restart??'continuous',
          options:[...opt(['continuous','连续','Continuous'],['eachSect','每节重新编号','Restart each section']),
            ...foot?opt(['eachPage','每页重新编号','Restart each page']):[]]},
        {key:type+'Scope',title:['应用于','Apply to'],value:'all',options:sections.length>1?opt(['all','整篇文档','Whole document'],['section','本节','This section']):opt(['all','整篇文档','Whole document'])},
      ];
      for (const kind of ['separator','continuation-separator','continuation-notice']) {
        const story=records(word.noteSpecialStories).find(s=>s.noteType===type&&s.kind===kind);
        fields.push({key:type+kind,title:kind==='separator'?['分隔线文字','Separator text']:
          kind==='continuation-notice'?['续页提示','Continuation notice']:['延续分隔线文字','Continuation separator text'],
          value:records(story?.blocks).map(b=>stringValue(b.text)).join('')});
      }
      return {name:title(foot),fields,submitName:['应用','Apply'] as const,requireChanges:true,
        submitDisabled:(d:Values)=>Boolean(d.footnoteMark||d.endnoteMark||d.footnoteBrackets==='true'||d.endnoteBrackets==='true'),
        insert:{name:['插入','Insert'] as const,disabled:!canInsert}};
    });
    const rules=(d:Values,dirty:Set<string>)=>{
      const commands: WordDocumentEditCommand[]=[];
      for (const type of types) {
        if (!d[type+'Mark'] && ['Position','Format','Start','Restart','Scope'].some(k=>dirty.has(type+k))) {
          for (const section of d[type+'Scope']==='all'?sections:[current]) {
            commands.push({kind:'word.setSectionLayout' as const,...optionalField('sectionId',typeof section?.id==='string'?section.id:undefined),noteNumbering:{noteType:type,
              position:stringValue(d[type+'Position']),start:Number(d[type+'Start']),format:stringValue(d[type+'Format']),restart:stringValue(d[type+'Restart'])}});
          }
        }
        for (const kind of ['separator','continuation-separator','continuation-notice'] as const) if (dirty.has(type+kind)) {
          commands.push({kind:'word.updateNoteSpecialStory' as const,noteType:type,storyKind:kind,text:stringValue(d[type+kind])});
        }
      }
      return commands;
    };
    const dialog=openWordSettings(tools,anchor,['脚注和尾注','Footnotes and endnotes'],pages,(d,dirty)=>{
      const commands=rules(d,dirty);
      return commands.length?changes(commands):undefined;
    },(node,d)=>{
      node.textContent=types.map(t=>{
        const mark=d[t+'Mark']||pageNumberText(Number(d[t+'Start']),d[t+'Format']);
        return tools.label(title(t==='footnote'))+' '+(d[t+'Brackets']==='true'?'['+mark+']':mark)+' · '+(d[t+'separator']||'────');
      }).join('     ');
    },undefined,undefined,(d,dirty,index)=>{
      const noteType=itemAt(types, index);
      return changes([...rules(d,dirty),{kind:'word.insertNote' as const,paragraphId,offset,noteType,...optionalField('customMark',d[noteType+'Mark']),
        brackets:d[noteType+'Brackets']==='true',text:''}]);
    });
    const foot=records(word.footnotes).filter(n=>n.paragraphId);
    const end=records(word.endnotes).filter(n=>n.paragraphId);
    const conversion=button(tools.label(['转换…','Convert…']),()=>{
      const chooser=openWordSettings(tools,conversion,['转换注释','Convert notes'],[{name:['转换','Convert'],fields:[
        {key:'direction',title:['转换类型','Convert'],value:foot.length?'footnote':'endnote',options:opt(
          ['footnote','将所有脚注转换成尾注','Convert all footnotes to endnotes'],
          ['endnote','将所有尾注转换成脚注','Convert all endnotes to footnotes'],
          ['swap','脚注和尾注相互转换','Swap footnotes and endnotes'])},
      ]}],d=>{
        const commands: WordDocumentEditCommand[]=[];
        // Capture the original IDs on both sides before moving any note. The
        // writer assigns fresh IDs if the destination already owns an ID.
        if (d.direction!=='endnote') for(const note of foot) commands.push({kind:'word.convertFootnoteToEndnote' as const,noteId:stringValue(note.id)});
        if (d.direction!=='footnote') for(const note of end) commands.push({kind:'word.convertEndnoteToFootnote' as const,noteId:stringValue(note.id)});
        return commands.length?changes(commands):undefined;
      },node=>{node.textContent=tools.label(['脚注','Footnotes'])+' '+foot.length+' · '+tools.label(['尾注','Endnotes'])+' '+end.length},
        undefined,()=>dialog.close());
      const selector=chooser.querySelector<HTMLSelectElement>('[name=direction]');
      if (!selector) return;
      for (const option of selector.options) option.disabled=option.value==='footnote'?!foot.length:
        option.value==='endnote'?!end.length:!foot.length||!end.length;
    });
    conversion.disabled=!foot.length&&!end.length;
    conversion.type='button';
    dialog.querySelector('.word-settings-footer')?.prepend(conversion);
    dialog.querySelector<HTMLInputElement>('[name=footnoteMark]')?.focus();
  },!disabled&&!!current);
  const separators=tools.action(['脚注和尾注分隔线','Footnote and endnote separators'],'separator-horizontal',anchor=>{
    const kinds=['separator','continuation-separator','continuation-notice'] as const;
    const captions:Caption[]=[['普通分隔线','Separator'],['延续分隔线','Continuation separator'],['续页提示','Continuation notice']];
    openWordSettings(tools,anchor,['脚注和尾注分隔线','Footnote and endnote separators'],types.map(type=>({
      name:title(type==='footnote'),requireChanges:true,fields:kinds.map((kind,index)=>{
        const story=records(word.noteSpecialStories).find(s=>s.noteType===type&&s.kind===kind);
        return {key:type+kind,title:itemAt(captions, index),value:records(story?.blocks).map(b=>stringValue(b.text)).join('')};
      }),
    })),(d,dirty)=>{
      const commands=types.flatMap(type=>kinds.filter(kind=>dirty.has(type+kind))
        .map(kind=>({kind:'word.updateNoteSpecialStory' as const,noteType:type,storyKind:kind,text:stringValue(d[type+kind])})));
      return commands.length?changes(commands):undefined;
    });
  },{disabled});
  return [settings,separators,...convert];
}

// Use the story order of references, never note IDs or the visual order of
// note fragments. A continued note and a repeated table header count once.
function wordNoteReferences(pages:HTMLElement[],type:'footnote'|'endnote',
  current:{paragraphId:string;offset:number},includeDuplicates=false){
  const seen=new Set<string>();
  const references:{key:string;before:boolean;offset:number;paragraphId:string;marker:HTMLElement;page:number}[]=[];
  let before=true;
  for(const page of pages) for(const p of page.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
    if(p.closest('[hidden],.word-page-story,.word-page-notes,.word-flow-notes,[data-word-repeated-header]'))continue;
    const here=current.paragraphId===p.dataset.paragraph;
    if(here && wordFragmentStart(p)<=current.offset)before=false;
    for(const marker of p.querySelectorAll<HTMLElement>('[data-word-note-ref]')) {
      const key=marker.dataset.wordNoteRef;
      if(!key || !p.dataset.paragraph || !marker.parentNode) continue;
      if(!includeDuplicates && seen.has(key))continue;
      seen.add(key);
      const parent=marker.parentNode;
      const offset=wordSourceOffset(p,{node:parent,offset:Array.from(parent.childNodes).indexOf(marker)});
      const prior=here ? offset<current.offset : before;
      if(key.startsWith(type+':'))references.push({key,before:prior,offset,paragraphId:p.dataset.paragraph,marker,page:pages.indexOf(page)+1});
    }
    if(here && wordFragmentStart(p)<=current.offset)before=false;
  }
  return references;
}

// A second invocation in a footnote returns to its originating reference.
// An ordinary paragraph opens the next note, or the last one at the end.
export function currentWordFootnote(pages:HTMLElement[],current:{paragraphId:string;offset:number},
  noteId?:string,origin?:{paragraphId:string;offset:number}){
  const refs=wordNoteReferences(pages,'footnote',current,true);
  if (noteId!==undefined) {
    const matches=refs.filter(r=>r.key==='footnote:'+noteId);
    return matches.find(r=>r.paragraphId===origin?.paragraphId&&r.offset===origin.offset) ?? matches[0];
  }
  const here=refs.filter(r=>r.paragraphId===current.paragraphId);
  return here.find(r=>r.offset===current.offset||r.offset+1===current.offset)
    ?? refs.find(r=>!r.before) ?? refs.at(-1);
}

export function adjacentWordNote(pages:HTMLElement[],type:'footnote'|'endnote',direction:-1|1,
  current:{paragraphId:string;offset:number},activeKey?:string) {
  const references=wordNoteReferences(pages,type,current);
  const at=references.findIndex(r=>activeKey?r.key===activeKey:type==='footnote'&&r.paragraphId===current.paragraphId&&r.offset===current.offset);
  const next=at>=0 ? references[at+direction] :
    direction<0 ? references.findLast(r=>r.before) : references.find(r=>!r.before);
  if(!next)return;
  if(type==='footnote')return {back:next.marker,page:next.page,id:next.key.slice(type.length+1),reference:next};
  for(const [index,page] of pages.entries()){
    const back=page.querySelector<HTMLElement>('[data-word-note-back="'+CSS.escape(next.key)+'"]');
    if(back)return {back,page:index+1,id:next.key.slice(type.length+1)};
  }
  return undefined;
}
