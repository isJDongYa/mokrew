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
import { wordResultSwitch } from '@mokrew/docx-shared/table-formula';
import { wordPageFieldText } from '@mokrew/docx-shared/pagination';
import { wordMenuBranch } from './word-native-menu.js';
import { itemAt, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeOption } from '@mokrew/document/ui/office-ribbon';
import type { Caption } from '@mokrew/workbench/ui/values';
import { openWordSettings, flag } from './word-settings.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { wordSplitButton } from './word-split-button.js';
import { wordPageAt, type WordPageMap } from '@mokrew/docx-shared/pagination';

const recent:{text:string;font:string}[]=[];
const quickSymbols=[...'≠￥①②③№√×↓→↑←‰¾½¼'];
const checkMarks=new Map([['☐',0xA3],['☑',0x52],['☒',0x51]]);
const standard=[...'＋－×÷㎏㎜㎝㎡ɑɡαβθ℃〖｛©®＠＆＊＃％‰＄￥§︱※◎≈…≤≥≦≧☐☑☒'];
const ranges:Record<string,string[]>={
  common:[],greek:[...'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρστυφχψω'],
  math:[...'±×÷≤≥≠∞≈∑∫√∏∅∈∇∂≡⊕⊥∩∪∠∧∨'],
  arrows:[...'←↑→↓↔↕↖↗↘↙⇐⇑⇒⇓⇔⇕'],
  units:[...'㎏㎎㎜㎝㎞㎟㎠㎡㎢㎥℃℉°‰'],
};
function remember(value:{text:string;font:string}){
  const position=quickSymbols.indexOf(value.text);
  if(position>=0)quickSymbols.splice(position,1);
  quickSymbols.unshift(value.text);
  quickSymbols.splice(32);
  const old=recent.findIndex(item=>item.text===value.text);
  if(old>=0)recent.splice(old,1);
  recent.unshift(value);
  recent.splice(32);
}
const common=['©','®','™','§','±','×','÷','≈','≤','≥','℃','°','μ','π','Ω','→','★','○','●','✓','※','①','②','③'];
const literals=(strings:string[]):OfficeOption[]=>strings.map(s=>[s,[s,s]]);
const masks=['yyyy-MM-dd','yyyy年M月d日','yyyy/MM/dd','yyyy-MM-dd HH:mm','HH:mm:ss','HH:mm'];
const englishMasks=['MM/dd/yyyy','M/d/yyyy','yyyy-MM-dd','MM/dd/yyyy HH:mm','HH:mm:ss','HH:mm'];
export function wordDate(mask:string,date=new Date()) {
  const parts:Record<string,number>={yyyy:date.getFullYear(),M:date.getMonth()+1,d:date.getDate(),
    H:date.getHours(),m:date.getMinutes(),s:date.getSeconds()};
  return mask.replace(/yyyy|MM?|dd?|HH|mm|ss/gu,part=>String(parts[part==='yyyy'?part:part.charAt(0)]).padStart(part.length,'0'));
}

function wordInsertField(tools:WordTools,at:{paragraphId:string;offset:number},disabled:boolean,layout:()=>WordPageMap | undefined) {
  return tools.action(['域','Field'],'braces',anchor=>{
    const pagination=layout();
    const position=wordPageAt(pagination,at.paragraphId,at.offset);
    const clock=new Date();
    const byGroup:Record<string,string[]>={
      pages:['PAGE','NUMPAGES','SECTION','SECTIONPAGES'],
      dates:['DATE','TIME'],
      custom:['CUSTOM'],
    };
    const group=(key?:string)=>byGroup[key ?? 'dates'] ?? [];
    const codeFor=(name:string)=>name==='TIME'?'TIME \\@ "HH:mm:ss"':name==='DATE'?'DATE \\@ "yyyy-MM-dd"':name==='CUSTOM'?'':name;
    const preview=(instruction:string)=>{
      const name=instruction.trim().split(/\s+/u,1)[0]?.toUpperCase();
      if(name&&byGroup.pages?.includes(name)){
        const value=name==='PAGE'?position?.label:name==='NUMPAGES'?pagination?.count:
          name==='SECTION'?position?.section:position?.sectionPages;
        return value===undefined?'':wordPageFieldText(instruction,String(value));
      }
      switch(instruction.trim().toUpperCase()){
        case 'DATE':case 'DATE \\@ "YYYY-MM-DD"':return wordDate('yyyy-MM-dd',clock);
        case 'TIME':case 'TIME \\@ "HH:MM:SS"':return wordDate('HH:mm:ss',clock);
        default:return '';
      }
    };
    const selection=(name:string)=>{
      const instruction=codeFor(name);
      return {fieldName:name,numberFormat:'',instruction,result:preview(instruction)};
    };
    openWordSettings(tools,anchor,['域','Field'],[{name:['插入域','Insert field'],fields:[
      {key:'category',title:['类别','Category'],value:'dates',options:[
        ['pages',['编号','Numbering']],['dates',['日期和时间','Date and time']],['custom',['自定义','Custom']]],
        link:v=>selection(group(v.category)[0] ?? 'DATE')},
      {key:'fieldName',title:['域名','Field name'],value:'DATE',choices:v=>literals(group(v.category)),
        link:v=>selection(v.fieldName ?? 'DATE')},
      {key:'numberFormat',title:['数字格式','Number format'],value:'',visible:v=>v.category==='pages',
        options:[['',['随文档','Document default']],['Arabic',['1, 2, 3','1, 2, 3']],['ROMAN',['I, II, III','I, II, III']],
          ['roman',['i, ii, iii','i, ii, iii']],['ALPHABETIC',['A, B, C','A, B, C']],['alphabetic',['a, b, c','a, b, c']]],
        link:v=>{
          const instruction=v.fieldName+(v.numberFormat?' \\* '+v.numberFormat:'');
          return {instruction,result:preview(instruction)};
        }},
      {key:'instruction',title:['域指令','Field instruction'],value:codeFor('DATE'),required:true,
        link:v=>({result:preview(v.instruction ?? '')})},
      {key:'result',title:['显示文字','Displayed text'],value:preview(codeFor('DATE'))},
      flag('complex',['使用复合域','Use complex field'],false),
    ],submitDisabled:v=>!v.instruction?.trim()}],v=>({...at,kind:'word.insertField' as const,
      representation:v.complex==='true'?'complex':'simple',instruction:v.instruction??'',result:v.result??''}),
    (node,v)=>{node.textContent='{ '+v.instruction+' }  →  '+v.result});
  },{disabled});
}
function localWordParts(word:Fields){
  const prompts=new Set(records(word.contentControls).map(control=>control.placeholderDocumentPart));
  return records(word.glossary).flatMap(entry=>{
    const name=stringValue(entry.name);
    if(!name||prompts.has(name)||!records(entry.blocks).length)return [];
    const supported=records(entry.blocks).every(block=>block.type==='paragraph'&&
      records(block.runs).every(run=>!run.image&&!run.fieldId&&!run.href&&!run.math&&!run.controlId));
    return [{name,supported,gallery:stringValue(entry.gallery),category:stringValue(entry.category)}];
  });
}

export function wordBuildingBlockTool(tools:WordTools,word:Fields,afterParagraphId?:string){
  const parts=localWordParts(word).filter(p=>p.supported);
  const empty=!parts.length;
  const blank:Caption=['无可用文档部件，插入空白块 · Quick Parts / General',
    'No local parts available. Insert a blank block · Quick Parts / General'];
  const options:OfficeOption[]=empty?[['blank',blank]]:parts.map(({name,gallery,category})=>{
    const text=[gallery,category,name].filter(Boolean).join(' / ');
    return [name,[text,text]];
  });
  const title=tools.label(['构建基块','Building block']);
  const fields:OfficeField[]=[{id:'name',label:['文档部件','Document part'],options}];
  if(empty)fields.push({id:'title',label:['标题','Title'],value:title});
  const control=tools.form(['构建基块控件','Building block control'],'blocks',fields,afterParagraphId?values=>({
    kind:'word.insertContentControl',afterParagraphId,controlType:'building-block',value:'',
    ...(empty?{title:values.title?.trim()||title,emptyPrompt:tools.label(['请填写构建基块内容','Enter building block text'])}
      :{title:values.name??'',glossaryName:values.name??''}),
  }):undefined);
  if(!afterParagraphId&&empty){
    const why=tools.label(['此文档没有构建基块库。原有控件内容将保留。可在正文中插入空白块。',
      'No local building blocks available. Existing content is preserved. Insert a blank block in the body.']);
    control.title=control.dataset.hint=why;
    control.setAttribute('aria-description',why);
  }
  return control;
}

export function wordInsertTools(tools:WordTools,at:{paragraphId:string;offset:number},disabled:boolean,
  layout:()=>WordPageMap | undefined,word:Fields,body:boolean) {
  const insert=(text:string)=>({kind:'word.editTextSelection' as const,paragraphId:at.paragraphId,
    startOffset:at.offset,endOffset:at.offset,text,placeCaretAfter:true});
  const numberDialog=(anchor:HTMLElement)=>{
    const formats:[string,string,string][]=[
      ['plain','Arabic','1, 2, 3'],['upperLetter','ALPHABETIC','A, B, C'],['lowerLetter','alphabetic','a, b, c'],
      ['upperRoman','ROMAN','I, II, III'],['lowerRoman','roman','i, ii, iii'],
      ['stem','ZODIAC1','甲, 乙, 丙'],['branch','ZODIAC2','子, 丑, 寅'],
      ['legal','CHINESENUM2','壹, 贰, 叁'],['count','CHINESENUM3','一, 二, 三'],
      ['currency','CHINESENUM4','壹元整, 贰元整, 叁元整'],['dot','GB1','⒈ ⒉ ⒊'],
      ['paren','GB2','⑴ ⑵ ⑶'],['circle','GB3','① ② ③'],['ideograph','GB4','㈠ ㈡ ㈢'],
      ['default','',tools.label(['使用默认编号','Default numbering'])],
    ];
    const field=(v:Record<string,string>)=>{
      const number=Number(v.number),name=formats.find(f=>f[0]===v.kind)?.[1];
      if(!Number.isSafeInteger(number)||!v.number||number<1||name===undefined)return;
      const result=name?wordResultSwitch(String(number),name):String(number);
      if(!result)return;
      const instruction='= '+number+(name?' \\* '+name:'')+' \\* MERGEFORMAT';
      return {...at,kind:'word.insertField' as const,representation:'complex' as const,instruction,result};
    };
    openWordSettings(tools,anchor,['插入编号','Insert number'],[{name:['编号','Numbering'],fields:[
      {key:'number',title:['数字','Number'],value:'',type:'number',min:1,step:1,required:true},
      {key:'kind',title:['编号形式','Number format'],value:'plain',options:formats.map(([id,,label])=>[id,[label,label]])},
    ],submitDisabled:v=>!field(v)}],field,(node,v)=>{
      node.textContent=field(v)?.result??(v.number?tools.label(['该格式不支持此数字。','This number is outside the format range.']):'');
    });
  };
  const details=(anchor:HTMLElement)=>{
    const choice=(v:Record<string,string>)=>(v.recent ? recent[Number(v.recent)] : undefined) ?? {font:v.font?.trim() ?? '',text:v.text || v.common || ''};
    openWordSettings(tools,anchor,['特殊符号','Symbol'],[{name:['符号','Symbols'],fields:[
      {key:'recent',title:['最近使用','Recent'],value:'',options:[['',['自选','Custom']],...recent.map(({text,font},i):OfficeOption=>
        [String(i),[text+' · '+font,text+' · '+font]])]},
      {key:'font',title:['字体','Font'],value:'Arial',required:true,disabled:v=>!!v.recent},
      {key:'subset',title:['子集','Subset'],value:'common',options:[
        ['common',['常用','Common']],['greek',['希腊字母','Greek']],['math',['数学运算符','Mathematical operators']],
        ['arrows',['箭头','Arrows']],['units',['度量单位','Units']]],disabled:v=>!!v.recent||!!v.text},
      {key:'common',title:['常用符号','Common symbols'],value:'©',options:literals(common),
        choices:v=>literals(v.subset==='common'?common:ranges[v.subset ?? 'common']??common),disabled:v=>!!v.recent||!!v.text},
      {key:'text',title:['自定字符','Custom character'],value:'',disabled:v=>!!v.recent},
    ]}],d=>{
      const {font,text}=choice(d);
      if (!font || [...text].length!==1 || /[\p{Cc}\p{Cs}]/u.test(text)) throw new Error(tools.label(['请选择一个字符','Select a single character']));
      const codePoint=(font.toLowerCase()==='wingdings 2'?checkMarks.get(text):undefined)??text.codePointAt(0);
      if (codePoint===undefined) return;
      return {...at,kind:'word.insertSymbol' as const,codePoint,fontFamily:font};
    },(node,d)=>{
      const {font,text}=choice(d);
      node.style.fontFamily=JSON.stringify(font);
      node.style.fontSize='24pt';
      node.textContent=text+'    U+'+(text.codePointAt(0)??0).toString(16).toUpperCase().padStart(4,'0');
    },undefined,d=>{
      if(!d.recent)remember(choice(d));
    });
  };
  const symbols=tools.action(['特殊符号','Symbol'],'omega',details,{disabled});
  const gallery=tools.action(['符号','Symbols'],'chevron-down',anchor=>{
    const panel=element('div','menu word-symbol-panel');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',tools.label(['符号','Symbols']));
    function section(name:string,key:string,values:string[]){
      const group=element('div','word-symbol-cells');
      group.setAttribute('role','group');group.setAttribute('aria-label',name);
      group.dataset.wordSymbolSection=key;
      for(const value of values){
        const cell=button(value,()=>{
          tools.app.popups.close();
          tools.app.act(async()=>{
            const pair=value==='〖'?'〗':value==='｛'?'｝':'';
            const slot=checkMarks.get(value);
            await tools.dispatch(slot===undefined?{...insert(value+pair),placeCaretAfter:value.length}:
              {kind:'word.insertSymbol',...at,fontFamily:'Wingdings 2',codePoint:slot});
            // Replaying a recent item keeps the positions stable for repeated picks.
            if(key!=='recent')remember({text:value,font:slot===undefined?'Arial':'Wingdings 2'});
          });
        });
        cell.textContent=value;
        cell.dataset.wordSymbol=value;
        cell.title=value+'  U+'+value.codePointAt(0)?.toString(16).toUpperCase().padStart(4,'0');
        group.append(cell);
      }
      panel.append(element('div','word-symbol-caption',name),group);
    }
    section(tools.label(['近期使用的符号','Recently used symbols']),'recent',quickSymbols);
    section(tools.label(['自定义符号','Custom symbols']),'common',standard);
    const more=button(tools.label(['其他符号…','More symbols…']),()=>{
      tools.app.popups.close();details(anchor);
    },'omega');
    more.append(tools.label(['其他符号…','More symbols…']));
    const numbering=button(tools.label(['编号','Numbering']),()=>{
      tools.app.popups.close();
      numberDialog(anchor);
    },'list-ordered');
    numbering.append(tools.label(['编号','Numbering']));
    panel.append(more,numbering);
    tools.app.popups.open(anchor.getBoundingClientRect(),panel);
    panel.querySelector('button')?.focus({preventScroll:true});
  },{disabled});
  gallery.setAttribute('aria-haspopup','dialog');
  wordMenuBranch(gallery,(section,activate)=>[
    {section,group:tools.label(['符号与域','Symbols and fields']),label:tools.label(['符号','Symbols']),run:()=>activate(gallery)},
    {section,label:tools.label(['编号','Numbering']),run:()=>numberDialog(gallery)},
  ]);
  const dates=tools.action(['日期和时间','Date and time'],'calendar',anchor=>{
    const now=new Date();
    const formats=(values:string[])=>values.map((m):OfficeOption=>[m,[wordDate(m,now),wordDate(m,now)]]);
    openWordSettings(tools,anchor,['日期和时间','Date and time'],[{name:['日期和时间','Date and time'],fields:[
      {key:'locale',title:['语言','Language'],value:'zh-CN',options:[
        ['zh-CN',['中文（中国）','Chinese (China)']],['en-US',['英语（美国）','English (United States)']]]},
      {key:'mask',title:['显示格式','Format'],value:masks[0],options:formats(masks),
        choices:v=>formats(v.locale==='en-US'?englishMasks:masks)},
      flag('update',['自动更新','Update automatically'],false),
    ]}],d=>{
      const mask=d.mask ?? itemAt(masks,0);
      const result=wordDate(mask,now);
      if (d.update==='true') return {...at,kind:'word.insertField' as const,representation:'simple',result,
        instruction:(mask.startsWith('H')?'TIME':'DATE')+' \\@ "'+mask+'"'};
      return insert(result);
    },(node,d)=>{node.textContent=wordDate(d.mask ?? itemAt(masks,0),now)+' · '+(d.update==='true'?d.mask:tools.label(['固定文字','Plain text']))});
  },{disabled});
  const fields=wordInsertField(tools,at,disabled,layout);
  const parts=tools.menu(['文档部件','Quick Parts'],'blocks',()=>{
    const control=(title:Caption,controlType:'text'|'building-block'|'date'|'checkbox',options:Pick<WordCommand<'word.insertContentControl'>,'emptyPrompt'|'glossaryName'|'checked'>)=>tools.item(title,disabled||!body?undefined:{
      kind:'word.insertContentControl',afterParagraphId:at.paragraphId,title:tools.label(title),value:'',controlType,...options,
    });
    const prompt=(title:Caption,placeholder:Caption)=>control(title,'building-block',{emptyPrompt:tools.label(placeholder)});
    const custom=localWordParts(word).map(({name,supported})=>({
      ...control([name,name],'building-block',{glossaryName:name}),disabled:disabled||!body||!supported,
    }));
    return [
      {label:tools.label(['日期','Date']),disabled,run:()=>dates.click()},
      {label:tools.label(['窗体','Forms']),disabled:disabled||!body,hoverOpen:true,run:()=>{},children:[
        control(['文本','Text'],'text',{emptyPrompt:tools.label(['请在此处输入文字','Enter text here'])}),
        control(['复核日期','Review date'],'date',{emptyPrompt:tools.label(['请选择日期','Choose a date'])}),
        control(['复选框','Checkbox'],'checkbox',{checked:false}),
      ]},
      {label:tools.label(['自动图文集','AutoText']),disabled:disabled||!body,hoverOpen:true,run:()=>{},children:[
        prompt(['摘要','Abstract'],['请填写摘要','Enter an abstract']),
        prompt(['联系信息','Contact details'],['请填写联系人及联系方式','Enter a name and contact details']),
        prompt(['复核意见','Review notes'],['请填写复核意见','Enter review notes']),
        ...custom,
      ]},
      {label:tools.label(['域…','Field…']),disabled,run:()=>fields.click()},
    ];
  },false,'position');
  return [wordSplitButton(symbols,gallery),dates,parts,fields];
}
