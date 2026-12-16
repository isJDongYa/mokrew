import type {OfficeTools,OfficeOption} from './office-ribbon.js';
import {openWordSettings,flag} from './word-settings.js';
import {button,element} from './dom.js';
import {wordSplitButton} from './word-split-button.js';
import {wordPageAt,type WordPageMap} from '@mokrew/document/docx/pagination';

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
  return mask.replace(/yyyy|MM?|dd?|HH|mm|ss/gu,part=>String(parts[part==='yyyy'?part:part[0]!]!).padStart(part.length,'0'));
}

export function wordInsertField(tools:OfficeTools,at:{paragraphId:string;offset:number},disabled:boolean,layout:()=>unknown) {
  return tools.action(['域','Field'],'braces',anchor=>{
    const pagination=layout() as WordPageMap|undefined;
    const position=wordPageAt(pagination,at.paragraphId,at.offset);
    const clock=new Date();
    const byGroup:Record<string,string[]>={
      pages:['PAGE','NUMPAGES','SECTION','SECTIONPAGES'],
      dates:['DATE','TIME'],
      custom:['CUSTOM'],
    };
    const codeFor=(name:string)=>name==='TIME'?'TIME \\@ "HH:mm:ss"':name==='DATE'?'DATE \\@ "yyyy-MM-dd"':name==='CUSTOM'?'':name;
    const preview=(instruction:string)=>{
      switch(instruction.trim().toUpperCase()){
        case 'PAGE':return position?.label??'';
        case 'NUMPAGES':return String(pagination?.count??'');
        case 'SECTION':return String(position?.section??'');
        case 'SECTIONPAGES':return String(position?.sectionPages??'');
        case 'DATE':case 'DATE \\@ "YYYY-MM-DD"':return wordDate('yyyy-MM-dd',clock);
        case 'TIME':case 'TIME \\@ "HH:MM:SS"':return wordDate('HH:mm:ss',clock);
        default:return '';
      }
    };
    const selection=(name:string)=>{
      const instruction=codeFor(name);
      return {fieldName:name,instruction,result:preview(instruction)};
    };
    openWordSettings(tools,anchor,['域','Field'],[{name:['插入域','Insert field'],fields:[
      {key:'category',title:['类别','Category'],value:'dates',options:[
        ['pages',['编号','Numbering']],['dates',['日期和时间','Date and time']],['custom',['自定义','Custom']]],
        link:v=>selection(byGroup[v.category!]![0]!)},
      {key:'fieldName',title:['域名','Field name'],value:'DATE',choices:v=>literals(byGroup[v.category!]!),
        link:v=>selection(v.fieldName!)},
      {key:'instruction',title:['域指令','Field instruction'],value:codeFor('DATE'),required:true,
        link:v=>({result:preview(v.instruction!)})},
      {key:'result',title:['显示文字','Displayed text'],value:preview(codeFor('DATE'))},
      flag('complex',['使用复合域','Use complex field'],false),
    ],submitDisabled:v=>!v.instruction?.trim()}],v=>({...at,kind:'word.insertField',
      representation:v.complex==='true'?'complex':'simple',instruction:v.instruction!,result:v.result!}),
    (node,v)=>{node.textContent='{ '+v.instruction+' }  →  '+v.result});
  },{disabled});
}
export function wordSymbolAndDate(tools:OfficeTools,at:{paragraphId:string;offset:number},disabled:boolean) {
  const insert=(text:string)=>({kind:'word.editTextSelection',paragraphId:at.paragraphId,
    startOffset:at.offset,endOffset:at.offset,text,placeCaretAfter:true});
  const details=(anchor:HTMLElement)=>{
    const choice=(v:Record<string,string>)=>v.recent?recent[Number(v.recent)]!:{font:v.font!.trim(),text:v.text||v.common!};
    openWordSettings(tools,anchor,['特殊符号','Symbol'],[{name:['符号','Symbols'],fields:[
      {key:'recent',title:['最近使用','Recent'],value:'',options:[['',['自选','Custom']],...recent.map(({text,font},i):OfficeOption=>
        [String(i),[text+' · '+font,text+' · '+font]])]},
      {key:'font',title:['字体','Font'],value:'Arial',required:true,disabled:v=>!!v.recent},
      {key:'subset',title:['子集','Subset'],value:'common',options:[
        ['common',['常用','Common']],['greek',['希腊字母','Greek']],['math',['数学运算符','Mathematical operators']],
        ['arrows',['箭头','Arrows']],['units',['度量单位','Units']]],disabled:v=>!!v.recent||!!v.text},
      {key:'common',title:['常用符号','Common symbols'],value:'©',options:literals(common),
        choices:v=>literals(v.subset==='common'?common:ranges[v.subset!]??common),disabled:v=>!!v.recent||!!v.text},
      {key:'text',title:['自定字符','Custom character'],value:'',disabled:v=>!!v.recent},
    ]}],d=>{
      const {font,text}=choice(d);
      if (!font || [...text].length!==1 || /[\p{Cc}\p{Cs}]/u.test(text)) throw new Error(tools.label(['请选择一个字符','Select a single character']));
      const codePoint=(font.toLowerCase()==='wingdings 2'?checkMarks.get(text):undefined)??text.codePointAt(0)!;
      return {...at,kind:'word.insertSymbol',codePoint,fontFamily:font};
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
        cell.title=value+'  U+'+value.codePointAt(0)!.toString(16).toUpperCase().padStart(4,'0');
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
      const format=(v:Record<string,string>)=>{
        const n=Number(v.number);
        if(!Number.isInteger(n)||n<1||n>20)return '';
        return v.kind==='plain'?String(n):String.fromCodePoint((v.kind==='paren'?0x2474:0x2460)+n-1);
      };
      openWordSettings(tools,anchor,['编号','Numbering'],[{name:['编号','Numbering'],fields:[
        {key:'number',title:['编号','Number'],value:'1',type:'number',min:1,max:20,step:1,required:true},
        {key:'kind',title:['编号形式','Number format'],value:'circle',options:[
          ['circle',['① ② ③','① ② ③']],['paren',['⑴ ⑵ ⑶','⑴ ⑵ ⑶']],['plain',['1 2 3','1 2 3']]]},
      ],submitDisabled:v=>!format(v)}],v=>insert(format(v)),(node,v)=>{node.textContent=format(v)});
    },'list-ordered');
    numbering.append(tools.label(['编号','Numbering']));
    panel.append(more,numbering);
    tools.app.popups.open(anchor.getBoundingClientRect(),panel);
    panel.querySelector('button')?.focus({preventScroll:true});
  },{disabled});
  gallery.setAttribute('aria-haspopup','dialog');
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
      const mask=d.mask!;
      const result=wordDate(mask,now);
      if (d.update==='true') return {...at,kind:'word.insertField',representation:'simple',result,
        instruction:(mask.startsWith('H')?'TIME':'DATE')+' \\@ "'+mask+'"'};
      return insert(result);
    },(node,d)=>{node.textContent=wordDate(d.mask!,now)+' · '+(d.update==='true'?d.mask:tools.label(['固定文字','Plain text']))});
  },{disabled});
  return [wordSplitButton(symbols,gallery),dates];
}
