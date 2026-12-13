import type {OfficeTools,OfficeOption} from './office-ribbon.js';
import {openWordSettings,flag} from './word-settings.js';

const recent:{text:string;font:string}[]=[];
const common=['©','®','™','§','±','×','÷','≈','≤','≥','℃','°','μ','π','Ω','→','★','○','●','✓','※','①','②','③'];
const literals=(strings:string[]):OfficeOption[]=>strings.map(s=>[s,[s,s]]);
const masks=['yyyy-MM-dd','yyyy年M月d日','yyyy/MM/dd','yyyy-MM-dd HH:mm','HH:mm:ss','HH:mm'];
export function wordDate(mask:string,date=new Date()) {
  const parts:Record<string,number>={yyyy:date.getFullYear(),M:date.getMonth()+1,d:date.getDate(),
    H:date.getHours(),m:date.getMinutes(),s:date.getSeconds()};
  return mask.replace(/yyyy|MM?|dd?|HH|mm|ss/gu,part=>String(parts[part==='yyyy'?part:part[0]!]!).padStart(part.length,'0'));
}
export function wordSymbolAndDate(tools:OfficeTools,at:{paragraphId:string;offset:number},disabled:boolean) {
  const symbols=tools.action(['特殊符号','Symbol'],'omega',anchor=>{
    const choice=(v:Record<string,string>)=>v.recent?recent[Number(v.recent)]!:{font:v.font!.trim(),text:v.text||v.common!};
    openWordSettings(tools,anchor,['特殊符号','Symbol'],[{name:['符号','Symbols'],fields:[
      {key:'recent',title:['最近使用','Recent'],value:'',options:[['',['自选','Custom']],...recent.map(({text,font},i):OfficeOption=>
        [String(i),[text+' · '+font,text+' · '+font]])]},
      {key:'font',title:['字体','Font'],value:'Arial',required:true,disabled:v=>!!v.recent},
      {key:'common',title:['常用符号','Common symbols'],value:'©',options:literals(common),disabled:v=>!!v.recent||!!v.text},
      {key:'text',title:['自定字符','Custom character'],value:'',disabled:v=>!!v.recent},
    ]}],d=>{
      const {font,text}=choice(d);
      if (!font || [...text].length!==1 || /[\p{Cc}\p{Cs}]/u.test(text)) throw new Error(tools.label(['请选择一个字符','Select a single character']));
      const codePoint=text.codePointAt(0)!;
      return codePoint<=65535?{...at,kind:'word.insertSymbol',codePoint,fontFamily:font}:
        {kind:'word.editTextSelection',paragraphId:at.paragraphId,startOffset:at.offset,endOffset:at.offset,text,runs:[{text,fontFamily:font}]};
    },(node,d)=>{
      const {font,text}=choice(d);
      node.style.fontFamily=JSON.stringify(font);
      node.style.fontSize='24pt';
      node.textContent=text+'    U+'+(text.codePointAt(0)??0).toString(16).toUpperCase().padStart(4,'0');
    },undefined,d=>{
      const value=choice(d);
      const old=recent.findIndex(item=>item.font===value.font&&item.text===value.text);
      if (old>=0) recent.splice(old,1);
      recent.unshift(value);
      recent.splice(16);
    });
  },{disabled});
  const dates=tools.action(['日期和时间','Date and time'],'calendar',anchor=>{
    const now=new Date();
    openWordSettings(tools,anchor,['日期和时间','Date and time'],[{name:['日期和时间','Date and time'],fields:[
      {key:'mask',title:['显示格式','Format'],value:masks[0],options:masks.map((m):OfficeOption=>[m,[wordDate(m,now),wordDate(m,now)]])},
      flag('update',['自动更新','Update automatically'],false),
    ]}],d=>{
      const mask=d.mask!;
      const result=wordDate(mask);
      if (d.update==='true') return {...at,kind:'word.insertField',representation:'simple',result,
        instruction:(mask.startsWith('H')?'TIME':'DATE')+' \\@ "'+mask+'"'};
      return {kind:'word.editTextSelection',paragraphId:at.paragraphId,startOffset:at.offset,endOffset:at.offset,text:result};
    },(node,d)=>{node.textContent=wordDate(d.mask!,now)+' · '+(d.update==='true'?d.mask:tools.label(['固定文字','Plain text']))});
  },{disabled});
  return [symbols,dates];
}
