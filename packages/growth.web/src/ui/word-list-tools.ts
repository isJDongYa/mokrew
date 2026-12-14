import { button,element } from './dom.js';
import type { Fields,OfficeTools,OfficeOption,Caption } from './office-ribbon.js';
import { openWordSettings,opt,unit,type Values,type Page } from './word-settings.js';

const formats=opt(['decimal','1 2 3','1 2 3'],['chineseCounting','一 二 三','一 二 三'],['chineseLegalSimplified','壹 贰 叁','壹 贰 叁'],
  ['lowerLetter','a b c','a b c'],['upperLetter','A B C','A B C'],['lowerRoman','i ii iii','i ii iii'],['upperRoman','I II III','I II III'],
  ['bullet','项目符号','Bullet']);
const suffix=opt(['tab','制表符','Tab'],['space','空格','Space'],['nothing','无','Nothing']);
const scope=opt(['selected','所选段落','Selected paragraphs'],['following','插入点之后','This point forward'],['entire','整个列表','Entire list']);
function preset(name:string) {
  return Array.from({length:9},(_,i)=>{
    const multi=Array.from({length:i+1},(_,k)=>'%'+(k+1)).join('.');
    const pattern = name==='bullet'?['•','○','▪'][i%3]!:name==='square'?'▪':name==='chinese'?['%1、','（%2）','%3.','（%4）'][i]??'%'+(i+1)+'.'
      :name==='multi'?multi:'%'+(i+1)+'.';
    const format = name==='chinese'&&i<2?'chineseCounting':['bullet','square'].includes(name)?'bullet':name==='letter'?'lowerLetter':'decimal';
    const marker=name==='circle'?'○':name==='diamond'?'◆':name==='check'?'✓':name==='brackets'?'（%'+(i+1)+'）':name==='chineseNumber'?'%'+(i+1)+'、':pattern;
    const style=['circle','diamond','check'].includes(name)?'bullet':name==='chineseNumber'?'chineseCounting':name==='roman'?'upperRoman':format;
    return {format:style,pattern:marker,start:1,restart:i,suffix:'tab',indent:(i+1)*24,hanging:18,font:'',styleId:''};
  });
}
function preview(node:HTMLElement,levels:ReturnType<typeof preset>,count:number) {
  node.replaceChildren();
  const sample=levels.map(l=>{
    const n=l.start;
    if (l.format==='chineseCounting'||l.format==='chineseLegalSimplified') return (l.format==='chineseCounting'?'零一二三四五六七八九十':'零壹贰叁肆伍陆柒捌玖拾')[n]??String(n);
    if (l.format.endsWith('Letter')&&n>=1&&n<=26) return String.fromCharCode((l.format==='upperLetter'?64:96)+n);
    if (l.format.endsWith('Roman')) {
      const roman=['','I','II','III','IV','V','VI','VII','VIII','IX','X'][n]||String(n);
      return l.format==='upperRoman'?roman:roman.toLowerCase();
    }
    return String(n);
  });
  for (const level of levels.slice(0,count)) {
    const row=element('div','word-numbering-preview');
    const marker=element('span','',level.pattern.replace(/%([1-9])/gu,(_,n:string)=>sample[Number(n)-1]!));
    row.style.paddingInlineStart=Math.max(0,level.indent-level.hanging)*.55+'px';
    if (level.font) marker.style.fontFamily=level.font;
    if (level.suffix==='tab') marker.style.minInlineSize=Math.max(0,level.hanging)*.55+'px';
    row.style.columnGap=level.suffix==='nothing'?'0':level.suffix==='space'?'.25em':'.18em';
    row.append(marker,element('i'));
    node.append(row);
  }
}
export function wordListGallery(tools:OfficeTools,range:Fields,styles:OfficeOption[],enabled:boolean,kind:'multi'|'bullet'|'number'='multi') {
  const command=(levels:ReturnType<typeof preset>,scope:string)=>({kind:'word.editList',action:'set',...range,levels,scope,
    listType:levels[0]?.format==='bullet'?'bullet':'number'});
  function custom(anchor:HTMLElement,name:string) {
    const initial=preset(name);
    const pages:Page[]=initial.map((l,i)=>{
      const key=String(i+1);
      const earlier:OfficeOption[]=Array.from({length:i},(_,j)=>[String(j+1),['第 '+(j+1)+' 级','Level '+(j+1)]]);
      const references=(v:Values)=>{
        const choice=v['previous'+key];
        const ancestors=choice==='all'?earlier.map(([id])=>id):choice?[choice]:[];
        const pattern=v['pattern'+key]!;
        const current='%'+key;
        const rest=pattern.includes(current)?pattern.slice(pattern.indexOf(current)):current;
        return {['pattern'+key]:[...ancestors.map(id=>'%'+id),rest].join('.')};
      };
      return {name:[key+' 级','Level '+key],fields:[
        {key:'format'+key,title:['编号样式','Number style'],value:l.format,options:formats},
        ...(i?[{key:'previous'+key,title:['包含前级编号','Include previous levels'] as Caption,value:'all',
          options:[...opt(['all','所有前级','All previous levels'],['','无','None']),...earlier],
          disabled:(d:Values)=>d['format'+key]==='bullet',link:references}]:[]),
        {key:'pattern'+key,title:['编号格式','Number format'],value:l.pattern,required:true},
        {...unit('start'+key,['起始值','Start at'],1,0,2147483647),step:1},
        {key:'restart'+key,title:['重新开始于','Restart after'],value:i,options:[['0',['从不','Never']],
          ...earlier],disabled:()=>!i},
        {key:'style'+key,title:['链接样式','Link to style'],value:'',options:styles},
        {key:'font'+key,title:['编号字体','Number font'],value:''},
        unit('align'+key,['编号对齐位置（磅）','Aligned at (pt)'],l.indent-l.hanging,0,720),
        unit('indent'+key,['文本缩进（磅）','Text indent (pt)'],l.indent,0,720),
        {key:'suffix'+key,title:['编号之后','Follow with'],value:l.suffix,options:suffix},
      ]};
    });
    pages[0]!.fields.unshift({key:'scope',title:['应用范围','Apply to'],value:'selected',options:scope});
    const read=(v:Values)=>initial.map((l,i)=>{
      const k=String(i+1);
      return {...l,format:v['format'+k]!,pattern:v['pattern'+k]!,start:Number(v['start'+k]),restart:Number(v['restart'+k]),
        font:v['font'+k]!,styleId:v['style'+k]!,indent:Number(v['indent'+k]),hanging:Number(v['indent'+k])-Number(v['align'+k]),suffix:v['suffix'+k]!};
    });
    openWordSettings(tools,anchor,['自定义多级编号','Customize multilevel list'],pages,v=>{
      const definitions=read(v);
      const invalid=definitions.findIndex((level,i)=>level.hanging<0 ||
        [...level.pattern.matchAll(/%([1-9])/gu)].some(match=>Number(match[1])>i+1));
      if (invalid>=0) throw new Error(tools.label(['第 '+(invalid+1)+' 级请核对编号引用和对齐位置，对齐位置不能超过文本缩进。',
        'Check level '+(invalid+1)+' for later-level references or alignment beyond the text indent.']));
      return command(definitions,v.scope!);
    },
      (frame,v)=>{frame.classList.add('word-numbering-sample');preview(frame,read(v),9)});
  }
  const label:Caption=kind==='bullet'?['项目符号选项','Bullet options']:kind==='number'?['编号选项','Numbering options']:['多级编号','Multilevel list'];
  const trigger=tools.action(label,kind==='multi'?'list-ordered':'chevron-down',anchor=>{
    const menu=element('div','menu word-numbering-menu');
    const choices:[string,Caption][]=[['bullet',['项目符号','Bullets']],['square',['方形项目符号','Square bullets']],
      ['decimal',['编号','Numbers']],['letter',['字母编号','Letters']],['chinese',['中文多级编号','Chinese outline']],['multi',['多级编号','Decimal outline']]];
    if(kind==='bullet')choices.splice(2,choices.length-2,['circle',['空心圆','Hollow circle']],['diamond',['菱形','Diamond']],['check',['对勾','Check']]);
    if(kind==='number')choices.splice(0,choices.length,...choices.slice(2,4),['chineseNumber',['中文编号','Chinese numerals']],
      ['brackets',['括号编号','Parenthesized numbers']],['roman',['罗马数字','Roman numerals']]);
    for (const [key,title] of choices) {
      const levels=preset(key);
      const item=button(tools.label(title),()=>{
        tools.app.popups.close();
        tools.app.act(()=>tools.dispatch(command(levels,'selected')));
      });
      const example=element('span');
      preview(example,kind==='multi'?levels:[1,2,3].map(start=>({...levels[0]!,start})),3);
      item.append(example);
      menu.append(item);
    }
    menu.append(button(tools.label(['自定义列表','Custom list']),()=>custom(anchor,kind==='number'?'decimal':kind)),
      button(tools.label(['取消列表','Remove list']),()=>{tools.app.popups.close();tools.app.act(()=>tools.dispatch({kind:'word.editList',action:'set',...range,listType:'none'}))}));
    tools.app.popups.open(anchor.getBoundingClientRect(),menu);
  },{disabled:!enabled,compact:true});
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}
