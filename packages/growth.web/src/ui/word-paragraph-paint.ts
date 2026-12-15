import { element } from './dom.js';
import { object, solidColor, stringValue, type Caption, type Fields, type OfficeTools } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';
import { wordColorPicker, wordShadingColor } from './word-color-picker.js';
import { wordSplitButton } from './word-split-button.js';

const positions = [
  ['bottom',['下边框','Bottom border']],['top',['上边框','Top border']],
  ['left',['左边框','Left border']],['right',['右边框','Right border']],
  ['none',['无边框','No borders']],['all',['所有边框','All borders']],
  ['box',['外侧边框','Outside borders']],['between',['段间边框','Between paragraphs']],
] as const;
type Choice = { side:string; stroke:Fields; shading:Fields|null };
const choices=new WeakMap<OfficeTools,Choice>();
export function wordParagraphPaint(view:OfficeView,word:Fields,paragraphs:Fields[],allowed:boolean,
  command:(properties:Fields)=>Fields|undefined,details:HTMLButtonElement) {
  const tools=view.tools;
  const choice:Choice=choices.get(tools)??{side:'bottom',stroke:{style:'single',size:.5,space:2,color:'#000000'},
    shading:{pattern:'clear',fill:'#FFFF00'}};
  choices.set(tools,choice);
  const ids=paragraphs.map(p=>stringValue(p.id));
  const enable=allowed && !!ids.length;
  function dispatch(properties:Fields) {
    const action=enable && command(properties);
    if (action) tools.app.act(()=>tools.dispatch(action));
  }
  const apply=tools.action(['应用段落底纹','Apply paragraph shading'],'paint-bucket',()=>{
    dispatch({shading:choice.shading});
  },{compact:true,disabled:!enable});
  apply.classList.add('office-color');
  apply.style.setProperty('--office-swatch',solidColor(choice.shading?.fill)||'transparent');
  const shadeOptions=wordColorPicker(tools,word,object(object(paragraphs[0]?.paragraphFormat).shading).fill,
    enable ? value=>{
      choice.shading=wordShadingColor(value);
      dispatch({shading:choice.shading});
    } : undefined,color=>view.previewWordParagraphSurface?.(ids,color?{shading:{pattern:'clear',fill:color}}:undefined),
    view.holdWordColorTarget,true,'paragraph');

  const outside=['top','bottom','left','right'];
  const edges=(side:string)=>side==='all'?[...outside,'between']:side==='box'?outside:
    side==='none'?[...outside,'between','bar']:[side];
  function active(side:string) {
    return paragraphs.length>0 && paragraphs.every(p=>{
      const borders=object(object(p.paragraphFormat).borders);
      return edges(side).every(key=>{
        const style=stringValue(object(borders[key]).style);
        return (style==='' || style==='none' || style==='nil')===(side==='none');
      });
    });
  }
  function border(side:string) {
    const stroke=side==='none' || active(side) ? {style:'nil'} : choice.stroke;
    return {borders:Object.fromEntries(edges(side).map(key=>[key,stroke]))};
  }
  const run=(side:string)=>{
    choice.side=side;
    dispatch(border(side));
  };
  const quick=tools.action(['应用段落边框','Apply paragraph borders'],'square',()=>run(choice.side),
    {disabled:!enable,compact:true,pressed:active(choice.side)});
  const current=positions.find(([id])=>id===choice.side)?.[1];
  if(current) quick.setAttribute('aria-description',tools.label(current));
  const item=(side:string,title:Caption)=>({
    label:tools.label(title),checked:active(side),
    preview:(on:boolean)=>view.previewWordParagraphSurface?.(ids,on?border(side):undefined),
    sample:()=>{
      const box=element('span');
      box.setAttribute('aria-hidden','true');
      box.style.cssText='inline-size:15px;block-size:13px;border:1px dotted var(--line);margin-inline-start:auto';
      for(const edge of edges(side)) {
        if(side==='none') break;
        if(edge==='between') box.style.background='linear-gradient(currentColor,currentColor) center / 100% 1px no-repeat';
        else box.style.setProperty('border-'+edge,'1px solid currentColor');
      }
      return box;
    },
    run:()=>run(side),
  });
  const menu=tools.menu(['段落边框选项','Paragraph border options'],'square',enable?[
    ...positions.map(([id,title])=>item(id,title)),
    {label:tools.label(['其他边框设置…','More border settings…']),separated:true,run:()=>details.click()},
  ]:[],true);
  return {
    shading:wordSplitButton(apply,shadeOptions),borders:wordSplitButton(quick,menu),
    rememberShading:(value:Fields)=>{choice.shading=value.shading===null?null:object(value.shading);return value},
    rememberBorder:(side:string,value:Fields)=>{
      choice.side=side;
      const stroke=object(Object.values(object(value.borders))[0]);
      if (stroke.style && stroke.style!=='nil') choice.stroke=stroke;
      return value;
    },
  };
}
