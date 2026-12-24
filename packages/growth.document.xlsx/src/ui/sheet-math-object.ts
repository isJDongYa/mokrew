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
import type { SelectedDrawing, SheetTools } from './sheet-workbench.js';
import { errorText } from '@mokrew/contracts/schema';
import {splitTool} from './sheet-style-actions.js';
import {sheetAddress,sheetColumn} from '@mokrew/document/sheet-layout';
import { element, input, field, button } from '@mokrew/workbench/ui/elements';
import { object, stringValue } from '@mokrew/contracts/field-values';

import {localPanel} from './sheet-local-panels.js';

type Box={width:number;height:number;paint:(x:number,y:number)=>void};
const mathTag='Mokrew Math: ';
const symbols:Record<string,string>={alpha:'α',beta:'β',theta:'θ',pi:'π',sigma:'σ',Delta:'Δ',infty:'∞',int:'∫',sum:'∑',times:'×',div:'÷',pm:'±',le:'≤',ge:'≥',cdot:'·'};
function typeset(canvas:HTMLCanvasElement,expression:string) {
  const context=canvas.getContext('2d');
  if (!context) throw new Error('Equation rendering requires a 2D canvas');
  const c=context;
  const tokens=expression.match(/\\[a-zA-Z]+|./gu)??[];
  const invalid=new Error('请检查括号、分式、根号和上下标。');
  function unit(size:number,depth:number):Box{
    const token=tokens.shift();
    if(depth>16||!token||token==='}')throw invalid;
    if(token==='{')return group(size,depth+1);
    if(token==='\\frac'){
      const a=unit(size*.87,depth+1),b=unit(size*.87,depth+1);
      const width=Math.max(a.width,b.width)+8;
      return {width,height:a.height+b.height+6,paint(x,y){
        a.paint(x+(width-a.width)/2,y);b.paint(x+(width-b.width)/2,y+a.height+6);
        c.fillRect(x+1,y+a.height+2,width-2,1.4);
      }};
    }
    if(token==='\\sqrt'){
      const term=unit(size,depth+1);
      return {width:term.width+size*.75+4,height:term.height+5,paint(x,y){
        c.beginPath();c.moveTo(x,y+term.height*.55);c.lineTo(x+size*.17,y+term.height*.46);
        c.lineTo(x+size*.35,y+term.height+3);c.lineTo(x+size*.64,y+1);c.lineTo(x+size*.75+term.width+3,y+1);
        c.stroke();term.paint(x+size*.75,y+4);
      }};
    }
    if(token==='^'||token==='_'){
      const term=unit(size*.66,depth+1);
      return {width:term.width,height:term.height+size*.65,paint:(x,y)=>term.paint(x,y+(token==='_'?size*.65:0))};
    }
    const text=token.startsWith('\\')?symbols[token.slice(1)]:token;
    if(!text)throw invalid;
    const font=(/^[a-zA-Z]$/u.test(text)?'italic ':'')+size+'px "Cambria Math","Times New Roman",serif';
    c.font=font;
    return {width:c.measureText(text).width+1,height:size*1.25,paint(x,y){c.font=font;c.fillText(text,x,y+size*.95)}};
  }
  function group(size:number,depth:number):Box{
    const list:Box[]=[];
    while(tokens.length&&tokens[0]!=='}')list.push(unit(size,depth));
    if(!list.length||depth&&tokens.shift()!=='}'||!depth&&tokens.length)throw invalid;
    const height=Math.max(...list.map(n=>n.height));
    return {height,width:list.reduce((w,n)=>w+n.width,0),paint(x,y){
      for(const child of list){child.paint(x,y+(height-child.height)/2);x+=child.width}
    }};
  }
  const box=group(24,0);
  const width=Math.ceil(box.width+16),height=Math.ceil(box.height+12);
  if(width>1800||height>700)throw invalid;
  canvas.width=2*width;canvas.height=2*height;canvas.style.width=width+'px';
  c.scale(2,2);c.strokeStyle=c.fillStyle='#192b38';c.lineWidth=1.5;box.paint(8,6);
  return {width,height};
}

export function mathTool(tools:SheetTools,sheetId:string|undefined,initial:string,drawing:SelectedDrawing|undefined,disabled:boolean){
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const math=stringValue(drawing?.alt).startsWith(mathTag)?drawing:undefined;
  const open=(a:HTMLElement,initialExpression?:string)=>{
    const expression=input(t('数学表达式','Expression'),math?stringValue(math.alt).slice(mathTag.length):initialExpression??'x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}');
    expression.maxLength=230;
    const anchor=object(math?.anchor),from=object(anchor.from);
    const cell=input(t('放置位置','Place at'),math?sheetColumn(Number(from.column))+from.row:initial);
    const canvas=element('canvas');
    const p=localPanel(tools,a,t('数学公式','Equation'),t('确定','OK'),async()=>{
      const source=expression.value.trim(),pos=sheetAddress(cell.value.trim().toUpperCase());
      if(!pos||!sheetId)throw new Error(t('请填写有效位置','Choose a valid cell'));
      const size=typeset(canvas,source),alt=mathTag+source;
      const image={mimeType:'image/png' as const,dataBase64:canvas.toDataURL().replace(/^data:image\/png;base64,/, '')};
      const place={kind:'oneCell' as const,from:{...pos,rowOffset:0,columnOffset:0},...size};
      if(!math)await tools.dispatch({kind:'sheet.addImage',sheetId,name:t('数学公式','Equation'),alt,...image,anchor:place});
      else{
        const id={sheetId,drawingId:math.id};
        await tools.dispatch({kind:'document.batch',commands:[
          {kind:'sheet.replaceDrawingImage',...id,...image},{kind:'sheet.setDrawingAlternativeText',...id,alt},
          {kind:'sheet.setDrawingAnchor',...id,anchor:place}]});
      }
      p.close();
    });
    const render=()=>{
      try{typeset(canvas,expression.value);canvas.hidden=false;p.status.textContent='';p.action.disabled=false}
      catch(e){canvas.hidden=true;p.status.textContent=errorText(e);p.action.disabled=true}
    };
    expression.oninput=render;
    const shortcuts=element('div','sheet-settings-actions');
    for(const [label,fragment] of [['a/b','\\frac{a}{b}'],['√','\\sqrt{x}'],['x²','x^2'],['π','\\pi'],['∑','\\sum']] as const){
      shortcuts.append(button(label,()=>{expression.setRangeText(fragment,expression.selectionStart??0,expression.selectionEnd??0,'end');render();expression.focus()}));
    }
    canvas.className='sheet-math-preview';
    p.body.append(field(expression.placeholder,expression),shortcuts,canvas,field(cell.placeholder,cell));
    render();tools.app.popups.open(a.getBoundingClientRect(),p.panel);expression.focus();expression.select();
  };
  const main=tools.action(math?['编辑数学公式','Edit equation']:['数学公式','Equation'],'sigma',a=>open(a),{disabled});
  if(math)return main;
  const templates=tools.action(['公式模板','Equation templates'],'chevron-down',a=>{
    const gallery=element('div','menu sheet-math-templates');
    gallery.setAttribute('role','dialog');gallery.ariaLabel=t('公式模板','Equation templates');
    for(const [name,expression] of [
      [t('圆的面积','Area of a circle'),'A=\\pi r^2'],
      [t('二项式定理','Binomial theorem'),'(x+a)^n=\\sum_{k=0}^{n} \\frac{n!}{k!(n-k)!}x^k a^{n-k}'],
      [t('勾股定理','Pythagorean theorem'),'a^2+b^2=c^2'],
      [t('二次公式','Quadratic formula'),'x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}'],
    ] as const){
      const item=button(name,()=>open(a,expression),undefined,'flat-button');
      const sample=element('canvas');
      typeset(sample,expression);
      item.replaceChildren(element('span','',name),sample);
      gallery.append(item);
    }
    tools.app.popups.open(a.getBoundingClientRect(),gallery);
  },{disabled,compact:true});
  templates.setAttribute('aria-haspopup','dialog');
  return splitTool(main,templates);
}
