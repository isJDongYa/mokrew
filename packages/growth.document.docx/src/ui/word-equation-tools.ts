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
import type { WordCommand, WordMathExpressionEdit } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { unicodeFromLatex, latexFromUnicode } from './equation-latex.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { WordEquationAddress } from './word-equation-mode.js';
import { pythagorean, unitCircle } from './word-equation-library.js';
import { openWordSettings } from './word-settings.js';

export function equationHandles(span:HTMLElement,local:(name:Caption)=>string,select:()=>void,options:(anchor:HTMLElement)=>void,
  move:(x:number,y:number)=>void) {
  for (const [name,glyph,action] of [
    [local(['选择整式','Select equation']),'grip-vertical',select],
    [local(['公式选项','Equation options']),'chevron-down',options],
  ] as const) {
    const handle=button(name,event=>{event.stopPropagation();action(handle)},glyph,'word-equation-handle');
    handle.title=name;
    handle.dataset.wordInlineLength='0';
    handle.contentEditable='false';
    handle.onpointerdown=event=>{
      event.preventDefault();event.stopPropagation();
      if(glyph!=='grip-vertical'||event.button!==0)return;
      select();
      const {clientX:x,clientY:y,pointerId}=event;
      const abort=new AbortController(),capture={capture:true,signal:abort.signal};
      let ghost:HTMLElement|undefined;
      const cancel=()=>{
        abort.abort();
        ghost?.remove();
        span.removeAttribute('data-word-equation-moving');
        if(handle.hasPointerCapture(pointerId))handle.releasePointerCapture(pointerId);
      };
      handle.setPointerCapture(pointerId);
      window.addEventListener('pointermove',pointer=>{
        if(pointer.pointerId!==pointerId||Math.hypot(x-pointer.clientX,y-pointer.clientY)<4&&!ghost)return;
        pointer.preventDefault();pointer.stopPropagation();
        if(!ghost){
          ghost=element('div','word-equation-drag');
          ghost.setAttribute('aria-hidden','true');
          ghost.style.cssText='position:fixed;z-index:99999;pointer-events:none;padding:6px;border:1px solid var(--focus);background:var(--raised);color:var(--text);opacity:.86';
          const math=span.querySelector('math')?.cloneNode(true);
          if(math instanceof Element){
            for(const token of [math,...math.querySelectorAll('*')])for(const key of token.getAttributeNames())
              if(key.startsWith('data-word-')||key==='tabindex')token.removeAttribute(key);
            ghost.append(math);
          }
          document.body.append(ghost);
          span.dataset.wordEquationMoving='';
        }
        ghost.style.left=pointer.clientX+10+'px';ghost.style.top=pointer.clientY+10+'px';
      },capture);
      window.addEventListener('pointerup',pointer=>{
        if(pointer.pointerId!==pointerId)return;
        cancel();
        if(ghost){pointer.preventDefault();pointer.stopPropagation();move(pointer.clientX,pointer.clientY)}
      },capture);
      window.addEventListener('keydown',key=>{
        if(key.key!=='Escape')return;
        key.preventDefault();key.stopPropagation();cancel();
        span.focus({preventScroll:true});
      },capture);
      handle.addEventListener('lostpointercapture',cancel,capture);
      window.addEventListener('blur',cancel,capture);
      window.addEventListener('pointercancel',cancel,capture);
    };
    handle.onpointerup=event=>event.stopPropagation();
    span.append(handle);
  }
}

const catalog:[Caption,string,WordMathExpressionEdit][]=[
  [['分式','Fraction'],'ᵃ⁄ᵦ',{kind:'fraction',numerator:'',denominator:''}],
  [['根式','Radical'],'√□',{kind:'radical',radicand:''}],
  [['上标','Superscript'],'xⁿ',{kind:'superscript',base:'',superscript:''}],
  [['下标','Subscript'],'xₙ',{kind:'subscript',base:'',subscript:''}],
  [['积分','Integral'],'∫ₐᵇ □',{kind:'nary',operator:'integral',upper:'',lower:'',operand:''}],
  [['求和','Sum'],'∑ᵢ □',{kind:'nary',operator:'sum',upper:'',lower:'',operand:''}],
  [['函数','Function'],'sin □',{kind:'function',name:'sin',argument:''}],
  [['括号','Brackets'],'(□)',{kind:'delimiter',open:'(',close:')',expression:''}],
  [['极限','Limit'],'limₓ→₀',{kind:'limit',expression:'lim',position:'lower',limit:''}],
  [['矩阵','Matrix'],'⎡□ □⎤',{kind:'matrix',rows:[['',''],['','']]}],
  [['向量','Vector'],'x⃗',{kind:'accent',accent:'arrow',base:''}],
  [['圆周率','Pi'],'π',{kind:'text',text:'π'}],
  [['上下标','Subscript and superscript'],'xᵢⁿ',{kind:'subsup',base:'',subscript:'',superscript:''}],
  [['左上下标','Prescripts'],'ₐᵇx',{kind:'presubsup',base:'',preSubscript:'',preSuperscript:''}],
  [['上括弧','Overbrace'],'⏞',{kind:'group',character:'brace',position:'top',expression:''}],
  [['带指数根式','Indexed root'],'ⁿ√□',{kind:'radical',degree:'',radicand:''}],
  [['方括号','Square brackets'],'[□]',{kind:'delimiter',open:'[',close:']',expression:''}],
  [['大括号','Braces'],'{□}',{kind:'delimiter',open:'{',close:'}',expression:''}],
  [['绝对值','Absolute value'],'|□|',{kind:'delimiter',open:'|',close:'|',expression:''}],
  [['求积','Product'],'∏ᵢ □',{kind:'nary',operator:'product',upper:'',lower:'',operand:''}],
  [['平均值','Mean'],'x̄',{kind:'accent',accent:'bar',base:'x'}],
  [['勾股定理','Pythagorean theorem'],'a²+b²=c²',pythagorean],
  [['单位圆','Unit circle'],'x²+y²=1',unitCircle],
  [['差商','Difference quotient'],'Δy/Δx',{kind:'fraction',numerator:'Δy',denominator:'Δx'}],
];

export function wordMathGallery(tools:WordTools,at:{paragraphId:string;offset:number},enabled:boolean) {
  return tools.action(['公式结构库','Equation structures'],'sigma',anchor=>{
    const menu=element('div','menu word-math-menu');
    for (const [label,glyph,expression] of catalog) {
      const item=button(tools.label(label),()=>{
        tools.app.popups.close();
        tools.app.act(()=>tools.dispatch({kind:'word.insertMath',...at,expression}));
      });
      item.prepend(element('span','',glyph));
      menu.append(item);
    }
    tools.app.popups.open(anchor.getBoundingClientRect(),menu);
  },{disabled:!enabled});
}

const symbolGroups: [Caption,string][] = [
  [['运算符','Operators'],'±∓×÷·∞∑∏∫∂∇√'],
  [['关系符','Relations'],'≈≠≤≥≡∝∈∉⊂⊆∪∩'],
  [['希腊字母','Greek letters'],'αβγδεθλμπρσφωΔΘΣΦΩ'],
  [['箭头','Arrows'],'←↑→↓↔⇒⇔↦'],
];

export function wordMathSymbols(tools:WordTools,at:{paragraphId:string;offset:number},enabled:boolean,term:()=>WordCommand<'word.editMathSlot'>|undefined) {
  return tools.action(['公式符号','Equation symbols'],'omega',anchor=>{
    const target=term();
    const menu=element('div','menu word-math-menu word-math-symbols');
    menu.style.gridTemplateColumns='repeat(6,1fr)';
    const heading=(name:Caption)=>{
      const row=element('strong','',tools.label(name));
      row.style.gridColumn='1 / -1';
      row.style.padding='5px';
      menu.append(row);
    };
    heading(target ? ['插入到当前公式项末尾','Append to selected term'] : ['插入为新公式','Insert as new equation']);
    for(const [name,glyphs] of symbolGroups){
      heading(name);
      for(const glyph of glyphs){
        const item=button(glyph,()=>{
          tools.app.popups.close();
          tools.app.act(()=>tools.dispatch(target ?
            {...target,text:String(target.expected)+glyph} : {kind:'word.insertMath',...at,expression:{kind:'text',text:glyph}}));
        });
        item.replaceChildren(element('span','',glyph));
        menu.append(item);
      }
    }
    tools.app.popups.open(anchor.getBoundingClientRect(),menu);
  },{disabled:!enabled});
}

export function wordLatexForm(tools:WordTools,anchor:HTMLElement,address:WordEquationAddress|{paragraphId:string;offset:number},original?:unknown) {
  let latex='';
  const editing='ordinal' in address;
  const expected=typeof original==='string'?original:undefined;
  if (editing) try {
    if (expected===undefined) throw new Error();
    latex=latexFromUnicode(expected);
  } catch {
    tools.app.alert(tools.label(['无法无损转换这条公式，已保留原式。','This equation cannot be converted losslessly. It has been preserved.']));
    return;
  }
  const invalid=tools.label(['请检查分式、根式、上下标和成对花括号。','Check fractions, roots, scripts and matching braces.']);
  const preview=(value:string)=>{
    try {return unicodeFromLatex(value)}
    catch {return undefined}
  };
  openWordSettings(tools,anchor,['LaTeX 输入','LaTeX input'],[{
    name:editing?['当前公式','Current equation']:['插入公式','Insert equation'],
    submitDisabled:values=>!preview(values.tex ?? ''),fields:[
    {key:'tex',title:['LaTeX 表达式','LaTeX expression'],value:latex,required:true},
  ]}],values=>{
    if (latex===values.tex) return;
    const text=unicodeFromLatex(values.tex ?? '');
    if (editing) {
      if (expected===undefined) return;
      return {kind:'word.writeMathLinear' as const,...address,expected,text};
    }
    return {kind:'word.insertMath' as const,...address,expression:{kind:'unicodeMath',text}};
  },(node,values)=>{
    const value=preview(values.tex ?? '');
    node.textContent=value?'UnicodeMath   '+value:invalid;
  });
}
