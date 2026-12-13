import { unicodeFromLatex,latexFromUnicode } from '@mokrew/document/docx/equation-latex';
import { button,element } from './dom.js';
import type { Caption,Fields,OfficeTools } from './office-ribbon.js';
import type { WordEquationAddress } from './word-equation-mode.js';
import { openWordSettings } from './word-settings.js';

export function equationHandles(span:HTMLElement,local:(name:Caption)=>string,select:()=>void,options:(anchor:HTMLElement)=>void) {
  for (const [name,glyph,action] of [
    [local(['选择整式','Select equation']),'grip-vertical',select],
    [local(['公式选项','Equation options']),'chevron-down',options],
  ] as const) {
    const handle=button(name,event=>{event.stopPropagation();action(handle)},glyph,'word-equation-handle');
    handle.title=name;
    handle.dataset.wordInlineLength='0';
    handle.contentEditable='false';
    handle.onpointerdown=event=>{event.preventDefault();event.stopPropagation()};
    handle.onpointerup=event=>event.stopPropagation();
    span.append(handle);
  }
}

const catalog:[Caption,string,Fields][]=[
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
];

export function wordMathGallery(tools:OfficeTools,at:Fields,enabled:boolean) {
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

export function wordLatexForm(tools:OfficeTools,anchor:HTMLElement,address:WordEquationAddress,original:unknown) {
  let latex='';
  try {
    if (typeof original!=='string') throw new Error();
    latex=latexFromUnicode(original);
  } catch {
    tools.app.alert(tools.label(['无法无损转换这条公式，已保留原式。','This equation cannot be converted losslessly. It has been preserved.']));
    return;
  }
  const invalid=tools.label(['请检查分式、根式、上下标和成对花括号。','Check fractions, roots, scripts and matching braces.']);
  openWordSettings(tools,anchor,['LaTeX 输入','LaTeX input'],[{name:['当前公式','Current equation'],fields:[
    {key:'tex',title:['LaTeX 表达式','LaTeX expression'],value:latex,required:true},
  ]}],values=>{
    if (latex===values.tex) return;
    try {return {kind:'word.writeMathLinear',...address,expected:original,text:unicodeFromLatex(values.tex!)}}
    catch {throw new Error(invalid)}
  },(node,values)=>{
    try {node.textContent='UnicodeMath   '+unicodeFromLatex(values.tex!)}
    catch {node.textContent=invalid}
  });
}
