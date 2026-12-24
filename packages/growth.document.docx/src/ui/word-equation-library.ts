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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { readWordPreference, wordValues } from './word-values.js';
import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

type Term=string|WordMathExpressionEdit;
type NaryOperator=Extract<WordMathExpressionEdit,{kind:'nary'}>['operator'];
type Accent=Extract<WordMathExpressionEdit,{kind:'accent'}>['accent'];
type Tile={name:string;view:string;value:Term};
type Group=[string,Tile[]];
const tile=(name:string,view:string,value:Term):Tile=>({name,view,value});
const seq=(...items:Term[]):WordMathExpressionEdit=>({kind:'sequence',items});
const frac=(numerator:Term='',denominator:Term='',style:NonNullable<Extract<WordMathExpressionEdit,{kind:'fraction'}>['style']>='bar'):WordMathExpressionEdit=>({kind:'fraction',numerator,denominator,style});
const root=(radicand:Term='',degree?:string):WordMathExpressionEdit=>({kind:'radical',radicand,...optionalField('degree',degree)});
const pow=(base:Term='',superscript:Term=''):WordMathExpressionEdit=>({kind:'superscript',base,superscript});
const sub=(base:Term='',subscript:Term=''):WordMathExpressionEdit=>({kind:'subscript',base,subscript});
const limits=(expression:Term,limit:Term,position:'lower'|'upper'='lower'):WordMathExpressionEdit=>({kind:'limit',expression,limit,position});
const func=(name:Term,argument:Term=''):WordMathExpressionEdit=>({kind:'function',name,argument});
const fence=(open:string,close:string,...items:Term[]):WordMathExpressionEdit=>({kind:'fence',open,close,items:items.length?items:['']});
const matrix=(rows:string[][]):WordMathExpressionEdit=>({kind:'matrix',rows});
const nary=(operator:NaryOperator,i:number):WordMathExpressionEdit=>({kind:'nary',operator,placement:i===2||i===4?'stack':'side',
  ...(i?{lower:''}:{}),...(i===1||i===2?{upper:''}:{}),operand:''});
const opTiles=(ops:NaryOperator[],n=5)=>ops.flatMap(op=>['无界','侧限','上下限','右下限','下限'].slice(0,n)
  .map((name,i)=>tile(op+name,itemAt([op+' □',op+'ₐᵇ □','ᵇ'+op+'ₐ □',op+'ᵢ □',op+'₍ᵢ₎ □'], i),nary(op,i))));
const sine=['sin','cos','tan','csc','sec','cot'];
const trigs=(mode:'direct'|'inverse'|'hyperbolic')=>sine.map(s=>{
  const name=mode==='hyperbolic'?s+'h':s;
  const v=mode==='inverse'?name+'⁻¹':name;
  return tile(v,v+' □',func(mode==='inverse'?pow(name,'−1'):name));
});
const marks=(base:Term,accent:Accent='bar',position:'top'|'bottom'='top'):WordMathExpressionEdit=>({kind:'accent',base,accent,position});
const blankMatrix=(m:number,n:number,ones?:string)=>matrix(Array.from({length:m},(_,i)=>
  Array.from({length:n},(_,j)=>ones===undefined?'':i===j?'1':ones)));
const pair=(chars:string)=>tile(chars,chars[0]+'□'+chars[1],fence(chars.charAt(0),chars.charAt(1)));
const reaction=seq('2',sub('H','2'),'+',sub('O','2'),'→','2',sub('H','2'),'O');
export const pythagorean=seq(pow('a','2'),'+',pow('b','2'),'=',pow('c','2'));
export const unitCircle=seq(pow('x','2'),'+',pow('y','2'),'=1');
const formulas:Record<string,Group[]>={
  常用公式:[
    ['数学公式',[tile('差的平方','(xᵢ−yᵢ)²',pow(fence('(',')',seq(sub('x','i'),'−',sub('y','i'))),'2')),
      tile('勾股定理','a²+b²=c²',pythagorean),tile('单位圆','x²+y²=1',unitCircle),
      tile('圆的面积','A=πr²',seq('A=π',pow('r','2')))]],
    ['物理公式',[tile('匀加速度','v=v₀+at (m·s⁻¹)',seq('v=',sub('v','0'),'+at (m·',pow('s','−1'),')')),
      tile('质能方程','E=mc²',seq('E=m',pow('c','2')))]],
    ['化学公式',[tile('水的合成','2H₂+O₂→2H₂O',reaction)]],
  ],
  分数:[
    ['分数结构',[tile('横式分数','□ ─ □',frac()),tile('斜式分数','ᵃ∕ᵦ',frac('','','skw')),
      tile('线性分数','□ / □',frac('','','lin')),tile('小型分数','ᵃ⁄ᵦ',frac('','','small'))]],
    ['常用分数',['dy/dx','Δy/Δx','∂y/∂x','δy/δx','π/2'].map(text=>{
      const [a,b]=text.split('/');return tile(text,text,frac(a,b,'skw'));
    })],
  ],
  上下标:[
    ['下标和上标',[tile('右上标','xⁿ',pow()),tile('右下标','xₙ',sub()),
      tile('右侧双标','xᵢⁿ',{kind:'subsup',base:'',subscript:'',superscript:''}),
      tile('左侧双标','ₐᵇx',{kind:'presubsup',base:'',preSubscript:'',preSuperscript:''})]],
    ['常用的下标和上标',[tile('嵌套标记','xᵢⱼ',sub('x',sub('i','j'))),tile('复指数','eⁱˣ',pow('e','ix')),
      tile('平方','x²',pow('x','2')),tile('前置双标','₆¹²C',{kind:'presubsup',base:'C',preSubscript:'6',preSuperscript:'12'})]],
  ],
  根式:[
    ['根式模板',[tile('平方根','√□',root()),tile('任意根次','ⁿ√□',root('','')),tile('二次根','²√□',root('','2')),tile('三次根','³√□',root('','3'))]],
    ['常用根式',[tile('求根公式','−b±√Δ / 2a',frac(seq('−b±',root(seq(pow('b','2'),'−4ac'))),'2a')),
      tile('平方和根式','√a²+b²',root(seq(pow('a','2'),'+',pow('b','2'))))]],
  ],
  积分:[['积分',opTiles(['∫', '∬', '∭'],3)],['围道积分',opTiles(['∮', '∯', '∰'],3)]],
  大型运算符:[['求和',opTiles(['∑'])],['乘积和副积',opTiles(['∏', '∐'])],['并集和交集',opTiles(['⋃', '⋂'])],['其他大型运算符',opTiles(['⋁', '⋀', '⨁', '⨂'])]],
  括号:[
    ['方括号',['()','[]','{}','⟨⟩','⌊⌋','⌈⌉','||','‖‖','[)','(]','⟦⟧'].map(pair)],
    ['带分隔符的方括号',['()','[]','{}','⟨⟩'].flatMap(pair=>[2,3].map(n=>{
      const text=pair[0]+Array<string>(n).fill('□').join('|')+pair[1];return tile(text,text,fence(pair.charAt(0),pair.charAt(1),...Array<string>(n).fill('')));
    }))],
    ['单方括号',[...'([{⟨)]}⟩'].map((s,i)=>tile('单'+s,i<4?s+'□':'□'+s,fence(i<4?s:'',i<4?'':s)))],
  ],
  函数:[['三角函数',trigs('direct')],['反函数',trigs('inverse')],['双曲函数',trigs('hyperbolic')]],
  导数符号:[
    ['导数符号',[...(['dot','doubleDot','tripleDot','hat','check','acute','grave','breve','tilde','arrow','left','both'] as const)
      .map((name,i)=>tile('重音 '+name,itemAt(['ẋ','ẍ','x⃛','x̂','x̌','x́','x̀','x̆','x̃','x⃗','x⃖','x⃡'], i),marks('',name))),
      ...(['top','bottom'] as const).map(position=>tile(position==='top'?'上括弧':'下括弧',position==='top'?'⏞':'⏟',{kind:'group',character:'brace',position,expression:''}))]],
    ['带框公式',[tile('空框','▢',{kind:'box',style:'bordered',expression:''}),
      tile('带框等式','a²=b²+c²',{kind:'box',style:'bordered',expression:seq(pow('a','2'),'=',pow('b','2'),'+',pow('c','2'))})]],
    ['顶线和底线',[tile('顶线','x̄',marks('')),tile('底线','x̲',marks('','bar','bottom'))]],
    ['常用导数对象',['A','ABC','x⊕y'].map(name=>tile('上划线 '+name,name+'̅',marks(name)))],
  ],
  极限和对数:[
    ['函数',[tile('带底对数','logₐ □',func(sub('log',''))),tile('普通对数','log □',func('log')),
      ...['lim','min','max'].map(name=>tile(name,name+'ₓ □',func(limits(name,'')))),tile('ln','ln □',func('ln'))]],
    ['常用函数',[tile('趋于无穷','lim ₓ→∞',func(limits('lim',seq('x→','∞')),pow(fence('(',')',seq('1+',frac('1','x'))),'x'))),
      tile('区间最大值','max ₀≤ₓ≤₁',func(limits('max','0≤x≤1'),func('f','x')))]],
  ],
  运算符结构:[
    ['基本运算符',[':=','==','+=','−=','≡','≈','≜'].map(name=>tile(name,name,name==='≜'?limits('=','Δ','upper'):name))],
    ['运算符结构',[...'←→↔⇐⇒⇔'].flatMap(s=>(['upper','lower'] as const).map(pos=>tile((pos==='upper'?'上':'下')+s,pos==='upper'?'ᵃ'+s:s+'ₐ',limits(s,'',pos))))],
    ['常用运算符结构',['yields','Δ'].map(name=>tile(name,name+' →',limits('→',name,'upper')))],
  ],
  矩阵:[
    ['空矩阵',([[1,2],[2,1],[1,3],[3,1],[2,2],[2,3],[3,2],[3,3]] as const).map(([m,n])=>tile(m+'×'+n,m+'×'+n,blankMatrix(m,n)))],
    ['点',[...'⋯…⋮⋱⋰'].map(name=>tile(name,name,name))],
    ['单位矩阵',[2,3].flatMap(n=>['0',''].map(z=>tile((z?'零':'空')+n,n+'×'+n+(z?' 0':' □'),blankMatrix(n,n,z))))],
    ['括号矩阵',['()','[]','||','‖‖'].map(p=>tile('矩阵 '+p,p[0]+'2×2'+p[1],fence(p.charAt(0),p.charAt(1),blankMatrix(2,2))))],
    ['稀疏矩阵',[tile('稀疏对角阵','⋱',matrix([['a','⋯',''],['⋮','⋱','⋮'],['','⋯','b']])),
      tile('稀疏反对角阵','⋰',matrix([['','⋯','a'],['⋮','⋰','⋮'],['b','⋯','']]))]],
  ],
};
const symbols:Record<string,string>={
  基础数学:'±∞=≠≈≤≥÷×−+∓∝%‰∴∵∂∇√∛∅∈∉∋∧∨∩∪∀∃∄∠°',
  字母类符号:'ℂℍℕℙℚℝℤℏℓℱℇ℘ℜℑℵℶℷℸ',
  运算符:'±∓×÷·⋅∗∘⊕⊗⊙∫∑∏⊥⊤≡≈≤≥',
  箭头:'←↑→↓↔↕⇐⇑⇒⇓⇔⇕↦⇌↗↘↙↖',
  希腊字母:'αβγδεζηθικλμνξοπρστυφχψωςϵϑϰϖϱϕΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ',
  求反运算符:'≠≮≯≰≱≁≉≢∉∌⊄⊅⊈⊉∤∦',
  手写体:'𝒜ℬ𝒞𝒟ℰℱ𝒢ℋℐ𝒥𝒦ℒℳ𝒩𝒪𝒫𝒬ℛ𝒮𝒯𝒰𝒱𝒲𝒳𝒴𝒵𝒶𝒷𝒸𝒹ℯ𝒻𝓰𝒽𝒾𝒿𝓀𝓁𝓂𝓃ℴ𝓅𝓆𝓇𝓈𝓉𝓊𝓋𝓌𝓍𝓎𝓏',
  几何学:'∠∡∢⊾∟∥⊥△▽□◇○⌒≅∼∝',
};
function expressionFor(value: Term, selected?:string):WordMathExpressionEdit {
  if (typeof value==='string') return {kind:'text',text:value};
  if (selected) {
    if ('radicand' in value && value.radicand==='') return {...value,radicand:selected};
    if ('base' in value && value.base==='') return {...value,base:selected};
    if ('numerator' in value && value.numerator==='') return {...value,numerator:selected};
    if ('argument' in value && value.argument==='') return {...value,argument:selected};
    if ('operand' in value && value.operand==='') return {...value,operand:selected};
    if ('expression' in value && value.expression==='') return {...value,expression:selected};
  }
  return value;
}

export function wordEquationRecipes(tools:WordTools,at:{paragraphId:string;offset:number},slot?:WordCommand<'word.editMathSlot'>):MenuAction[] {
  const items=formulas.常用公式 ?? [];
  const templates=items.flatMap(([,tiles])=>tiles);
  const storage='mokrew.docx.math.favorites.v1';
  let saved:unknown=[];
  try{saved=readWordPreference(storage)}catch{/* corrupt optional preference */}
  const favorites=new Set(templates.filter(t=>wordValues(saved).includes(t.name)).map(t=>t.name));
  const option=(t:Tile)=>({
    label:t.name,shortcut:t.view,run:()=>tools.app.act(()=>tools.dispatch(slot?
      {...slot,expression:expressionFor(t.value)}:{kind:'word.insertMath',...at,expression:expressionFor(t.value)})),
  });
  return [
    ...items.map(([label,tiles])=>({label,run:()=>{},children:tiles.map(option)})),
    {label:tools.label(['我的收藏','Favorites']),icon:'star',run:()=>{},separated:true,
      children:favorites.size?templates.filter(t=>favorites.has(t.name)).map(option):
        [{label:tools.label(['暂无收藏','No favorites yet']),disabled:true,run:()=>{}}]},
    {label:tools.label(['管理收藏','Manage favorites']),run:()=>{},children:templates.map(t=>({
      label:t.name,checked:favorites.has(t.name),checkbox:true,run:()=>{
        if(favorites.has(t.name))favorites.delete(t.name);else favorites.add(t.name);
        try{localStorage.setItem(storage,JSON.stringify([...favorites]))}
        catch{tools.app.alert(tools.label(['无法保存公式收藏','Could not save equation favorites']))}
      },
    }))},
  ];
}

type Target=()=>WordCommand<'word.editMathSlot'>|undefined;
export function equationLibrary(tools:WordTools,at:{paragraphId:string;offset:number},enabled:boolean,target:Target) {
  const panel=(name:string,items:Group[],glyphs=false)=>{
    const caption:Caption=[name,name];
    const control=tools.action(caption,'chevron-down',anchor=>{
      const slot=target();
      if(name==='常用公式'){
        tools.app.popups.menu(anchor.getBoundingClientRect(),wordEquationRecipes(tools,at,slot));
        return;
      }
      const menu=element('div','menu word-math-menu');
      menu.dataset.equationLibrary=name;
      menu.style.cssText='grid-template-columns:repeat('+(glyphs?6:3)+',minmax(0,1fr));max-height:min(465px,70vh);width:min(370px,90vw);grid-auto-rows:max-content';
      for(const [section,tiles] of items) {
        const heading=element('strong','',section);
        heading.style.cssText='grid-column:1/-1;padding:5px;color:var(--muted)';
        menu.append(heading);
        for(const {value,view,name:label} of tiles) {
          const card=button(label,()=>{
            tools.app.popups.close();
            const expression=expressionFor(value,glyphs?undefined:slot?.expected);
            tools.app.act(()=>tools.dispatch(slot?
              glyphs?{...slot,text:String(slot.expected)+view}:{...slot,expression}
              :{kind:'word.insertMath',...at,expression}));
          });
          card.dataset.equationCard=label;
          card.dataset.equationSection=section;
          card.title=label;
          card.replaceChildren(element('span','',view));
          if(!glyphs&&view!==label)card.append(element('small','',label));
          menu.append(card);
        }
      }
      if(glyphs && typeof slot?.expected==='string' && slot.expected){
        const selected=slot.expected;
        const caption=tools.label(['复制当前公式项','Copy current equation term']);
        const copy=button(caption,()=>{
          tools.app.popups.close();
          tools.app.act(()=>navigator.clipboard.writeText(selected));
        });
        copy.textContent=caption;
        copy.style.gridColumn='1/-1';
        menu.append(copy);
      }
      tools.app.popups.open(anchor.getBoundingClientRect(),menu);
    },{disabled:!enabled});
    control.dataset.equationCategory=name;
    control.setAttribute('aria-haspopup','dialog');
    return control;
  };
  const splitRows=(items:HTMLButtonElement[])=>{
    const middle=Math.ceil(items.length/2);
    return tools.rows(items.slice(0,middle),items.slice(middle));
  };
  return [tools.group(['符号','Symbols'],splitRows(Object.entries(symbols).map(([name,chars])=>panel(name,
    [[name,[...new Set([...chars])].map(c=>tile(c,c,c))]],true)))),
    tools.group(['结构','Structures'],splitRows(Object.entries(formulas).map(([name,groups])=>panel(name,groups))))];
}
