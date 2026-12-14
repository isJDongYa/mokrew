import { type Fields, type OfficeTools, type Caption, numeric, object, records, stringValue, solidColor } from './office-ribbon.js';
import { type Field, flag, openWordSettings, opt, unit, wordLauncher } from './word-settings.js';
import { officeFontAvailable, paintWordEmphasis } from './word-typography.js';
import { wordSizeValue } from './word-font-combo.js';
import type { wordRunFormatting } from './word-format-controls.js';
import type { OfficeView } from './office-workbench.js';

export function wordFontSettings(view:OfficeView, selection:ReturnType<typeof wordRunFormatting>, sample:string) {
  const {tools} = view;
  const {format,uniform,canFormat,patch} = selection;
  const read = (key:string, fallback?:unknown) => uniform(key) ? format[key] ?? fallback : undefined;
  const toggle = (key:string,title:Caption) => flag(key,title,read(key,false));
  const marks = opt(['none','无','None'],['dot','点','Dot'],['comma','逗号','Comma'],['circle','圆圈','Circle'],['underDot','下点','Under dot']);
  const lines = opt(['none','无','None'],['single','单线','Single'],['double','双线','Double'],['thick','粗线','Thick'],
    ['dotted','点线','Dotted'],['dash','虚线','Dashed'],['wave','波浪线','Wave']);
  const title:Caption = ['字体设置','Font settings'];
  const initialSpacing = read('characterSpacing',0);
  const spacing = (d:Record<string,string>) => d.spacingMode === 'standard' ? 0 :
    Number(d.characterSpacing || 0) * (d.spacingMode === 'condensed' ? -1 : 1);
  return wordLauncher(tools,title,anchor => {
    const restore = view.holdWordColorTarget?.();
    const typography=view.wordTypography;
    const availability=typography?.availability ?? new Map<string,boolean>();
    const typefaces=opt(['normal','常规','Regular'],['italic','倾斜','Italic'],['bold','加粗','Bold'],['both','加粗 倾斜','Bold italic']);
    const face=(bold:string,italic:string)=>uniform(bold)&&uniform(italic)
      ? format[bold] ? (format[italic]?'both':'bold') : (format[italic]?'italic':'normal') : undefined;
    openWordSettings(tools,anchor,title,[
      {name:['字体','Font'],fields:[
        {key:'eastAsiaFont',title:['中文字体','East Asian'],value:read('eastAsiaFont',read('fontFamily'))},
        {key:'asciiFont',title:['西文字体','Latin'],value:read('asciiFont',read('fontFamily'))},
        {key:'face',title:['字形','Font style'],value:face('bold','italic'),options:typefaces},
        {key:'fontSize',title:['字号','Font size'],value:read('fontSize')},
        {key:'complexScriptFont',title:['复杂文种','Complex script'],value:read('complexScriptFont')},
        {key:'complexFace',title:['复杂文种字形','Complex script style'],value:face('complexBold','complexItalic'),options:typefaces},
        {key:'complexScriptFontSize',title:['复杂文种字号','Complex script size'],value:read('complexScriptFontSize',read('fontSize'))},
        {key:'color',title:['文字颜色','Font color'],type:'color',value:solidColor(read('color')) || '#000000'},
        {key:'verticalAlign',title:['位置','Position'],value:read('verticalAlign','baseline'),
          options:opt(['baseline','正常','Normal'],['superscript','上标','Superscript'],['subscript','下标','Subscript'])},
        {key:'capitalization',title:['大小写效果','Capitalization'],value:read('capitalization','none'),
          options:opt(['none','常规','Normal'],['uppercase','全部大写字母','All caps'],['small-caps','小型大写字母','Small caps'])},
        {key:'underlineStyle',title:['下划线线型','Underline'],value:read('underlineStyle','none'),options:lines},
        {key:'underlineColor',title:['下划线颜色','Underline color'],type:'color',value:solidColor(read('underlineColor')) || '#000000',
          disabled:d=>!d.underlineStyle || d.underlineStyle==='none'},
        {key:'strikeMode',title:['删除线','Strikethrough'],value:uniform('strike') && uniform('doubleStrike')
          ? format.doubleStrike ? 'double' : format.strike ? 'single' : 'none' : undefined,
          options:opt(['none','无','None'],['single','单删除线','Single'],['double','双删除线','Double'])},
        {key:'emphasis',title:['着重号','Emphasis'],value:read('emphasis','none'),options:marks},toggle('hidden',['隐藏文字','Hidden']),
      ]},
      {name:['字符间距','Character spacing'],fields:[
        unit('scaling',['缩放（%）','Scale (%)'],read('scaling',100),1,600),
        {key:'spacingMode',title:['间距','Spacing'],value:initialSpacing === undefined ? undefined :
          Number(initialSpacing) < 0 ? 'condensed' : Number(initialSpacing) > 0 ? 'expanded' : 'standard',
          options:opt(['standard','标准','Normal'],['expanded','加宽','Expanded'],['condensed','紧缩','Condensed'])},
        {...unit('characterSpacing',['字距（磅）','By (pt)'],Math.abs(Number(initialSpacing)) || 1,0.05),
          disabled:d=>!d.spacingMode || d.spacingMode==='standard'},
        unit('position',['提升或降低（磅）','Raise or lower (pt)'],read('position',0),-1584),
        flag('kernEnabled',['为字体调整字间距','Kerning for fonts'],uniform('kerning')?numeric(format.kerning)>0:undefined),
        {...unit('kerning',['起始字号（磅）','Points and above'],numeric(format.kerning)||12,1,400),disabled:d=>d.kernEnabled!=='true'},
        flag('snapToGrid',['如果定义了文档网格，则对齐网格','Snap to document grid'],read('snapToGrid',true)),
      ]},
    ],(d,dirty)=>{
      const updates:Fields = {};
      for (const key of dirty) {
        const v = d[key]!;
        if (key === 'fontSize' || key === 'complexScriptFontSize') {
          const size = wordSizeValue(v);
          if (!size) throw new Error(tools.label(['请输入中文字号或 1–400 磅。','Use a Chinese size name or 1–400 pt.']));
          updates[key] = size;
        } else if(key==='face'||key==='complexFace') {
          updates[key==='face'?'bold':'complexBold']=v==='bold'||v==='both';
          updates[key==='face'?'italic':'complexItalic']=v==='italic'||v==='both';
        } else if(key==='kernEnabled'||key==='kerning') {
          updates.kerning=d.kernEnabled==='true'?Number(d.kerning):0;
        } else if (key === 'strikeMode') {
          updates.strike = v === 'single';
          updates.doubleStrike = v === 'double';
        } else if (['snapToGrid','hidden'].includes(key)) updates[key] = v === 'true';
        else if (key === 'characterSpacing' || key === 'spacingMode') updates.characterSpacing = spacing(d);
        else if (key === 'scaling' || key === 'position') updates[key] = Number(v);
        else if (v.trim()) updates[key] = v.trim();
      }
      // A normal toolbar size change affects all scripts. The dialog has
      // independent values, so preserve untouched complex-script properties.
      if(dirty.has('fontSize') && !dirty.has('complexScriptFontSize') && wordSizeValue(d.complexScriptFontSize??''))
        updates.complexScriptFontSize=wordSizeValue(d.complexScriptFontSize!);
      if(dirty.has('face') && !dirty.has('complexFace') && d.complexFace) {
        updates.complexBold=d.complexFace==='bold'||d.complexFace==='both';
        updates.complexItalic=d.complexFace==='italic'||d.complexFace==='both';
      }
      return Object.keys(updates).length ? patch(updates) : undefined;
    },(node,d)=>{
      node.textContent = sample.trim().slice(0,90) || '字体预览  AaBb  123';
      const line = d.underlineStyle && d.underlineStyle !== 'none';
      const baseline = d.verticalAlign==='subscript' ? 4 : d.verticalAlign==='superscript' ? -6 : 0;
      const size = Math.min(34,wordSizeValue(d.fontSize ?? '') ?? 12);
      paintWordEmphasis(node,d.emphasis);
      Object.assign(node.style,{
        fontWeight:d.face==='bold'||d.face==='both' ? '700':'400', fontStyle:d.face==='italic'||d.face==='both'?'italic':'normal',
        textTransform:d.capitalization==='uppercase'?'uppercase':'none',fontVariantCaps:d.capitalization==='small-caps'?'small-caps':'normal',
        fontFamily:[d.asciiFont,d.eastAsiaFont,d.complexScriptFont].filter(Boolean).join(', '),
        color:d.color, fontSize:size * (baseline ? .75 : 1)+'pt',
        letterSpacing:spacing(d)+'pt', opacity:d.hidden==='true'?'.45':'1',
        textDecorationLine:[line ? 'underline':'',d.strikeMode && d.strikeMode !== 'none' ? 'line-through':''].join(' ').trim() || 'none',
        textDecorationColor:line?d.underlineColor:'currentColor',
        textDecorationStyle:d.strikeMode === 'double' || d.underlineStyle === 'double'?'double':
          d.underlineStyle==='wave'?'wavy':d.underlineStyle==='dash'?'dashed':d.underlineStyle==='dotted'?'dotted':'solid',
        transform:'translateY('+Math.max(-15,Math.min(15,baseline-Number(d.position || 0)))+'pt) scaleX('+Math.max(.01,Math.min(6,Number(d.scaling)/100||1))+')',
      });
      const missing=[...new Set([d.eastAsiaFont,d.asciiFont,d.complexScriptFont].map(v=>v?.trim()).filter(name=>
        name && !typography?.embedded.has(name.toLowerCase()) && !officeFontAvailable(name,availability)))];
      let hint=node.nextElementSibling;
      if(!hint?.matches('.word-font-availability')) {
        hint=document.createElement('small');
        hint.className='word-font-availability';
        hint.setAttribute('role','status');
        node.after(hint);
      }
      hint.textContent=missing.length?tools.label(['尚未安装字体，将采用替代字体。','Missing fonts will use a substitute. '])+missing.join('、'):'';
      (hint as HTMLElement).hidden=!missing.length;
    },restore);
  },canFormat);
}

export function wordParagraphSettings(view:OfficeView, paragraphs:Fields[], apply:(patch:Fields)=>Fields | undefined) {
  const {tools} = view;
  const title:Caption = ['段落设置','Paragraph settings'];
  const first = paragraphs[0];
  const props = paragraphs.map(p=>object(p.paragraphFormat));
  const read = (key:string,fallback?:unknown) => props.every(p=>p[key]===props[0]?.[key]) ? props[0]?.[key] ?? fallback : undefined;
  const size = numeric(records(first?.runs)[0]?.fontSize) || 11;
  const checks:[string,Caption][] = [
    ['widowControl',['孤行控制','Widow / orphan control']],['keepWithNext',['与下段同页','Keep with next']],
    ['keepLines',['段中不分页','Keep lines together']],['pageBreakBefore',['段前分页','Page break before']],
    ['kinsoku',['按中文习惯控制首尾字符','East Asian line breaks']],['wordWrap',['允许西文单词中间换行','Wrap Latin words']],
    ['overflowPunctuation',['允许标点溢出边界','Hanging punctuation']],['topLinePunctuation',['行首标点压缩','Compress leading punctuation']],
    ['autoSpaceEastAsianLatin',['自动调整中文与西文间距','Space Latin and Chinese']],['autoSpaceEastAsianNumber',['自动调整中文与数字间距','Space numbers and Chinese']],
    ['snapToGrid',['与网格对齐','Snap to grid']],
  ];
  const levels = Array.from({length:9},(_,i)=>[String(i),[String(i+1)+' 级',String(i+1)]] as const);
  const defaults=new Set(['widowControl','kinsoku','overflowPunctuation','autoSpaceEastAsianLatin','autoSpaceEastAsianNumber','snapToGrid']);
  const rule=read('lineRule','auto'), spacing=read('lineSpacing',1);
  const multiples:Record<string,number>={single:1,oneAndHalf:1.5,double:2};
  const initialRule=rule==='auto'?Object.keys(multiples).find(key=>multiples[key]===spacing)??rule:rule;
  const special = numeric(read('firstLineIndent'))||numeric(read('firstLineChars')) ? 'firstLineIndent' :
    numeric(read('hangingIndent'))||numeric(read('hangingChars')) ? 'hangingIndent' : 'none';
  const amount=read(special==='firstLineIndent'?'firstLineChars':'hangingChars');
  const lineHeight=(rule?:string,spacing=1)=>rule==='exact'?spacing:rule==='atLeast'?Math.max(spacing,size*1.2):size*1.2*spacing;
  const num = (key:string,title:Caption, def=0,min=0) => unit(key,title,read(key,def),min);
  return wordLauncher(tools,title,anchor=>{
    const fields:Field[] = [
      {key:'alignment',title:['对齐方式','Alignment'],value:read('alignment','left'),
        options:opt(['left','左对齐','Left'],['center','居中','Center'],['right','右对齐','Right'],['justify','两端对齐','Justify'],['distribute','分散对齐','Distributed'])},
      {key:'outlineLevel',title:['大纲级别','Outline level'],value:paragraphs.every(p=>p.outlineLevel===first?.outlineLevel)?first?.outlineLevel ?? 9:undefined,options:[['9',['正文文本','Body text']],...levels]},
      num('leftIndent',['文本之前（磅）','Before text (pt)'],0,-1584),num('rightIndent',['文本之后（磅）','After text (pt)'],0,-1584),
      {key:'special',title:['特殊缩进','Special indent'],value:special,options:opt(['none','无','None'],['firstLineIndent','首行','First line'],['hangingIndent','悬挂','Hanging'])},
      {...unit('amount',['缩进量','Amount'],special==='none' ? 2 : amount??read(special)),disabled:d=>d.special==='none'},
      {key:'indentUnit',title:['缩进单位','Indent unit'],value:special==='none'||typeof amount==='number'?'chars':'pt',options:opt(['chars','字符','Characters'],['pt','磅','Points'])},
      flag('bidi',['从右向左','Right to left'],read('bidi',false)),
      flag('adjustRightIndent',['根据网格自动调整右缩进','Adjust right indent for grid'],read('adjustRightIndent',true)),
      flag('snapToGrid',['如果定义了文档网格，则与网格对齐','Snap to grid'],read('snapToGrid',true)),
      unit('spaceBefore',['段前','Before'],read('spaceBeforeLines')??read('spaceBefore',0)),
      unit('spaceAfter',['段后','After'],read('spaceAfterLines')??read('spaceAfter',0)),
      ...(['spaceBefore','spaceAfter'] as const).map((key):Field=>({key:key+'Unit',title:key==='spaceBefore'?['段前单位','Before unit']:['段后单位','After unit'],value:typeof read(key+'Lines')==='number'?'lines':'pt',
        options:opt(['pt','磅','Points'],['lines','行','Lines'])})),
      {key:'lineRule',title:['行距规则','Line rule'],value:initialRule,options:opt(['single','单倍行距','Single'],
        ['oneAndHalf','1.5 倍行距','1.5 lines'],['double','2 倍行距','Double'],['atLeast','最小值（磅）','At least (pt)'],
        ['exact','固定值（磅）','Exact (pt)'],['auto','多倍行距','Multiple']),
        link:d=>({lineSpacing:String(multiples[d.lineRule!]??d.lineSpacing)})},
      {...num('lineSpacing',['行距值','Line spacing'],1,.05),value:typeof spacing==='number'?Number(spacing.toFixed(2)):spacing,
        disabled:d=>!!multiples[d.lineRule!]},
    ];
    const stops = records(read('tabStops'));
    const entries = stops.concat([{},{}]);
    const tabs:Field[] = entries.flatMap((stop,index) => [
      unit('tab'+index,[`制表位 ${index+1}（磅）`,`Tab ${index+1} (pt)`],stop.position ?? 0),
      {key:'align'+index,title:['对齐','Align'] as Caption,value:stop.alignment??'left',options:opt(['left','左','Left'],['center','中','Center'],['right','右','Right'],['decimal','小数点','Decimal'],['bar','竖线','Bar'])},
      {key:'leader'+index,title:['前导符','Leader'] as Caption,value:stop.leader??'none',options:opt(['none','无','None'],['dot','点线','Dots'],['hyphen','短线','Dash'],['underscore','下划线','Line'])},
      ...(index < stops.length ? [flag('delete'+index,['删除此制表位','Delete tab stop'],false)] : []),
    ]);
    openWordSettings(tools,anchor,title,[
      {name:['缩进和间距','Indents and spacing'],fields},
      {name:['换行和分页','Line and page breaks'],fields:[...checks.filter(([key])=>key!=='snapToGrid').map(([key,name])=>({...flag(key,name,read(key,defaults.has(key))),explicit:props.every(p=>p[key]===undefined)})),
        {key:'textAlignment',title:['文本基线','Text alignment'],value:read('textAlignment','auto'),options:opt(['auto','自动','Auto'],
          ['top','顶端','Top'],['center','居中','Center'],['baseline','基线','Baseline'],['bottom','底端','Bottom'])}]},
      {name:['制表位','Tabs'],fields:tabs,footer:true},
    ],(d,dirty)=>{
      const result:Fields = {};
      for (const key of ['alignment','lineRule','textAlignment']) if (dirty.has(key)) result[key] = d[key];
      for (const key of ['leftIndent','rightIndent','outlineLevel']) if (dirty.has(key)) result[key] = Number(d[key]);
      for (const key of [...checks.map(item=>item[0]),'bidi','adjustRightIndent']) if (dirty.has(key)) result[key] = d[key]==='true';
      if (dirty.has('lineSpacing') || dirty.has('lineRule')) {
        result.lineRule = multiples[d.lineRule!]?'auto':d.lineRule || 'auto';
        result.lineSpacing = Number(d.lineSpacing);
        if (!result.lineSpacing) throw new Error(tools.label(['请指定行距','Specify line spacing']));
      }
      for (const k of ['spaceBefore','spaceAfter']) if (dirty.has(k) || dirty.has(k+'Unit')) {
        if (!d[k]) throw new Error(tools.label(['请指定段间距','Specify paragraph spacing']));
        const lines=d[k+'Unit']==='lines';
        result[k] = Number(d[k]) * (lines?lineHeight(d.lineRule,Number(d.lineSpacing)||1):1);
        result[k+'Lines']=lines?Number(d[k]):null;
      }
      if (['special','indentUnit','amount'].some(key=>dirty.has(key))) {
        if (d.special==='none') { result.firstLineIndent = null; result.hangingIndent = null }
        else {
          if (!d.amount) throw new Error(tools.label(['请指定缩进量','Enter an indent']));
          const characters=d.indentUnit==='chars';
          result[d.special!] = Number(d.amount)*(characters?size:1);
          result[d.special==='firstLineIndent'?'firstLineChars':'hangingChars']=characters?Number(d.amount):null;
        }
      }
      if (tabs.some(f=>dirty.has(f.key))) result.tabStops = entries.flatMap((_,i) => {
        const position = Number(d['tab'+i]);
        return d['delete'+i] === 'true' || !position ? [] : [{position,alignment:d['align'+i],leader:d['leader'+i]}];
      });
      if (Object.keys(result).length) return apply(result);
    },(node,d)=>{
      node.textContent = stringValue(first?.text).slice(0,120) || tools.label(['示例段落','Sample paragraph']);
      node.style.paddingLeft = Math.min(100,12+numeric(Number(d.leftIndent)))+'px';
      node.style.textIndent = d.special==='none'?'0':Number(d.amount)*(d.special==='hangingIndent'?-1:1)+(d.indentUnit==='chars'?'em':'pt');
      node.style.paddingRight = Math.min(100,12+numeric(Number(d.rightIndent)))+'px';
      node.style.textAlign = d.alignment ?? '';
      node.style.direction = d.bidi==='true'?'rtl':'ltr';
      const multiple = d.lineRule==='auto'||!!multiples[d.lineRule!];
      node.style.lineHeight = d.lineSpacing + (multiple?'':'pt');
      const unit=node.closest('form')?.querySelector<HTMLInputElement>('[name=lineSpacing]');
      if (unit) {
        const caption=tools.label(multiple?['行距倍数','Multiple']:['行距（磅）','Line spacing (pt)']);
        unit.min=multiple?'0.1':'0.05';
        unit.max=multiple?'100':'1584';
        unit.setAttribute('aria-label',caption);
        const label=unit.previousElementSibling;
        if (label) label.textContent=caption;
      }
      for(const [k,side] of [['spaceBefore','paddingTop'],['spaceAfter','paddingBottom']] as const) {
        const raw=Number(d[k])*(d[k+'Unit']==='lines'?lineHeight(d.lineRule,Number(d.lineSpacing)||1):1);
        node.style[side]=Math.min(42,8+raw)+'pt';
      }
      const rules=checks.slice(0,4).filter(([key])=>d[key]==='true').map(([,name])=>tools.label(name));
      if (rules.length) {
        const badge=document.createElement('small');
        badge.className='word-paragraph-rules';
        badge.textContent=rules.join(' · ');
        node.prepend(badge);
      }
    },view.holdWordColorTarget?.());
  },paragraphs.length>0);
}
