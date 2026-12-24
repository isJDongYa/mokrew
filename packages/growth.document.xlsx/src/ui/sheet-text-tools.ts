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
import type { SingleEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { sheetAddress, sheetColumn, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import { diagnoseXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

const partial = [['removeFirst','删除开头文本','Delete first characters'],['removeMid','删除中间文本','Delete middle characters'],
  ['removeLast','删除结尾文本','Delete last characters']] as const;
const groups = {
  partial,
  selective: [['clearDigits','清除数字','Clear digits'],['clearNonDigits','清除非数字','Clear non-digits'],
    ['clearHan','清除中文','Clear Chinese'],['clearNonHan','清除非中文','Clear non-Chinese'],['clearLetters','清除字母','Clear letters']],
  special: [['clearSpaces','清除空格','Clear spaces'],['clearLines','清除换行符','Clear line breaks'],
    ['clearQuotes','清除单引号','Clear apostrophes'],['clearHidden','清除不可见字符','Clear invisible characters']],
  insert: [['prefix','插入文本到开头','Insert at start'],['insert','插入文本到中间','Insert within text'],['suffix','插入文本到结尾','Insert at end']],
  clean: [['trimStart','删除开头空格','Remove leading spaces'],['trim','删除所有空格','Remove spaces'],['trimEnd','删除末尾空格','Remove trailing spaces'],
    ...partial,
    ['clearZero','清空 0 值','Clear numeric zeros'],['clearOther','清空非数字','Clear non-numbers']],
  changeCase: [['upper','全部大写','Uppercase'],['lower','全部小写','Lowercase'],['title','单词首字母大写','Title case'],
    ['sentence','句首字母大写','Sentence case'],['flip','大小写反转','Swap case']],
  punctuation: [['zh','英文标点转中文标点','Chinese punctuation'],['en','中文标点转英文标点','English punctuation']],
  convert: [['round','四舍五入','Round numbers'],['script','字符上下标','Superscript and subscript'],['formula','文本转公式','Convert text to formulas'],
    ['literal','公式转文本','Convert formulas to text'],['value','仅保留数值','Freeze numeric results']],
  extract: [['keep','保留内容','Keep characters'],['strip','去除内容','Remove characters'],['left','截取开头文本','Extract first characters'],
    ['mid','截取中间文本','Extract middle characters'],['right','截取结尾文本','Extract last characters']],
} as const;
type Kind = typeof groups[keyof typeof groups][number][0];
type Settings = { text:string; count:number; start:number; backwards:boolean; categories:string[];
  mode:string; vertical:string; scripts:Record<string,string>; destination:string };
type Row = { ref:string; before:string; type:string; after:string; commands:SingleEdit[]; note?:string; removed?:number };
const categories = [['digits','数字','Digits'],['han','中文','Chinese'],['latin','英文','English'],['symbol','符号','Symbols'],['space','空格','Spaces']] as const;
const segmenter = new Intl.Segmenter(undefined,{granularity:'grapheme'});
const characters = (text:string) => Array.from(segmenter.segment(text), s => s.segment);
const category = (c:string) => /^\p{Nd}/u.test(c) ? 'digits' : /^\p{Script=Han}/u.test(c) ? 'han'
  : /^\p{Script=Latin}/u.test(c) ? 'latin' : /^\s/u.test(c) ? 'space' : 'symbol';
const punctuation = [...',.!?;:()[]<>'];
const wide = [...'，。！？；：（）【】《》'];
const inGroup = (group:keyof typeof groups, kind:Kind) => groups[group].some(c => c[0] === kind);

function portion(n:number, op:Kind, p:Settings) {
  const fromEnd = op==='right'||op==='removeLast'||op==='script'||(['mid','removeMid'].includes(op)&&p.backwards);
  const offset = op==='mid'||op==='removeMid' ? p.start-1 : 0;
  const start = fromEnd ? Math.max(0,n-offset-p.count) : offset;
  return { start, end:fromEnd ? n-offset : Math.min(n,start+p.count), outside:offset>=n };
}
// Keep original UTF-16 offsets so removing a grapheme never changes the formatting of its neighbours.
function clearText(op:Kind,text:string,p:Settings,rich:Fields) {
  const parts=Array.from(segmenter.segment(text));
  const {start,end,outside}=portion(parts.length,op,p);
  if(inGroup('partial',op)&&outside)return;
  const dropped=new Set<number>();
  parts.forEach(({segment,index},i)=>{
    const kind=category(segment);
    const remove=op==='clearDigits'?kind==='digits':op==='clearNonDigits'?kind!=='digits':
      op==='clearHan'?kind==='han':op==='clearNonHan'?kind!=='han':op==='clearLetters'?kind==='latin':
      op==='clearSpaces'?/^\p{Zs}/u.test(segment):op==='clearLines'?/^[\r\n\u2028\u2029]/u.test(segment):
      op==='clearQuotes'?/^['＇]/u.test(segment):op==='clearHidden'?/^[\p{Cc}\p{Cf}]+$/u.test(segment):
      i>=start&&i<end;
    if(remove)for(let j=0;j<segment.length;j++)dropped.add(index+j);
  });
  const keep=(value:string,offset:number)=>value.split('').filter((_,i)=>!dropped.has(i+offset)).join('');
  const result=keep(text,0);
  let offset=0;
  const runs=records(rich.runs).flatMap(run=>{
    const value=stringValue(run.text),next=keep(value,offset);
    offset+=value.length;
    return next?[{...run,text:next,preserveSpace:true}]:[];
  });
  return {result,item:runs.length?{kind:'rich' as const,text:result,runs}:undefined};
}
function transform(op:Kind, text:string, p:Settings):string|undefined {
  switch (op) {
    case 'upper': return text.toUpperCase();
    case 'lower': return text.toLowerCase();
    case 'title': return text.toLowerCase().replace(/(^|[^\p{L}\p{M}])\p{L}/gu, c=>c.toUpperCase());
    case 'sentence': return text.toLowerCase().replace(/(^|[.?!。？！])([^\p{L}]*)(\p{L})/gu, c=>c.toUpperCase());
    case 'flip': return [...text].map(c=>c===c.toUpperCase()?c.toLowerCase():c.toUpperCase()).join('');
    case 'zh': case 'en': {
      const [from,to] = op==='zh' ? [punctuation,wide] : [wide,punctuation];
      return [...text].map(c=>to[from.indexOf(c)]??c).join('');
    }
    case 'trimStart': return text.trimStart();
    case 'trimEnd': return text.trimEnd();
    case 'trim': return text.replace(/\s+/gu,'');
    case 'prefix': return p.text+text;
    case 'suffix': return text+p.text;
    case 'keep': case 'strip': {
      const match = p.mode==='number' ? /[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?/gu
        : p.mode==='math' ? /(?:\d+(?:\.\d+)?)(?:\s*[+*/^%-]\s*\d+(?:\.\d+)?)+/gu : undefined;
      if (match) return op==='keep' ? (text.match(match)??[]).join(' ') : text.replace(match,'');
      return characters(text).filter(c=>p.categories.includes(category(c))===(op==='keep')).join('');
    }
    default: {
      const parts = characters(text);
      if (op==='insert') {
        if (p.start>parts.length) return;
        parts.splice(p.backwards ? parts.length-p.start : p.start,0,p.text);
        return parts.join('');
      }
      const {start,end,outside}=portion(parts.length,op,p);
      if (outside) return;
      return parts.slice(start,end).join('');
    }
  }
}
function scripted(content:Fields, text:string, p:Settings) {
  const chars=characters(text);
  const {start}=portion(chars.length,'script',p);
  const runs:{text:string;properties:Fields;preserveSpace:boolean}[]=[];
  const original=records(content.runs);
  let offset=0,index=0,edge=stringValue(original[0]?.text).length;
  let changed=false;
  for (const [i,c] of chars.entries()) {
    while (index+1<original.length && offset>=edge) edge+=stringValue(original[++index]?.text).length;
    offset+=c.length;
    const properties={...object(original[index]?.properties)};
    const next=p.mode==='all'?'baseline':p.mode==='category'?p.scripts[category(c)]:i>=start?p.vertical:undefined;
    if (next && next!==(properties.verticalAlignment??'baseline')) {
      changed=true;
      if (next==='baseline') delete properties.verticalAlignment;
      else properties.verticalAlignment=next;
    }
    const previous=runs.at(-1);
    if (previous && JSON.stringify(previous.properties)===JSON.stringify(properties)) previous.text+=c;
    else runs.push({text:c,properties,preserveSpace:true});
  }
  return changed ? {kind:'rich' as const,text,runs} : undefined;
}
function rounded(n:number, digits:number) {
  // Decimal exponent shifts avoid rounding 1.005 to 1.00 through binary multiplication.
  const shift=(v:number, by:number)=>{
    const [a,b='0']=String(v).split('e');
    return Number(a+'e'+(Number(b)+by));
  };
  const positive=shift(Math.abs(n),digits);
  return Number.isFinite(positive) ? Math.sign(n)*shift(Math.round(positive),-digits) : n;
}
type Label=(zh:string,en:string)=>string;
export function planTextEdits(op:Kind, p:Settings, sheet:string, cells:Fields[], label:Label):Row[] {
  const destination = p.destination ? sheetAddress(p.destination) : undefined;
  if (p.destination && !destination) throw new Error(label('目标位置无效','Invalid destination'));
  if (inGroup('insert',op) && !p.text) throw new Error(label('请输入要插入的文字','Enter text to insert'));
  if ((op==='strip'||op==='keep') && p.mode==='category' && !p.categories.length)
    throw new Error(label('请至少选择一种字符','Select at least one character type'));
  if (!Number.isInteger(p.start) || p.start<1 || !Number.isInteger(p.count) || p.count<(op==='round'?0:1) || p.count>(op==='round'?15:32767))
    throw new Error(label('请输入有效的整数范围','Enter a valid whole number'));
  const first=itemAt(cells, 0);
  return cells.map(cell=>{
    const ref=sheetColumn(Number(cell.column))+cell.row;
    const target=destination?{row:destination.row+Number(cell.row)-Number(first.row),column:destination.column+Number(cell.column)-Number(first.column)}:undefined;
    if (target && (target.row>sheetLimits.rows||target.column>sheetLimits.columns)) throw new RangeError(label('目标超出工作表','Destination outside worksheet'));
    const address=target ? sheetColumn(target.column)+target.row : ref;
    const content=object(cell.content), rich=object(content.value);
    const formula=stringValue(cell.formula);
    const text=stringValue(rich.text??content.value);
    const isNumber=content.kind==='number', isText=content.kind==='inlineString'||content.kind==='formulaString';
    const type=formula?label('公式','Formula'):content.kind==='blank'?label('空白','Blank'):isNumber?label('数值','Number'):
      isText?label('文本','Text'):content.kind==='error'?label('错误','Error'):label('其他','Other');
    const before=formula?'='+formula:text;
    const row:Row={ref,before,type,after:before,commands:[]};
    const write=(value:string|number|null)=>{
      row.commands.push({kind:'sheet.setCell',sheet,cell:address,value});
      row.after=stringValue(value);
    };
    if (formula) {
      if (op==='literal') write(formula);
      if (op==='value' && !cell.unavailable && isNumber && typeof content.value==='number') write(content.value);
      return row;
    }
    if (cell.unavailable || cell.formulaKind || content.kind==='blank') return row;
    if (inGroup('selective',op)||inGroup('special',op)||inGroup('partial',op)) {
      if (op==='clearQuotes' && object(cell.style).quotePrefix===true) {
        row.before="'"+before;
        row.commands.push({kind:'sheet.setRangeStyle',sheetId:sheet,range:ref,style:{quotePrefix:false}});
      }
      if (isNumber && (op==='clearDigits'||op==='clearNonHan')) write(null);
      if (!isText || !text) return row;
      const next=clearText(op,text,p,rich);
      if (!next) row.note=label('位置越界，已跳过','Out of range, skipped');
      else if (next.result!==text) {
        if(records(rich.phoneticRuns).length) return {...row,commands:[],note:label('保留注音','Phonetics preserved')};
        if(next.item) {
          row.commands.push({kind:'sheet.setSharedString',sheetId:sheet,cell:ref,item:next.item});
          row.after=next.result;
        }else write(next.result||null);
      }
    } else if (op==='clearZero' || op==='clearOther') {
      if (op==='clearZero'?isNumber && content.value===0:!isNumber) write(null);
    } else if (op==='round' && isNumber) {
      const value=rounded(Number(content.value),p.count);
      if (value!==content.value) write(value);
      row.after=value.toFixed(p.count);
      const numberFormat=p.count?'0.'+'0'.repeat(p.count):'0';
      if (object(cell.style).numberFormat!==numberFormat)
        row.commands.push({kind:'sheet.setRangeStyle',sheetId:sheet,range:ref,style:{numberFormat}});
    } else if (isText && text) {
      if (op==='formula') {
        const expression=text.trim().replace(/^=/u,'');
        if (!expression||!diagnoseXlsxFormula(expression).valid) throw new Error(ref+' · '+label('无效的公式','Invalid formula'));
        row.after='='+expression;
        row.commands.push({kind:'sheet.setCell',sheet,cell:address,value:null,formula:{kind:'normal',text:expression}});
      } else if (op==='script') {
        if (records(rich.phoneticRuns).length) return {...row,note:label('保留注音','Phonetics preserved')};
        const item=scripted(rich,text,p);
        if (item) row.commands.push({kind:'sheet.setSharedString',sheetId:sheet,cell:ref,item});
      } else if (!['literal','value','round'].includes(op)) {
        const result=transform(op,text,p);
        if (result===undefined) row.note=label('位置越界，已跳过','Out of range, skipped');
        else if (result!==text||destination) {
          if (result.length>32767) throw new Error(ref+' · '+label('超过单元格字符上限','Cell text is too long'));
          write(result || null);
          if (op.startsWith('trim')) row.removed=text.length-result.length;
        }
      }
    }
    return row;
  });
}

export function sheetTextTools(tools:SheetTools,active:()=>SheetSelection,read:(request:Fields)=>Promise<Fields>,batch:(commands:SingleEdit[])=>Promise<void>) {
  const label:Label=(zh,en)=>tools.label([zh,en]);
  async function open(op:Kind, title:string) {
    const selection=active();
    const {sheet,range}=selection;
    const bounds=sheetRange(range);
    if (!bounds || (selection.ranges?.length??1)>1) throw new Error(label('请选择一个连续区域','Select a continuous range'));
    if (selection.writable===false) throw new Error(label('选区不可编辑','Selection is read-only'));
    const snapshot=async (area:string)=>{
      const data=object((await read({view:'foreign-clipboard',sheet,range:area,includeFormulaKind:true})).content);
      const cells=records(data.cells);
      if (!cells.length) throw new Error(label('请选择较小的连续区域','Select a smaller range'));
      return cells;
    };
    const verify=()=>{
      const now=active();
      if(now.sheet!==sheet||now.range!==range||now.cell!==selection.cell||(now.ranges?.length??1)>1)
        throw new Error(label('选区已更改，请重新预览','Selection changed. Preview again.'));
    };
    const cells=await snapshot(range);
    verify();
    const panel=element('form','menu form-popover sheet-text-dialog');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',title);
    const top=element('header');
    top.append(element('strong','',title),element('span','',range));
    const fields=element('div','sheet-text-fields');
    const text=input(label('插入文本内容','Text to insert'));
    const count=input(label(op==='round'?'保留小数位数':'字符个数',op==='round'?'Decimal places':'Characters'),op==='round'?'2':'1','number');
    count.min=op==='round'?'0':'1'; count.max=op==='round'?'15':'32767';
    const start=input(label(op==='insert'?'第几个字符':'起始位置',op==='insert'?'Character position':'Start'),'1','number');
    start.min='1'; start.max='32767';
    const select=(caption:string, options:string[][])=>{
      const el=element('select');
      el.setAttribute('aria-label',caption);
      for (const [value,zh,en] of options) if(zh!==undefined && en!==undefined)el.append(new Option(label(zh,en),value));
      fields.append(field(caption,el));
      return el;
    };
    const add=(el:HTMLInputElement)=>fields.append(field(el.placeholder,el));
    if (inGroup('insert',op)) add(text);
    const direction=['insert','mid','removeMid'].includes(op) ? select(label('计数方向','Direction'),op==='insert'?
      [['left','从左数，在该字符后','From left, insert after'],['right','从右数，在该字符前','From right, insert before']]:
      [['left','从左向右','From left'],['right','从右向左','From right']]):undefined;
    if (direction) add(start);
    if (['left','mid','right','removeFirst','removeMid','removeLast','round'].includes(op)) add(count);
    const checkboxes:HTMLInputElement[]=[];
    const scripts:Record<string,HTMLSelectElement>={};
    let mode:HTMLSelectElement|undefined,vertical:HTMLSelectElement|undefined;
    const destination=input(label('目标起始单元格','First destination cell'));
    if (op==='keep'||op==='strip') {
      mode=select(label('匹配方式','Match'),[['category','按字符类型','Character type'],['math','提取算式','Arithmetic expression'],['number','提取数值','Numeric value']]);
      const row=element('div','sheet-text-categories');
      for (const [value,zh,en] of categories) {
        const check=input(label(zh,en),value,'checkbox');
        check.checked=value==='digits'; checkboxes.push(check);
        row.append(field(check.placeholder,check));
      }
      fields.append(row);
      const location=select(label('存放位置','Output'),[['source','替换源数据','Replace original'],['target','存放新位置','New location']]);
      add(destination);
      const update=()=>{
        row.hidden=mode?.value!=='category';
        destination.disabled=location.value==='source';
        destination.required=!destination.disabled;
        if(destination.parentElement)destination.parentElement.hidden=destination.disabled;
      };
      mode.onchange=location.onchange=update;
      update();
    }
    if(op==='script'){
      mode=select(label('应用范围','Apply to'),[['tail','最后几个字符','Last characters'],['category','按字符类型','Character type'],['all','取消全部上下标','Reset all']]);
      add(count);
      const options=[['subscript','下标','Subscript'],['baseline','正常','Baseline'],['superscript','上标','Superscript']];
      vertical=select(label('字符位置','Character position'),options);
      for(const [key,zh,en] of categories.slice(0,4)) scripts[key]=select(label(zh,en),[['','不变','Unchanged'],...options]);
      const update=()=>{
        if (!mode || !vertical) return;
        for(const control of [count,vertical]) if(control.parentElement)control.parentElement.hidden=mode.value!=='tail';
        for(const select of Object.values(scripts)) if(select.parentElement)select.parentElement.hidden=mode.value!=='category';
      };
      mode.onchange=update;
      update();
    }
    const table=element('table','sheet-range-preview');
    const preview=element('div','sheet-text-preview');preview.append(table);
    const status=element('div','sheet-text-status');
    status.setAttribute('role','status');
    const actions=element('footer');
    const cancel=element('button','',label('取消','Cancel'));cancel.type='button';
    const ok=element('button','primary-button',label('确定','Apply'));ok.type='submit';
    cancel.onclick=()=>tools.app.popups.closeAll();
    actions.append(cancel,ok);
    panel.append(top,fields,preview,status,actions);
    const failure=(e:unknown)=>{
      status.textContent=e instanceof Error ? e.message : String(e);
      status.dataset.error='true';ok.disabled=true;
    };
    let plan:Row[]=[];
    const redraw=()=>{
      const head=element('tr');
      for(const t of [label('位置','Cell'),label('类型','Type'),label('原内容','Before'),label('预览','After')]) head.append(element('th','',t));
      table.replaceChildren(head);
      status.dataset.error='false';
      try{
        plan=planTextEdits(op,{count:count.valueAsNumber,start:start.valueAsNumber,backwards:direction?.value==='right',
          text:text.value,categories:checkboxes.filter(c=>c.checked).map(c=>c.value),mode:mode?.value??'',
          scripts:Object.fromEntries(Object.entries(scripts).map(([key,control])=>[key,control.value])),
          vertical:vertical?.value??'',destination:destination.disabled?'':destination.value.trim()},sheet,cells,label);
        for(const row of plan){
          const tr=element('tr');
          tr.dataset.changed=String(!!row.commands.length);
          for(const value of [row.ref,row.type,row.before,row.note??row.after]){
            const td=element('td','',value);
            td.title=value;tr.append(td);
          }
          if(op==='script'&&row.commands.length){
            const td=tr.lastElementChild;
            if(!td)return;
            td.replaceChildren();
            const firstEdit=itemAt(row.commands,0);
            if(firstEdit.kind==='sheet.setSharedString'&&firstEdit.item.kind==='rich')for (const run of firstEdit.item.runs) {
              const alignment=object(run.properties).verticalAlignment;
              td.append(element(alignment==='subscript'?'sub':alignment==='superscript'?'sup':'span','',stringValue(run.text)));
            }
          }
          table.append(tr);
        }
        const n=plan.filter(row=>row.commands.length).length;
        const removed=plan.reduce((sum,row)=>sum+(row.removed??0),0);
        const outside=plan.filter(r=>r.note).length;
        status.textContent=label('将修改 '+n+' 个单元格',n+' cells to change')+
          (removed?label('，删除 '+removed+' 个空格',', '+removed+' spaces removed'):'')+
          (outside?label('，跳过 '+outside+' 格',', '+outside+' skipped'):'');
        ok.disabled=!n;
      }catch(e){plan=[];failure(e);}
    };
    panel.oninput=redraw;
    panel.onchange=redraw;
    panel.onsubmit=event=>{
      event.preventDefault();
      if(ok.disabled) return;
      ok.disabled=true;
      const commands=plan.flatMap(row=>row.commands);
      tools.app.act(async()=>{
        try{
          verify();
          if(JSON.stringify(await snapshot(range))!==JSON.stringify(cells))
            throw new Error(label('数据已更改，请重新预览','Data changed. Preview again.'));
          if(!destination.disabled&&destination.value){
            const start=sheetAddress(destination.value);
            if (!start) throw new Error('Invalid worksheet text destination');
            const end=sheetColumn(start.column+bounds.end.column-bounds.start.column)+(start.row+bounds.end.row-bounds.start.row);
            const targets=await snapshot(destination.value.trim()+':'+end);
            const planned=new Set(commands.flatMap(c=>'cell' in c?[c.cell]:[]));
            if(targets.some(c=>planned.has(sheetColumn(Number(c.column))+c.row)&&(c.formula||object(c.content).kind!=='blank')))
              throw new Error(label('目标已有内容，请选择空白区域','Choose an empty destination.'));
          }
          verify();
          if(!panel.isConnected) return;
          await batch(commands);
          if(panel.isConnected)tools.app.popups.closeAll();
        }catch(e){failure(e);}
      });
    };
    redraw();
    tools.app.popups.open({x:Math.max(6,innerWidth/2-235),y:Math.max(6,innerHeight/2-250),width:0,height:0},panel,true,true);
    panel.querySelector<HTMLElement>('input:not(:disabled),select,button.primary-button')?.focus();
  }
  return (group:keyof typeof groups):MenuAction[]=>groups[group].map(([op,zh,en])=>{
    const title=label(zh,en);
    return {label:title,run:()=>tools.app.act(()=>open(op,title))};
  });
}
