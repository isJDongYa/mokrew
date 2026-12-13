import { sheetRange } from '@mokrew/document/sheet-layout';
import { xlsxFormulaReferences } from '@mokrew/document/xlsx/formula-entry';
import { XLSX_FORMULA_FUNCTION_CATALOG, tokenizeXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { caretBounds } from './sheet-formula-completion.js';
import { names } from './sheet-function-wizard.js';
import { button, element } from './dom.js';
import { readR1C1Formula, r1c1FormulaReferences } from './sheet-reference-notation.js';

type FormulaReference = { reference: string; scope?: {sheet?:string;sheetEnd?:string;workbook?:string} };
type Range = NonNullable<ReturnType<typeof sheetRange>>;
export type FormulaMark = { index: number; area: Range; start: number; end: number };
type Address = { row: number; column: number };
type Token = { type: string; value: string; start: number };
type Signature = readonly string[];
const signatures: Record<string,Signature> = {
  ABS:['number'], AND:['logical1','[logical2]', '…'], AVERAGE:['number1','[number2]','…'],
  AVERAGEIF:['range','criteria','[average_range]'], AVERAGEIFS:['average_range','criteria_range1','criteria1','…'],
  CHOOSE:['index_num','value1','[value2]','…'], CONCAT:['text1','[text2]','…'],
  COUNT:['value1','[value2]','…'], COUNTA:['value1','[value2]','…'], COUNTIF:['range','criteria'],
  COUNTIFS:['criteria_range1','criteria1','…'],
  CUBEKPIMEMBER:['connection','kpi_name','kpi_property','[caption]'],
  CUBEMEMBER:['connection','member_expression','[caption]'], CUBEMEMBERPROPERTY:['connection','member_expression','property'],
  CUBERANKEDMEMBER:['connection','set_expression','rank','[caption]'],
  CUBESET:['connection','set_expression','[caption]','[sort_order]','[sort_by]'], CUBESETCOUNT:['set'],
  CUBEVALUE:['connection','[member_expression1]','…'], DATE:['year','month','day'], EXACT:['text1','text2'],
  FIND:['find_text','within_text','[start_num]'], IF:['logical_test','value_if_true','[value_if_false]'],
  IFERROR:['value','value_if_error'], IFNA:['value','value_if_na'], IFS:['logical_test1','value_if_true1','…'],
  HLOOKUP:['lookup_value','table_array','row_index_num','[range_lookup]'],
  INDEX:['array','row_num','[column_num]'], INT:['number'], LEFT:['text','[num_chars]'], LEN:['text'],
  LOWER:['text'], MAX:['number1','[number2]','…'], MATCH:['lookup_value','lookup_array','[match_type]'],
  MID:['text','start_num','num_chars'], MIN:['number1','[number2]','…'], MOD:['number','divisor'], NOT:['logical'],
  OR:['logical1','[logical2]','…'], POWER:['number','power'], RANDBETWEEN:['bottom','top'],
  REPLACE:['old_text','start_num','num_chars','new_text'], RIGHT:['text','[num_chars]'],
  ROUND:['number','num_digits'], ROUNDDOWN:['number','num_digits'], ROUNDUP:['number','num_digits'],
  SEARCH:['find_text','within_text','[start_num]'], SQRT:['number'], SUBSTITUTE:['text','old_text','new_text','[instance_num]'],
  SUM:['number1','[number2]','…'], SUMIF:['range','criteria','[sum_range]'], SUMIFS:['sum_range','criteria_range1','criteria1','…'],
  SWITCH:['expression','value1','result1','[default]','…'], TEXT:['value','format_text'],
  TEXTJOIN:['delimiter','ignore_empty','text1','[text2]','…'], TIME:['hour','minute','second'], TRIM:['text'],
  TYPE:['value'], UPPER:['text'], VLOOKUP:['lookup_value','table_array','col_index_num','[range_lookup]'],
  XLOOKUP:['lookup_value','lookup_array','return_array','[if_not_found]','[match_mode]','[search_mode]'],
};
const fallback = new Map<string,{minimumArguments:number; maximumArguments:number;summary:string}>(XLSX_FORMULA_FUNCTION_CATALOG.map(item=>[
  item.name,{summary:item.summary,minimumArguments:item.minimumArguments, maximumArguments:item.maximumArguments},
]));

function currentFunction(value: string, caret: number) {
  if (!value.startsWith('=')) return;
  let tokens: readonly Token[];
  try { tokens = tokenizeXlsxFormula(value.slice(0,caret)) }
  catch (error) {
    if (!(error instanceof Error) || !('offset' in error) || typeof error.offset !== 'number' || error.offset <= 1) return;
    try { tokens = tokenizeXlsxFormula(value.slice(0,error.offset)) } catch { return }
  }
  const stack: ({ name: string; argument: number } | undefined)[] = [];
  let before: Token | undefined;
  for (const token of tokens) {
    if (token.type === 'operator') {
      if (token.value === '(') stack.push(before?.type === 'identifier'
        ? {name:before.value.replace(/^_xlfn\./iu,'').toUpperCase(),argument:0} : undefined);
      else if (token.value === '{') stack.push(undefined);
      else if (token.value === ')' || token.value === '}') stack.pop();
      else if (token.value === ',' && stack.at(-1)) stack.at(-1)!.argument++;
    }
    before = token;
  }
  return stack.findLast(frame=>Boolean(frame));
}

export function sheetFormulaAssist(formula: HTMLElement, input: HTMLTextAreaElement, signal: AbortSignal, useR1C1: boolean, zh:boolean) {
  const mirror = element('div','worksheet-formula-reference-text');
  mirror.setAttribute('aria-hidden','true');
  const line = element('span');
  mirror.append(line);
  const tip = element('div','worksheet-formula-arguments');
  tip.setAttribute('role','status');
  const more=element('div','worksheet-function-description');
  more.hidden=true;
  const toggle=button(zh?'函数说明':'Function help',()=>{
    more.hidden=!more.hidden;
    toggle.setAttribute('aria-expanded',String(!more.hidden));
    position();
  },'circle-help');
  toggle.onpointerdown=event=>event.preventDefault();
  tip.hidden = mirror.hidden = true;
  function dismiss() {
    if (more.hidden||tip.hidden) return false;
    more.hidden=true;
    toggle.setAttribute('aria-expanded','false');
    return true;
  }
  function position() {
    if (tip.hidden) return;
    const active=document.activeElement;
    const editor=active instanceof HTMLTextAreaElement?active:input;
    const rect=caretBounds(editor,editor.selectionStart)??editor.getBoundingClientRect();
    const owner=formula.getBoundingClientRect();
    const x=Math.max(6,Math.min(rect.x,innerWidth-tip.offsetWidth-6));
    const y=rect.bottom+tip.offsetHeight+16>innerHeight?rect.top-tip.offsetHeight-10:rect.bottom+10;
    tip.style.insetInlineStart=x-owner.left+'px';
    tip.style.insetBlockStart=Math.max(0,y)-owner.top+'px';
  }
  input.before(mirror,tip);
  formula.classList.add('worksheet-formula-assisted');
  const place = () => {
    const left = input.offsetLeft, width = input.clientWidth;
    mirror.style.insetInlineStart = tip.style.insetInlineStart = left+'px';
    mirror.style.inlineSize = width+'px';
    mirror.style.insetBlockStart = input.offsetTop+'px';
    mirror.style.blockSize = input.clientHeight+'px';
    line.style.transform = 'translate('+(-input.scrollLeft)+'px, '+(-input.scrollTop)+'px)';
  };
  const resize = new ResizeObserver(place);
  resize.observe(input);
  signal.addEventListener('abort',()=>resize.disconnect(),{once:true});
  input.addEventListener('scroll',place);
  let previous = '';
  let currentTooltip = '';
  let marks: FormulaMark[] = [];
  function color(value: string, activeSheet: string | undefined, origin: Address, sourceSheet: string | undefined): FormulaMark[] {
    const tokens = useR1C1 ? r1c1FormulaReferences(value,origin) : xlsxFormulaReferences(value);
    if (!tokens.length) return [];
    const ids = new Map<string,number>();
    const regions: FormulaMark[] = [];
    let offset = 0;
    const result: Node[] = [];
    for (const token of tokens) {
      const identity = referenceKey(token,sourceSheet);
      const index = ids.get(identity) ?? ids.size;
      ids.set(identity,index);
      if (token.start > offset) result.push(document.createTextNode(value.slice(offset,token.start)));
      const style = element('span','',value.slice(token.start,token.end));
      style.dataset.sheetReferenceColor = String(index % 8);
      result.push(style);
      offset = token.end;
      const region = sheetRange(token.reference.replaceAll('$',''));
      if (region && !token.scope?.workbook && !token.scope?.sheetEnd
          && (token.scope?.sheet ?? sourceSheet)?.toLocaleLowerCase()===activeSheet?.toLocaleLowerCase()) {
        regions.push({index:index%8,area:region,start:token.start,end:token.end});
      }
    }
    if (offset < value.length) result.push(document.createTextNode(value.slice(offset)));
    line.replaceChildren(...result);
    return regions;
  }
  function update(enabled: boolean, sheet: string | undefined, origin: Address, sourceSheet = sheet): FormulaMark[] {
    const value = input.value;
    const markedFormula = enabled && value.startsWith('=');
    const current = markedFormula ? JSON.stringify([value,sheet,sourceSheet,origin.row,origin.column]) : '';
    if (current !== previous) {
      previous = current;
      marks = markedFormula ? color(value,sheet,origin,sourceSheet) : [];
      const marked = markedFormula && Boolean(line.textContent) && line.textContent === value;
      mirror.hidden = !marked;
      input.classList.toggle('worksheet-formula-marked',marked);
      if (!marked) line.replaceChildren();
    }
    place();
    const caret = input.selectionStart ?? value.length;
    const prefix = useR1C1 ? readR1C1Formula(value.slice(0,caret),origin) : value.slice(0,caret);
    const activeEditor=document.activeElement;
    const stack = markedFormula && (activeEditor===input||activeEditor?.classList.contains('worksheet-cell-input')) && currentFunction(prefix,prefix.length);
    const data = stack && fallback.get(stack.name);
    const parameters = stack ? signatures[stack.name] ?? fallbackParameters(data || undefined) : undefined;
    tip.hidden = !stack || !parameters;
    const active = stack && parameters ? Math.min(stack.argument,parameters.length-1) : -1;
    const nextTooltip = stack && parameters ? stack.name+'#'+active : '';
    if (stack && parameters && nextTooltip !== currentTooltip) {
      const parts = parameters.flatMap((name,index)=>{
        const parameter = element('span','',name);
        parameter.toggleAttribute('data-active-argument',index===active);
        return index ? [document.createTextNode(', '),parameter] : [parameter];
      });
      tip.dataset.functionName=stack.name;
      const localized=zh?names[stack.name]?.[active]:undefined;
      const note=stack.name==='SUMIF'?(zh?'按条件求和。条件区域与求和区域应等长。示例 =SUMIF(D4:D7,"Pending",C4:C7)':
        'Sum matching values. Use equal-sized ranges. Example =SUMIF(D4:D7,"Pending",C4:C7)'):data?data.summary:'';
      more.textContent=(localized??parameters[active])+' · '+note;
      tip.replaceChildren(element('strong','',stack.name),document.createTextNode('('),...parts,document.createTextNode(')'),
        element('b','',localized?' · '+localized:''),toggle,more);
    }
    if (tip.hidden) { more.hidden=true;toggle.setAttribute('aria-expanded','false') }
    position();
    currentTooltip = nextTooltip;
    return marks;
  }
  return { update,dismiss };
}

function referenceKey(token: FormulaReference, sheet: string | undefined): string {
  return [token.scope?.workbook,token.scope?.sheet ?? sheet,token.scope?.sheetEnd,token.reference.replaceAll('$','')]
    .map(value=>value?.toLocaleLowerCase() ?? '').join('!');
}

function fallbackParameters(data: {minimumArguments:number; maximumArguments:number} | undefined): Signature | undefined {
  if (!data) return;
  const count = Math.min(data.maximumArguments,4);
  const names = Array.from({length:count},(_,index)=>index<data.minimumArguments ? 'value'+(index+1) : '[value'+(index+1)+']');
  return data.maximumArguments>count ? [...names,'…'] : names;
}
