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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { functions, functionHint, functionName } from './sheet-function-catalog.js';
import { tokenizeXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import { element, icon } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type FormulaTable = { displayName: string; range: string; columns: {name:string}[] };
type FormulaSheet = { id:string; name:string; tables?: readonly FormulaTable[] };
type FormulaName = { name:string; scope?:string; sheet?:string; start?:string; end?:string };
type FormulaOrigin = { sheetId:string; row:number; column:number };
type FormulaToken = ReturnType<typeof tokenizeXlsxFormula>[number] & {scope?:{sheet?:string;sheetEnd?:string;workbook?:string}};
type Candidate = { name:string; summary:string; kind:'function'|'name'|'table'|'column'; insertion:string; icon:string };
type Prefix = { name:string; start:number; end:number; caret:number; sheet?:string;
  column?: {table?:string; currentRow:boolean} };
const fold = (name:string) => name.toLocaleLowerCase('und');

function formulaPrefix(input: HTMLTextAreaElement): Prefix | undefined {
  const {value,selectionStart:caret,selectionEnd} = input;
  if (caret !== selectionEnd || !value.startsWith('=') || caret <= 1) return;
  try {
    const open = value.lastIndexOf('[',caret-1);
    const part = open<0 ? undefined : value.slice(open+1,caret);
    if (part!==undefined && !/[\[\]\r\n()]/u.test(part)) {
      const before: FormulaToken[] = open>1 ? tokenizeXlsxFormula(value.slice(0,open)).slice(0,-1) : [];
      const table = before.at(-1)?.type==='identifier' && before.at(-1)?.end===open ? before.pop()?.value : undefined;
      const qualifier = before.at(-1);
      if (qualifier?.scope?.workbook || qualifier?.scope?.sheetEnd
        || qualifier && !['operator','sheet'].includes(qualifier.type)) return;
      const rest = /^[^\[\]()\r\n]*\]/u.exec(value.slice(caret))?.[0] ?? '';
      const currentRow = part.startsWith('@');
      return { name:fold(currentRow ? part.slice(1) : part),start:open,end:caret+rest.length,caret,
        ...optionalField('sheet', qualifier?.scope?.sheet),column:{...optionalField('table', table),currentRow} };
    }
    const words: readonly FormulaToken[] = tokenizeXlsxFormula(value.slice(0,caret));
    const token = words.at(-2);
    const before = words.at(-3);
    if (!token || token.type !== 'identifier' && !(token.type==='reference' && /^LOG10$/iu.test(token.value)) || token.end !== caret || before && !['operator','sheet'].includes(before.type)
      || before?.scope?.workbook || before?.scope?.sheetEnd) return;
    // Moving the caret into D|4 or AB|$12 must keep the reference grips
    // usable. The part to the left alone looks like a function prefix.
    const address=/^[A-Z]{1,3}\$?[1-9]\d*(?![\p{L}\p{M}\p{N}_.\\?])/iu.exec(value.slice(token.start))?.[0];
    if (address && token.start+address.length>caret && !/^LOG10$/iu.test(address) && sheetAddress(address)) return;
    const suffix = /^[\p{L}\p{M}\p{N}_.\\?]*/u.exec(value.slice(caret))?.[0] ?? '';
    return {name:fold(token.value),start:token.start,end:caret+suffix.length,caret,...optionalField('sheet', before?.scope?.sheet)};
  } catch { return }
}

export function caretBounds(input: HTMLTextAreaElement, caret: number): DOMRect | undefined {
  const box = input.getBoundingClientRect();
  if (!box.width || !box.height) return;
  const style = getComputedStyle(input);
  const mirror = element('div');
  const marker = element('span','','\u200b');
  Object.assign(mirror.style,{position:'fixed',inset:'0 auto auto 0',visibility:'hidden',pointerEvents:'none',
    boxSizing:'border-box',width:input.clientWidth+'px',padding:style.padding,font:style.font,lineHeight:style.lineHeight,
    letterSpacing:style.letterSpacing,direction:style.direction,textAlign:style.textAlign,
    whiteSpace:input.wrap==='off'?'pre':'pre-wrap',overflowWrap:'break-word'});
  mirror.append(input.value.slice(0,caret),marker,input.value.slice(caret));
  document.body.append(mirror);
  const from = mirror.getBoundingClientRect();
  const point = marker.getBoundingClientRect();
  mirror.remove();
  const sx = box.width/Math.max(1,input.offsetWidth), sy = box.height/Math.max(1,input.offsetHeight);
  const x = Math.max(box.left,Math.min(box.right,box.left+(input.clientLeft+point.left-from.left-input.scrollLeft)*sx));
  const y = Math.max(box.top,Math.min(box.bottom,box.top+(input.clientTop+point.top-from.top-input.scrollTop)*sy));
  return new DOMRect(x,y,1,Math.min(point.height*sy,box.bottom-y));
}

export function createSheetFormulaCompletion(app: Workbench, signal: AbortSignal, sheets: readonly FormulaSheet[], names: readonly FormulaName[]) {
  const local = (zh:string,en:string) => app.language.startsWith('zh') ? zh : en;
  const panel = element('div','menu worksheet-function-candidates');
  panel.id = 'worksheet-functions-'+crypto.randomUUID();
  panel.setAttribute('role','listbox');
  panel.setAttribute('aria-label',local('工作表公式候选','Worksheet formula suggestions'));
  const choices=element('div','worksheet-candidate-list');
  choices.setAttribute('role','presentation');
  const detail=element('div','worksheet-candidate-hint');
  detail.setAttribute('aria-hidden','true');
  panel.append(choices,detail);
  const tables = sheets.flatMap(sheet=>(sheet.tables ?? []).map(table=>({sheet,table})));
  let input: HTMLTextAreaElement | undefined;
  let prefix: Prefix | undefined;
  let matches: readonly Candidate[] = [];
  let index = 0;
  let dismiss: (()=>void) | undefined;
  let key = '';
  let dismissed = '';

  function candidates(word: Prefix, origin: FormulaOrigin): Candidate[] {
    const originSheet = sheets.find(sheet=>sheet.id===origin.sheetId);
    const qualifier = word.sheet;
    const scope = qualifier===undefined ? originSheet : sheets.find(sheet=>fold(sheet.name)===fold(qualifier));
    if (!scope) return [];
    if (word.column) {
      const selector = word.column;
      const requestedTable = selector.table;
      const found = requestedTable ? tables.find(({table})=>fold(table.displayName)===fold(requestedTable))
        : tables.find(({sheet,table})=>{
          const range = sheetRange(table.range);
          return sheet.id===origin.sheetId && range && origin.row>=range.start.row && origin.row<=range.end.row
            && origin.column>=range.start.column && origin.column<=range.end.column;
        });
      if (!found) return [];
      const {sheet,table} = found;
      return table.columns.filter(({name})=>fold(name).startsWith(word.name)).map(({name})=>({ name,
        summary:table.displayName+' · '+sheet.name, kind:'column', icon:'columns-2',
        insertion:'['+(selector.currentRow?'@':'')+name.replace(/(['\[\]#@])/gu,"'$1")+']',
      }));
    }
    const scopedNames = new Map<string,FormulaName>();
    for (const name of names) {
      const identity = fold(name.name);
      if (identity.startsWith(word.name) && (name.scope===scope.id || word.sheet===undefined && !name.scope && !scopedNames.has(identity))) {
        scopedNames.set(identity,name);
      }
    }
    const resolved: Candidate[] = [...scopedNames.values()].map(name=>{
      const scopeLabel = name.scope ? local('工作表 ','Worksheet ')+scope.name : local('工作簿','Workbook');
      const target = sheets.find(sheet=>sheet.id===name.sheet);
      const address = target && name.start ? ' · '+target.name+'!'+name.start+(name.end && name.end!==name.start ? ':'+name.end : '') : '';
      return {name:name.name,summary:scopeLabel+address,kind:'name',icon:'tag',insertion:name.name};
    });
    if (word.sheet!==undefined) return resolved;
    for (const {sheet,table} of tables) {
      if (fold(table.displayName).startsWith(word.name)) resolved.push({name:table.displayName,summary:sheet.name+'!'+table.range,
        kind:'table',icon:'table-2',insertion:table.displayName+'['});
    }
    const search=fold(functionName(word.name));
    for (const candidate of functions) {
      if (fold(candidate.name).startsWith(search)) resolved.push({name:candidate.name,summary:functionHint(candidate,local),
        kind:'function',icon:'function-square',insertion:candidate.name});
    }
    return resolved;
  }

  // Track only right parentheses introduced by completion in this cell draft.
  // A literal closing character in quoted text or a nested expression must remain literal.
  const pairs:{head:string;tail:string}[]=[];
  function typed(control:HTMLTextAreaElement,event:InputEvent) {
    if (event.inputType!=='insertText' || !event.data?.endsWith(')')) return;
    const {selectionStart:caret,value}=control;
    if (value[caret]!==')') return;
    const index=pairs.findLastIndex(pair=>value.startsWith(pair.head)&&value.slice(caret)===pair.tail);
    if (index<0) return;
    const content=value.slice(itemAt(pairs, index).head.length,caret-1);
    let depth=0,quote='';
    for (const c of content) {
      if (quote) { if(c===quote)quote=''; continue }
      if (c==='"'||c==="'") quote=c;
      else if (c==='(') depth++;
      else if (c===')') depth--;
    }
    if (quote||depth!==0) return;
    control.setRangeText('',caret,caret+1,'end');
    pairs.splice(index,1);
  }
  function choose(candidate: Candidate, pair=false): void {
    if (!input || !prefix || document.activeElement !== input) return;
    const source = input;
    const {start,end} = prefix;
    const follower = candidate.kind==='function' ? '(' : candidate.kind==='table' ? '[' : '';
    const existingFollower = Boolean(follower && source.value[end]===follower);
    const close=pair && candidate.kind==='function' && !existingFollower;
    const replacement = candidate.kind==='table' && existingFollower ? candidate.name
      : candidate.insertion+(candidate.kind==='function' && !existingFollower?close?'()':'(':'');
    dismiss?.();
    source.setSelectionRange(start,end);
    if (!source.ownerDocument.execCommand('insertText',false,replacement)) {
      source.setRangeText(replacement,start,end,'end');
      source.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText',data:replacement}));
    }
    if (close) {
      const caret=start+replacement.length-1;
      pairs.push({head:source.value.slice(0,caret),tail:source.value.slice(caret)});
      source.setSelectionRange(caret,caret);
    }
    if (existingFollower) source.setSelectionRange(start+replacement.length+1,start+replacement.length+1);
  }

  function highlight(next: number): void {
    index = (matches.length+next)%matches.length;
    for (const [offset,option] of [...choices.children].entries()) option.setAttribute('aria-selected',String(offset===index));
    const active = choices.children[index];
    if (active) {
      input?.setAttribute('aria-activedescendant',active.id);
      active.scrollIntoView({block:'nearest'});
      detail.textContent=itemAt(matches, index).summary;
    }
  }

  function update(control: HTMLTextAreaElement | undefined, origin: FormulaOrigin | undefined): void {
    const word = control && document.activeElement === control ? formulaPrefix(control) : undefined;
    const next = word && control && origin ? JSON.stringify([origin,control.classList.contains('worksheet-cell-input'),control.value,word.caret]) : '';
    if (!word || !control || !origin) { dismiss?.(); dismissed = ''; return }
    if (next===dismissed) { dismiss?.(); return }
    if (dismiss && key===next) return;
    dismiss?.();
    input = control;
    prefix = word;
    key = next;
    matches = candidates(word,origin);
    if (!matches.length) return;
    choices.replaceChildren(...matches.map((candidate,offset) => {
      const entry = element('button','worksheet-function-candidate');
      entry.type = 'button';
      entry.tabIndex = -1;
      entry.id = panel.id+'-'+offset;
      entry.setAttribute('role','option');
      entry.dataset.suggestionKind = candidate.kind;
      entry.setAttribute('aria-label',candidate.kind==='function' ? candidate.name : candidate.name+' · '+candidate.summary);
      entry.setAttribute('aria-description',candidate.summary);
      entry.append(icon(candidate.icon),element('strong','',candidate.name));
      entry.addEventListener('pointerdown',event=>event.preventDefault());
      entry.addEventListener('pointerenter',()=>highlight(offset));
      entry.addEventListener('click',()=>choose(candidate));
      return entry;
    }));
    control.setAttribute('aria-controls',panel.id);
    control.setAttribute('aria-autocomplete','list');
    dismiss = app.popups.toolbar(()=>caretBounds(control,word.caret),panel,()=>{
      dismissed = key;
      dismiss = undefined;
      control.removeAttribute('aria-controls');
      control.removeAttribute('aria-autocomplete');
      control.removeAttribute('aria-activedescendant');
    },control,{consumeOwnerEscape:true});
    if (!panel.isConnected) { dismiss = undefined; return }
    highlight(0);
  }

  function handleKey(event: KeyboardEvent): boolean {
    if (!dismiss || !panel.isConnected || input !== event.target || event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return false;
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') highlight(index+(event.key==='ArrowDown'?1:-1));
    else if (event.key === 'Enter' || event.key === 'Tab') {
      const candidate = itemAt(matches, index);
      if (event.key==='Enter' && candidate.kind==='name' && prefix?.name===fold(candidate.name)) return false;
      choose(candidate,event.key==='Tab');
    }
    else return false;
    event.preventDefault();
    event.stopPropagation();
    return true;
  }

  signal.addEventListener('abort',()=>dismiss?.(),{once:true});
  return {update,handleKey,typed,resetPairs:()=>{pairs.length=0}};
}
