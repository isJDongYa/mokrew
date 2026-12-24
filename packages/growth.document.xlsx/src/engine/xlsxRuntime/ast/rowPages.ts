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
import { NumericSum } from './accumulator.js';
import { validateSpreadsheetText } from '../spreadsheet/spreadsheetText.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { rowExpression, terminalExpression, translateRow, type PlainGridSource } from '../spreadsheet/gridSource.js';

type Cell = Readonly<{row:number; column:number; reference:string; id:string; formula?:{kind:'normal';text:string};
  content?:ReturnType<PlainGridSource['cells']>[number]['content']; formulaResultSource?:'calculated'|'edited-cache'|'derived-on-open'}>;
type Row = readonly Cell[];
type InputCell = Cell | import('../spreadsheet/spreadsheetTypes.js').XlsxWorksheetCellModel;
type Patch = {row:number;column:number;value?:InputCell};
function pageCell(value:InputCell,row:number):value is Cell {
  const {formula,content}=value;
  return (!formula||formula.kind==='normal' && (rowExpression(formula.text,row)||!!terminalExpression(formula.text,row))) &&
    (!content||content.kind==='number'||content.kind==='boolean'||content.kind==='inlineString'&&content.value.kind==='plain');
}

const vectors = new WeakSet<object>();
export const isGridVector = (item:object) => vectors.has(item);
// Borrow Array methods without allocating or serializing a dense JS array.
// The index traps below supply the remaining readonly array operations.
const arrayPrototype=Reflect.getPrototypeOf([]);
interface GridVector<T> extends ReadonlyArray<T> {}
class GridVector<T> {
  constructor(length:number) {
    Reflect.setPrototypeOf(this, arrayPrototype);
    Object.defineProperty(this,'length',{value:length});
  }
}

function vector<T>(length:number,read:(index:number)=>T) {
  const index = (key:PropertyKey) => typeof key === 'string' && /^(?:0|[1-9]\d*)$/u.test(key) ? Number(key) : -1;
  const base=new GridVector<T>(length);
  const arrayKey=(key:PropertyKey):key is keyof GridVector<T> => key in base;
  const result=new Proxy(Object.freeze(base),{
    get(target,key,receiver:GridVector<T>) {
      const at=index(key);
      if(at>=0) return at<length ? read(at) : undefined;
      return arrayKey(key) ? Reflect.get(target,key,receiver) : undefined;
    },
    has(target,key) {
      const at=index(key);
      return at>=0 ? at<length : Reflect.has(target,key);
    },
  });
  vectors.add(result);
  return result;
}

function lowerBound(size:number, before:(index:number)=>boolean) {
  let lo=0,hi=size;
  while(lo<hi) {
    const mid=(lo+hi)>>>1;
    if(before(mid)) lo=mid+1;
    else hi=mid;
  }
  return lo;
}

function relocate(row:Row,number:number,id:string):Row {
  if(!row.length || row[0]?.row===number) return row;
  return Object.freeze(row.map(c=>{
    const reference=formatXlsxCellReference({column:c.column,row:number});
    return Object.freeze({...c,row:number,reference,id:id+':cell:'+reference,...(c.formula && {
      formula:Object.freeze({...c.formula,text:translateRow(c.formula.text,number)})})});
  }));
}

// Physical positions, logical row numbers and the current row overrides
// are separate. A scalar revision copies overrides only, never the source.
export class XlsxRowPages {
  readonly #edits:ReadonlyMap<number,Row>;
  readonly #shifts:readonly {before:number;count:number}[];
  readonly #order: Uint32Array | undefined;
  readonly #hidden: ReadonlySet<number> | undefined;
  readonly filter?:PlainGridSource['filter'];
  // Numeric summaries are derived from immutable row content. A successor
  // shares only completed, untouched blocks. Structural changes start cold.
  readonly #totals=new Map<string,readonly number[]>();
  readonly #cache=new Map<number,Row>();
  readonly #delta:readonly {row:number;delta:number}[];
  readonly #extra:number[];
  readonly cells:readonly Cell[];
  readonly rows:readonly {index:number;id:string}[];
  readonly rowCount:number;
  readonly modified:boolean;
  readonly formulas:number;
  readonly terminal?:Cell;
  readonly first:number;
  readonly last:number;
  constructor(readonly source:PlainGridSource, readonly id:string, edits:ReadonlyMap<number,Row>=new Map<number, Row>(),
    shifts:readonly {before:number;count:number}[]=[], order?:Uint32Array,
    visibility?:{hidden:ReadonlySet<number>;filter?:PlainGridSource['filter']}) {
    this.#order=order;
    this.#hidden=visibility?.hidden;
    this.filter=visibility ? visibility.filter : source.filter;
    this.#edits=edits;
    this.#shifts=shifts;
    this.modified=!!(edits.size||shifts.length||order||visibility);
    let delta=0,formulas=source.formulas,first=source.first,last=source.last;
    const diffs: { row: number; delta: number; }[]=[],extra: number[]=[];
    for(const [row,values] of [...edits].sort(([a],[b])=>a-b)) {
      const at=this.physical(row);
      const stored=at>=0?source.offset(at+1)-source.offset(at):0;
      if(at<0) extra.push(row);
      if(source.formulas && stored) for(const c of source.cells(order?.[at]??at,id)) if(c.formula) formulas--;
      for(const c of values) {
        if(c.formula) formulas++;
        first=Math.min(first,c.column);last=Math.max(last,c.column);
      }
      if(stored!==values.length) {
        delta+=values.length-stored;
        diffs.push({row,delta});
      }
    }
    const candidates=new Set(edits.keys());
    if(source.terminalRow)candidates.add(source.terminalRow);
    for(const row of candidates){
      const formulas=this.read(row).filter(cell=>cell.formula);
      for(const cell of formulas){
        if(!cell.formula || !terminalExpression(cell.formula.text,row))continue;
        if(this.terminal || formulas.length!==1)throw new Error('Paged summaries must be isolated');
        this.terminal=cell;
      }
    }
    this.first=first;this.last=last;this.formulas=formulas;
    this.#extra=extra;
    this.#delta=diffs;
    this.rowCount=source.rowCount+extra.length;
    this.rows=vector(this.rowCount,at=>{
      const row=this.number(at);
      return Object.freeze({index:row,id:id+':row:'+row,...(this.hidden(row)&&{hidden:true})});
    });
    let lastRow=-1,from=-1,to=-1,values:Row=[];
    this.cells=vector(source.count+delta,at=>{
      if(at<from || at>=to){
        lastRow=lowerBound(this.rowCount,i=>this.offset(i)<=at)-1;
        from=this.offset(lastRow);
        values=this.read(this.number(lastRow));
        to=from+values.length;
      }
      return itemAt(values, at-from);
    });
    Object.freeze(this);
  }
  private logical(at:number){
    let row=this.source.number(at);
    for(const shift of this.#shifts) if(row>=shift.before) row+=shift.count;
    return row;
  }
  physical(row:number) {
    const at=lowerBound(this.source.rowCount,i=>this.logical(i)<row);
    return at<this.source.rowCount && this.logical(at)===row ? at : -1;
  }
  number(at:number) {
    if(!this.#extra.length) return this.logical(at);
    const idx=lowerBound(this.#extra.length,i=>i+lowerBound(this.source.rowCount,j=>this.logical(j)<itemAt(this.#extra, i))<at);
    if(idx<this.#extra.length && idx+lowerBound(this.source.rowCount,j=>this.logical(j)<itemAt(this.#extra, idx))===at) return itemAt(this.#extra, idx);
    return this.logical(at-idx);
  }
  private offset(at:number) {
    if(!this.#delta.length) return this.source.offset(at);
    const row=this.number(at);
    const extra=lowerBound(this.#extra.length,i=>itemAt(this.#extra, i)<row);
    const i=lowerBound(this.#delta.length,i=>itemAt(this.#delta, i).row<row);
    return this.source.offset(at-extra)+(i?itemAt(this.#delta, i-1).delta:0);
  }
  rowStatus(row:number) {
    const edits=this.#edits.get(row);
    if(edits) return edits.length?'loaded':'empty';
    if(this.#cache.has(row)) return 'loaded';
    return this.physical(row)<0?'empty':'unloaded';
  }
  read(row:number):Row {
    const prior=this.#edits.get(row) ?? this.#cache.get(row);
    if(prior) return prior;
    const at=this.physical(row);
    if(at<0) return [];
    const result=this.source.cells(this.#order?.[at]??at,this.id,row);
    if(this.#cache.size>=256) {
      const oldest=this.#cache.keys().next();
      if(!oldest.done)this.#cache.delete(oldest.value);
    }
    this.#cache.set(row,result);
    return result;
  }
  patch(patches:readonly Patch[]) {
    const edits=new Map(this.#edits);
    for(const [row,values] of Map.groupBy(patches,p=>p.row)){
      const current=new Map(this.read(row).map(c=>[c.column,c]));
      for(const {column,value} of values){
        if(!value){current.delete(column);continue;}
        if (!pageCell(value,row))
          throw Object.assign(new Error('Unsupported content in a paged XLSX row'),{code:'XLSX_PAGED_CONTENT',cell:value.reference});
        const {formula,content}=value;
        if (content?.kind==='inlineString') validateSpreadsheetText(content.value.text);
        const frozenContent=content && (content.kind==='inlineString'
          ? Object.freeze({...content,value:Object.freeze({...content.value})}) : Object.freeze({...content}));
        current.set(column,Object.freeze({...value,...(formula && {formula:Object.freeze({...formula})}),
          ...(frozenContent && {content:frozenContent})}));
      }
      edits.set(row,Object.freeze([...current.values()].sort((a,b)=>a.column-b.column)));
    }
    const next=new XlsxRowPages(this.source,this.id,edits,this.#shifts,this.#order,
      this.#hidden && {hidden:this.#hidden,filter:this.filter});
    if(this.#totals.size){
      const changed=new Map<string,number[]>();
      for(const {column,row} of patches){
        const block=column+':'+Math.floor((row-1)/512);
        const rows=changed.get(block)??[];
        rows.push(row);
        changed.set(block,rows);
      }
      for(const [key,total] of this.#totals){
        const [block,bounds]=key.split('/');
        if(!block||!bounds)continue;
        const rows=changed.get(block);
        if(rows){
          const [first,last]=bounds.split('-').map(Number);
          // Updating the formula just after a partial block must not evict its input.
          if(first===undefined||last===undefined||rows.some(r=>r>=first&&r<=last))continue;
        }
        next.#totals.set(key,total);
      }
    }
    return next;
  }
  sum(column:number,first:number,last:number,signal?:AbortSignal){
    const result=new NumericSum();
    let scanned=0,reusedBlocks=0;
    for(let start=first;start<=last;){
      signal?.throwIfAborted();
      const block=Math.floor((start-1)/512);
      const end=Math.min(last,(block+1)*512);
      const key=column+':'+block+'/'+start+'-'+end;
      let parts=this.#totals.get(key);
      if(!parts){
        const sum=new NumericSum();
        for(let row=start;row<=end;row++){
          const input=this.read(row).find(c=>c.column===column)?.content;
          scanned++;
          if(input?.kind==='number')sum.add(input.value);
          else if(input&&!['boolean','inlineString','blank'].includes(input.kind))throw new Error('Invalid paged aggregate');
        }
        parts=Object.freeze(sum.components());
        if(this.#totals.size<8192)this.#totals.set(key,parts);
      }else reusedBlocks++;
      for(const value of parts)result.add(value);
      start=end+1;
    }
    return {value:result.total(),scanned,reusedBlocks};
  }

  hidden(row:number){
    const edited=this.filter && this.#edits.get(row);
    if(this.filter && edited){
      const {start,end}=parseXlsxCellRangeReference(this.filter.reference);
      if(row>start.row && row<=end.row){
        const filter=this.filter;
        const input=edited.find(c=>c.column===start.column+filter.columnId)?.content;
        return input?.kind!=='number'||!this.filter.values.includes(String(input.value));
      }
    }
    return this.#hidden?.has(row) ?? this.source.hidden(row);
  }
  withFilter(filter:PlainGridSource['filter'],hidden:ReadonlySet<number>) {
    return new XlsxRowPages(this.source,this.id,this.#edits,this.#shifts,this.#order,{filter,hidden:new Set(hidden)});
  }
  // A permutation only changes row positions, not the physical string or
  // cell offsets. It is safe only when complete records have equal width.
  permute(first:number,order:readonly number[]) {
    if (this.filter || this.#extra.length || new Set(order).size!==order.length)
      throw new Error('Paged sort needs unfiltered, dense records');
    const indices=this.#order?.slice() ?? Uint32Array.from({length:this.rowCount},(_,i)=>i);
    const edits=new Map(this.#edits);
    let moved=false;
    for(let i=0;i<order.length;i++){
      const row=first+i, previous=itemAt(order, i);
      const at=this.physical(row), prior=this.physical(previous);
      if(at<0 || prior<0 || previous<first || previous>=first+order.length ||
          this.source.offset(at+1)-this.source.offset(at) !== this.source.offset(prior+1)-this.source.offset(prior))
        throw new Error('Paged sort needs complete rows');
      if(row===previous) continue;
      moved=true;
      indices[at]=this.#order?.[prior]??prior;
      const value=this.#edits.get(previous);
      if(value) edits.set(row,relocate(value,row,this.id));
      else edits.delete(row);
    }
    return moved ? new XlsxRowPages(this.source,this.id,edits,this.#shifts,indices) : this;
  }
  insert(before:number,count:number) {
    if(this.filter) throw new Error('Clear the filter before inserting into a paged grid');
    if(!Number.isSafeInteger(before)||!Number.isSafeInteger(count)||before<1||count<1||
        Math.max(before-1,this.number(this.rowCount-1))+count>1048576) throw new RangeError('Invalid XLSX paged row insertion');
    const edits=new Map<number,Row>();
    for(const [row,values] of this.#edits) {
      const next=row>=before ? row+count : row;
      edits.set(next,relocate(values,next,this.id));
    }
    return new XlsxRowPages(this.source,this.id,edits,[...this.#shifts,{before,count}],this.#order);
  }
  unchanged(at:number){
    return !this.#hidden && !this.#order && !this.#extra.length && this.number(at)===this.source.number(at) && !this.#edits.has(this.number(at));
  }
  get dimension(){
    const startCell=formatXlsxCellReference({row:this.number(0),column:this.first});
    const endCell=formatXlsxCellReference({row:this.number(this.rowCount-1),column:this.last});
    return Object.freeze({startCell,endCell,reference:startCell+':'+endCell});
  }
  preview(){
    return vector(this.rowCount,at=>{
      const index=this.number(at);
      return Object.freeze({index,...(this.hidden(index)&&{hidden:true}),cells:Object.freeze(this.read(index).map(c=>{
        const value=c.content?.kind==='inlineString' ? c.content.value.text : c.content?.value;
        return Object.freeze({ref:c.reference,row:index,column:c.column,...optionalField('rawValue', value),value:String(value??''),occupied:true,
          ...(c.formula && {formula:c.formula.text})});
      }))});
    });
  }
}
