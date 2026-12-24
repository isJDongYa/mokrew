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
import { isList } from './fields.js';
import { wordNumberPicture, wordResultSwitch } from './field-format.js';
export { wordNumberPicture, wordResultSwitch } from './field-format.js';
// Word field expressions use a bounded numeric grammar and read only the supplied AST.
type Block = {type?:unknown; id?:unknown; text?:unknown; rows?:readonly Row[]; columnWidths?:unknown};
type Cell = { blocks?:readonly Block[]; colSpan?:number; verticalMerge?:string; gridColumnIndex?:number };
type Row = { cells?:readonly Cell[]; gridBefore?:number; gridAfter?:number };
type Anchor = {cell:Cell; row:number; column:number; right:number; bottom:number};
type Grid = {rows:Anchor[][]; width:number};
type Location = Anchor & {grid:Grid};
const grids=new WeakMap<Block,Grid>();

// Keep one interval per physical cell. Never allocate a rectangular array
// from a document's gridSpan. Continuations share their visible anchor and
// must agree with the previous row's start column and width.
function logicalGrid(table:Block, rows:readonly Row[]):Grid {
  const cached=grids.get(table);
  if (cached) return cached;
  let width=isList(table.columnWidths) ? table.columnWidths.length : 0;
  const grid:Anchor[][]=[];
  let previous=new Map<number,Anchor>();
  for (const [row,record] of rows.entries()) {
    const spans:Anchor[]=[];
    const active=new Map<number,Anchor>();
    let column=record.gridBefore??0;
    const after=record.gridAfter??0;
    if (!Number.isSafeInteger(column) || column<0 || !Number.isSafeInteger(after) || after<0) fail('#REF!');
    for (const cell of record.cells??[]) {
      const span=cell.colSpan??1;
      if (!Number.isSafeInteger(span) || span<1 || !Number.isSafeInteger(column+span)
        || cell.gridColumnIndex!==undefined && cell.gridColumnIndex!==column) fail('#REF!');
      const right=column+span-1;
      let anchor:Anchor;
      if (cell.verticalMerge==='continue') {
        const prior=previous.get(column);
        if (!prior || prior.right!==right) fail('#REF!');
        anchor=prior;
        anchor.bottom=row;
      } else {
        if (cell.verticalMerge!==undefined && cell.verticalMerge!=='restart') fail('#REF!');
        anchor={cell,row,column,right,bottom:row};
      }
      if (cell.verticalMerge) active.set(column,anchor);
      spans.push(anchor);
      column=right+1;
    }
    width ||= column+after;
    if (column+after!==width || !Number.isSafeInteger(width)) fail('#REF!');
    grid.push(spans);
    previous=active;
  }
  const result={width,rows:grid};
  if (Object.isFrozen(table)&&Object.isFrozen(rows)) grids.set(table,result);
  return result;
}

function locate(blocks:readonly Block[], paragraphId:string):Location|undefined {
  for (const block of blocks) {
    const rows=block.rows;
    if (block.type!=='table' || !rows || !isList(rows)) continue;
    for (const [r,row] of rows.entries()) for (const [i,cell] of (row.cells??[]).entries()) {
      const children=cell.blocks??[];
      if (children.some(item=>item.id===paragraphId)) {
        const grid=logicalGrid(block,rows);
        const anchor=grid.rows[r]?.[i];
        if (!anchor || anchor.cell!==cell) fail('#REF!'); // hidden continuation is not an editing target
        return {...anchor,grid};
      }
      const nested=locate(children,paragraphId);
      if (nested) return nested;
    }
  }
  return undefined;
}

export function wordTableFormula(blocks:readonly Block[], paragraphId:string, instruction:string):string | undefined {
  return wordTableFormulaDetails(blocks, paragraphId, instruction)?.result;
}

export function wordTableCellAddress(row:number,column:number) {
  let letters = '';
  for (let i=column+1;i>0;i=Math.floor((i-1)/26)) letters=String.fromCharCode(65+(i-1)%26)+letters;
  return letters+(row+1);
}

type Result = number | number[];
type Term = () => Result;
export type WordFormulaSyntax = {
  root:number;
  nodes:readonly { token:string; operands:readonly number[] }[];
};
type Context = {
  syntax?:boolean;
  locale?:string;
  paragraph?:(id:string,text:string)=>string;
  bookmark?:(name:string)=>string|undefined;
};
const errors = ['#DIV/0!', '#VALUE!', '#REF!', '#NUM!', '#NAME?', '#CIRC!'] as const;
type FormulaError = typeof errors[number];
class InvalidFormula extends Error {
  readonly code:FormulaError;
  constructor(code:FormulaError) { super(code); this.code=code; }
}
function fail(code:FormulaError):never { throw new InvalidFormula(code); }
function finite(value:number) { return Number.isFinite(value) ? value : fail('#NUM!'); }
function scalar(value:Result) {
  if (!isList(value)) return value;
  return value.length===1 && value[0]!==undefined ? value[0] : fail('#VALUE!');
}
function numeric(text:string) {
  if (!/^[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)$/u.test(text)) return undefined;
  return finite(Number(text.replaceAll(',','')));
}
function binary(op:string,a:number,b:number) {
  switch (op) {
    case '+':return finite(a+b);
    case '-':return finite(a-b);
    case '*':return finite(a*b);
    case '/':return b===0 ? fail('#DIV/0!') : finite(a/b);
    case '^':return finite(a**b);
    case '<':return Number(a<b);
    case '>':return Number(a>b);
    case '<=':return Number(a<=b);
    case '>=':return Number(a>=b);
    case '<>':return Number(a!==b);
    case '=':return Number(a===b);
    default:return fail('#VALUE!');
  }
}
function calculate(name:string, args:Term[]):number {
  const [first, second, third] = args;
  if (name==='DEFINED' && args.length===1 && first) {
    try { scalar(first()); return 1; }
    catch (error) { if (error instanceof InvalidFormula) return 0; throw error; }
  }
  if (name==='IF' && args.length===3 && first && second && third) return scalar(scalar(first()) ? second() : third());
  const values=args.flatMap(arg=>arg());
  const n=values.length;
  if (name==='COUNT') return n;
  if (!n) fail('#VALUE!');
  switch(name) {
    case 'SUM':return finite(values.reduce((a,b)=>a+b,0));
    case 'AVERAGE':return finite(values.reduce((a,b)=>a+b,0)/n);
    case 'MIN':return values.reduce((a,b)=>Math.min(a,b));
    case 'MAX':return values.reduce((a,b)=>Math.max(a,b));
    case 'PRODUCT':return finite(values.reduce((a,b)=>a*b,1));
    case 'AND':return Number(values.every(Boolean));
    case 'OR':return Number(values.some(Boolean));
  }
  const [a,b]=values;
  if (a===undefined) fail('#VALUE!');
  if(n===1) {
    if(name==='ABS') return Math.abs(a);
    if(name==='SIGN') return Math.sign(a);
    if(name==='INT') return Math.trunc(a);
    if(name==='NOT') return Number(!a);
  }
  if(n===2 && b!==undefined && name==='MOD') return b===0 ? fail('#DIV/0!') : a%b;
  if(n===2 && b!==undefined && name==='ROUND') {
    if (!Number.isInteger(b) || Math.abs(b)>100) fail('#NUM!');
    // Shift the decimal exponent before rounding, including negative ties.
    const shift=(v:number,offset:number)=>{
      const [mantissa,exponent]=String(v).split('e');
      return Number(mantissa+'e'+(Number(exponent??0)+offset));
    };
    return finite(Math.sign(a)*shift(Math.round(shift(Math.abs(a),b)),-b));
  }
  return fail('#VALUE!');
}

function coordinates(token:string) {
  const match=/^([A-Z]*)([1-9]\d*)?$/u.exec(token);
  if (!match || match[1]===undefined || !token) fail('#REF!');
  let column=0;
  for(const letter of match[1]) column=column*26+letter.charCodeAt(0)-64;
  return {column:column-1,row:match[2]?Number(match[2])-1:-1};
}
function bounds(location:Location,from:string,to?:string) {
  const {grid,row,column}=location, height=grid.rows.length, width=grid.width;
  if (!to) {
    if (from==='ABOVE') return [0,column,row-1,column] as const;
    if (from==='BELOW') return [location.bottom+1,column,height-1,column] as const;
    if (from==='LEFT') return [row,0,row,column-1] as const;
    if (from==='RIGHT') return [row,location.right+1,row,width-1] as const;
  }
  const a=coordinates(from), b=coordinates(to??from);
  if ((a.column<0)!==(b.column<0) || (a.row<0)!==(b.row<0)) fail('#REF!');
  const r1=a.row<0?0:Math.min(a.row,b.row), r2=b.row<0?height-1:Math.max(a.row,b.row);
  const c1=a.column<0?0:Math.min(a.column,b.column), c2=b.column<0?width-1:Math.max(a.column,b.column);
  if (r2>=height || c2>=width) fail('#REF!');
  return [r1,c1,r2,c2] as const;
}

const precedence = new Map([['=',1],['<>',1],['<',1],['>',1],['<=',1],['>=',1],
  ['+',2],['-',2],['*',3],['/',3],['^',4]]);
export type FormulaCell={address:string;kind:'blank'|'number'|'text'|'error'};
export type FormulaDetails = {target:string;range:string;numeric:number;blank:number;text:number;result:string|undefined};
type Evaluation = { cells?:FormulaCell[]; syntax?:WordFormulaSyntax; unsupportedFormat?:boolean; details?:FormulaDetails; error?:FormulaError; paragraphs:Set<string>; bookmarks:Set<string> };
export function evaluateWordFormula(blocks:readonly Block[],paragraphId:string,instruction:string,context:Context={}):Evaluation {
  const answer:Evaluation={paragraphs:new Set<string>(),bookmarks:new Set<string>()};
  if (!/^\s*=/u.test(instruction) || instruction.length>8192) return answer;
  const source=instruction.slice(instruction.indexOf('=')+1);
  const firstSwitch=source.indexOf('\\');
  const body=firstSwitch<0 ? source : source.slice(0,firstSwitch);
  const modifiers:string[]=[];
  let format:string|undefined;
  if(firstSwitch>=0) {
    const pattern=/\\([#*])\s*(?:"((?:\\.|[^"\\])*)"|([^\s"\\]+))\s*/gyu;
    pattern.lastIndex=firstSwitch;
    while(pattern.lastIndex<source.length) {
      const item=pattern.exec(source);
      if(!item) return {...answer,unsupportedFormat:true};
      const value=item[2]?.replace(/\\(["\\])/gu,'$1')??item[3];
      if(value===undefined) return {...answer,unsupportedFormat:true};
      if(item[1]==='#')format=value;
      else modifiers.push(value);
    }
  }
  const scope:FormulaDetails={target:'',range:'',blank:0,numeric:0,text:0,result:undefined};
  const ranges:string[]=[];
  let location:Location|undefined, remaining=65536;
  function reference(from:string,to?:string):Term {
    if (!location) {
      location=locate(blocks,paragraphId);
      if (!location) fail('#REF!');
      scope.target=wordTableCellAddress(location.row,location.column);
    }
    const owner=location.cell;
    const [r1,c1,r2,c2]=bounds(location,from,to);
    remaining-=(r2-r1+1)*(c2-c1+1);
    if (remaining<0) fail('#NUM!');
    // Covered addresses identify the master. Within one range the same
    // merged cell is counted once, even if the range misses its upper left.
    const cells=new Map<Cell,Anchor>();
    for(let r=r1;r<=r2;++r) {
      let next=c1;
      for(const anchor of location.grid.rows[r]??[]) {
        if (next>c2) break;
        if (anchor.right<next) continue;
        if (anchor.column>next) fail('#REF!'); // omitted grid columns have no value
        cells.set(anchor.cell,anchor);
        next=anchor.right+1;
      }
      if (next<=c2) fail('#REF!');
    }
    for (const cell of cells.keys()) for(const block of cell.blocks??[])
      if (typeof block.id==='string') answer.paragraphs.add(block.id);
    if (cells.size) ranges.push(wordTableCellAddress(r1,c1)+(to||cells.size!==1||/^(ABOVE|BELOW|LEFT|RIGHT)$/u.test(from)?':'+wordTableCellAddress(r2,c2):''));
    return ()=>{
      if (cells.has(owner)) fail('#CIRC!');
      const values:number[]=[];
      for (const [cell,anchor] of cells) {
        const record=(kind:FormulaCell['kind'])=>{
          if(context.syntax)(answer.cells??=[]).push({address:wordTableCellAddress(anchor.row,anchor.column),kind});
        };
        const content=(cell.blocks??[]).map(block=>{
          const current=String(block.text??'');
          return typeof block.id==='string' && context.paragraph ? context.paragraph(block.id,current) : current;
        }).join(' ').trim();
        if (!content) { record('blank'); scope.blank++; continue; }
        const error=errors.find(code=>code===content);
        if (error) {record('error'); fail(error)}
        const value=numeric(content);
        if (value===undefined) { record('text'); scope.text++ }
        else { record('number'); scope.numeric++; values.push(value); }
      }
      return values;
    };
  }
  try {
    const input=body.trim(), tokens:string[]=[];
    const lexer=/\s*(<=|>=|<>|\d+(?:\.\d*)?|\.\d+|[\p{L}_][\p{L}\p{N}_]*|[+*/^%=<>()\-:,;])/uy;
    for(let index=0;index<input.length;index=lexer.lastIndex) {
      const token=lexer.exec(input);
      if (!token?.[1] || tokens.length>=512) fail('#VALUE!');
      tokens.push(token[1].toUpperCase());
    }
    let index=0;
    function consume(token:string) {
      if(tokens[index]!==token) return false;
      ++index;
      return true;
    }
    // Build a bounded, flat syntax tree from this parse. It uses the same
    // precedence and short-circuit terms as evaluation, without invoking them.
    const terms=context.syntax ? new Map<Term,number>() : undefined;
    const nodes:{token:string;operands:number[]}[]=[];
    const describe=(term:Term,token:string,operands:Term[])=>{
      if (!terms) return;
      terms.set(term,nodes.length);
      nodes.push({token,operands:operands.map(input=>terms.get(input)??fail('#VALUE!'))});
    };
    function expression(level:number,depth:number):Term {
      if (depth>48) fail('#NUM!');
      const token=tokens[index++];
      if (token===undefined) fail('#VALUE!');
      let left:Term;
      if (token==='(') {
        left=expression(1,depth+1);
        if (!consume(')')) fail('#VALUE!');
      } else if (token==='-' || token==='+') {
        const operand=expression(5,depth+1);
        left=()=>scalar(operand())*(token==='-'?-1:1);
        describe(left,token,[operand]);
      } else if (consume(':')) {
        const end=tokens[index++]??fail('#REF!');
        left=reference(token,end);
        describe(left,token+':'+end,[]);
      } else if (consume('(')) {
        const args:Term[]=[];
        do { args.push(expression(1,depth+1)); } while (consume(',')||consume(';'));
        if (!consume(')')) fail('#VALUE!');
        left=()=>calculate(token,args);
        describe(left,token,args);
      } else if (/^(?:[A-Z]+[1-9]\d*|ABOVE|BELOW|LEFT|RIGHT)$/u.test(token)) {
        left=reference(token);
      } else if (token==='TRUE'||token==='FALSE') left=()=>Number(token==='TRUE');
      else if (/^[\d.]/u.test(token)) left=()=>finite(Number(token));
      else if (/^[\p{L}_]/u.test(token)) {
        const name=token.toLowerCase();
        answer.bookmarks.add(name);
        left=()=>{
          const value=context.bookmark?.(name);
          if (value===undefined) fail('#NAME?');
          return numeric(value.trim())??fail('#VALUE!');
        };
      } else fail('#VALUE!');
      if (terms && !terms.has(left)) describe(left,token,[]);
      while(consume('%')) {
        const previous=left;
        left=()=>scalar(previous())/100;
        describe(left,'%',[previous]);
      }
      // Word associates operators of equal precedence left-to-right,
      // including exponentiation. Unary signs bind before exponentiation.
      for (;;) {
        const operator=tokens[index]??'';
        const rank=precedence.get(operator);
        if (rank===undefined || rank<level) return left;
        index++;
        const previous=left, right=expression(rank+1,depth+1);
        left=()=>binary(operator,scalar(previous()),scalar(right()));
        describe(left,operator,[previous,right]);
      }
    }
    const term=expression(1,0);
    if (index!==tokens.length) fail('#VALUE!');
    if (terms) answer.syntax={root:terms.get(term)??fail('#VALUE!'),nodes};
    scope.range=ranges.join(',');
    answer.details=scope;
    const value=scalar(term());
    let result=format===undefined ? String(Number(value.toPrecision(15))) : wordNumberPicture(value,format,context.locale);
    for(const modifier of modifiers) {
      if(result===undefined)break;
      result=wordResultSwitch(result,modifier,context.locale);
    }
    if(result===undefined)answer.unsupportedFormat=true;
    else scope.result=result;
  } catch(error) {
    if (!(error instanceof InvalidFormula)) throw error;
    answer.error=error.code;
  }
  return answer;
}

export function wordTableFormulaDetails(blocks:readonly Block[], paragraphId:string, instruction:string) {
  return evaluateWordFormula(blocks,paragraphId,instruction).details;
}
