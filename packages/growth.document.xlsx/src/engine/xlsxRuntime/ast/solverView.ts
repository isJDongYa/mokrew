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
import { optionalField, isObject, itemAt } from '@mokrew/contracts/field-values';

import { isList } from '../spreadsheet/array.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetCellWritable, type SheetProtectionRanges } from '@mokrew/document/sheet-layout';
import { formatXlsxCellReference as address, parseXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { createXlsxReferenceContext, resolveXlsxName, resolveXlsxReference, xlsxAreaSize } from '../spreadsheet/formulaAreas.js';
import { calculateXlsxModel, formulaText } from '../spreadsheet/formulaCalculation.js';
import type { XlsxFormulaEnvironment } from '../spreadsheet/formulaInformation.js';
import { parseXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { solveLinearProblem, type LinearProblem } from '../spreadsheet/linearSolver.js';

type CellContent = { kind: string; value?: unknown };
type Cell = { reference: string; row: number; column: number; content?: CellContent; formula?: { kind: string };
  formulaMembership?: unknown; metadata?: unknown };
type Sheet = { id: string; name: string };
type Model = { cells: readonly Cell[]; opaqueSource?: boolean; mergedRanges?: readonly { reference: string }[];
  protectedRanges?: SheetProtectionRanges; protection?: {sheet?:boolean};
  cellPresentations?: ReadonlyMap<string, { resolvedStyle?: { protection?: { locked?: boolean } } }> };
type Workbook = { workbook: import('../spreadsheet/calculationTypes.js').CalendarWorkbook;
  worksheets: ReadonlyMap<string, Model & import('../spreadsheet/calculationTypes.js').CalculationSheet>;
  sharedStrings?: import('../spreadsheet/calculationTypes.js').StringTable };
type SheetContext = { sheet: Sheet; model: Model & import('../spreadsheet/calculationTypes.js').CalculationSheet; cells: Map<string, Cell> };
type Coordinate = { row: number; column: number };
type Ref = { sheetId: string; cell: string };
type Area = { sheetId: string; top: number; left: number; bottom: number; right: number };
type Affine = { offset: number; factors: number[]; blank?: boolean };
type Formula = import('../spreadsheet/formulaLanguage.js').FormulaExpression;
type Relation = 'le' | 'eq' | 'ge' | 'integer' | 'binary' | 'different';
type Constraint = { left: Ref; op: Relation; right?: Ref | number };
type ConstraintGroup = { op: Relation; rules: Constraint[] };

const numberPattern = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?$/iu;
const isReferenceExpression = new Set(['reference', 'range', 'union', 'intersection', 'name', 'structured', 'axisRange']);
const formulaKinds = new Set(['normal', 'shared']);
const relations = new Set<Relation>(['le', 'eq', 'ge', 'integer', 'binary', 'different']);
const membership = new Set<Relation>(['integer', 'binary', 'different']);
const numeric = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value);
const closeEnough = (left: number, right: number) => Math.abs(left - right) <= 1e-6 * Math.max(1, Math.abs(left), Math.abs(right));

export function readXlsxSolver(ast: Workbook, request: DocumentFields, formulaEnvironment?: XlsxFormulaEnvironment) {
  const sheets: SheetContext[] = ast.workbook.sheets.flatMap(sheet => {
    const model = ast.worksheets.get(sheet.id);
    return model && !model.opaqueSource ? [{sheet,model,cells:new Map(model.cells.map(cell=>[cell.reference,cell]))}] : [];
  });
  const current = sheets.find(item => item.sheet.id === request.sheetId);
  if (!current) throw new Error('Solver requires an available worksheet');
  const activeId=current.sheet.id;
  const byId = new Map(sheets.map(sheet=>[sheet.sheet.id,sheet]));
  const referenceContext = createXlsxReferenceContext(ast.workbook,sheets);
  const objective = normalizeAddress(request.objective);
  if (!current.cells.get(objective)?.formula) throw new Error('The objective must be a formula cell on the active worksheet');
  const mode = request.mode;
  if (mode !== 'max' && mode !== 'min' && mode !== 'value') throw new Error('Select a Solver objective');
  const target = mode === 'value' ? finiteText(request.value,'Target value') : 0;
  const source = fieldText(request.variables,'Changing cells');
  const variables = [...new Set(refs(source,current,200).map(ref=>activeCell(ref)))];
  if (!variables.length) throw new Error('Select between 1 and 200 changing cells');
  const merges = current.model.mergedRanges?.map(range => parseXlsxCellRangeReference(range.reference)) ?? [];
  for (const ref of variables) {
    const previous = current.cells.get(ref);
    const {row,column} = parseXlsxCellReference(ref);
    const kind = previous?.content?.kind;
    if (previous?.formula || previous?.formulaMembership || previous?.metadata || kind && kind !== 'number' && kind !== 'blank'
        || !sheetCellWritable(current.model.protection?.sheet === true,current.model.protectedRanges ?? [],row,column,
          current.model.cellPresentations?.get(ref)?.resolvedStyle?.protection?.locked !== false)
        || merges.some(({start,end})=>row>=start.row && row<=end.row && column>=start.column && column<=end.column)) {
      throw new Error(`Changing cell ${ref} must be an editable number or blank cell outside formula and merged ranges`);
    }
  }
  const variableIndex = new Map(variables.map((ref,index)=>[ref,index]));
  const requiredIndex=(ref:string)=>{
    const index=variableIndex.get(ref);
    if(index===undefined)throw new Error('Constraint must reference a changing cell');
    return index;
  };
  const authored = request.constraints;
  if (!isList(authored) || authored.length > 120) throw new Error('Solver supports up to 120 constraint rows');
  const groups: ConstraintGroup[] = [];
  let total = 0;
  for (const item of authored) {
    if (!isObject(item)) throw new Error('Select a valid constraint relation');
    const {left,right} = item;
    const op = [...relations].find(value=>value===item.op);
    if (!op) throw new Error('Select a valid constraint relation');
    const leftCells = refs(fieldText(left,'Constraint range'),current,500);
    total += leftCells.length;
    if (total > 500) throw new Error('Solver supports up to 500 individual constraint cells');
    if (membership.has(op)) {
      if (leftCells.some(ref=>!variableIndex.has(activeCell(ref)))) throw new Error('Integer, binary, and all-different constraints require changing cells');
      const unique = new Map(leftCells.map(ref=>[ref.cell,ref]));
      groups.push({op,rules:[...unique.values()].map(left=>({left,op}))});
      continue;
    }
    const rightValue = fieldText(right,'Constraint limit');
    const rightCells = numberPattern.test(rightValue) ? [finiteText(rightValue,'Constraint limit')] : refs(rightValue,current,500);
    if (rightCells.length!==1 && rightCells.length!==leftCells.length) throw new Error('Constraint ranges must contain the same number of cells');
    groups.push({op,rules:leftCells.map((left,index)=>({left,op,right:itemAt<Ref | number>(rightCells, rightCells.length===1?0:index)}))});
  }

  const zero = (offset = 0): Affine => ({offset,factors:variables.map(()=>0)});
  const scale = (value: Affine, amount: number): Affine => ({ offset:value.offset*amount,factors:value.factors.map(factor=>factor*amount) });
  const sum = (left: Affine, right: Affine): Affine => ({ offset:left.offset+right.offset,factors:left.factors.map((factor,index)=>factor+itemAt(right.factors, index)) });
  const variable = (value: Affine) => value.factors.some(factor=>factor!==0);
  const product = (left: Affine, right: Affine): Affine => {
    if (!variable(left)) return scale(right,left.offset);
    if (!variable(right)) return scale(left,right.offset);
    throw new Error('The linear method cannot multiply two expressions that depend on changing cells');
  };
  const cache = new Map<string,Affine>();
  const evaluating = new Set<string>();
  let expanded = 0;
  const score = cellExpression({sheetId:current.sheet.id,cell:objective});
  if (!variable(score)) throw new Error('The objective must depend on at least one changing cell');
  const bounds: LinearProblem['bounds'] = [];
  const integers = new Set<number>();
  const allDifferent: number[][] = [];
  function upper(expression: Affine, limit = 0): void {
    const maximum = limit-expression.offset;
    if (!Number.isFinite(maximum) || expression.factors.some(factor=>!Number.isFinite(factor))) throw new Error('Solver encountered a non-finite constraint');
    const magnitude = Math.max(...expression.factors.map(Math.abs));
    const scaled = magnitude===0 ? Math.sign(maximum) : maximum/magnitude;
    if (!Number.isFinite(scaled)) throw new Error('Solver constraint is outside the numeric range');
    if (magnitude===0 && scaled>=0) return;
    bounds.push({terms:magnitude===0 ? expression.factors : expression.factors.map(factor=>factor/magnitude),maximum:scaled});
  }
  for (const {op,rules} of groups) {
    if (op==='different') allDifferent.push(rules.map(rule=>requiredIndex(rule.left.cell)));
    for (const rule of rules) {
      const left=cellExpression(rule.left);
      if (membership.has(op)) {
        integers.add(requiredIndex(rule.left.cell));
        if (op==='binary') {
          upper(left,1);
          upper(scale(left,-1));
        }
        continue;
      }
      if (rule.right===undefined) throw new Error('Missing solver comparison operand');
      const right=typeof rule.right==='number' ? zero(rule.right) : cellExpression(rule.right);
      const difference=sum(left,scale(right,-1));
      if (op==='le' || op==='eq') upper(difference);
      if (op==='ge' || op==='eq') upper(scale(difference,-1));
    }
  }
  if (mode==='value') {
    upper(score,target);
    upper(scale(score,-1),-target);
  }
  const objectiveScale=Math.max(...score.factors.map(Math.abs));
  if (!Number.isFinite(objectiveScale) || !Number.isFinite(score.offset)) throw new Error('Solver encountered a non-finite objective');
  const result=solveLinearProblem({objective:score.factors.map(factor=>mode==='value' ? 0 : factor/objectiveScale*(mode==='min'?-1:1)),
    bounds,nonnegative:request.nonnegative!==false,integers,allDifferent});
  if (result.status!=='optimal') return {status:result.status};

  // Independently check the proposed vector with the workbook formula engine before enabling writes.
  const updates = new Map<string,number>();
  for (const [index,cell] of variables.entries()) {
    const value=result.values[index];
    if (value===undefined || !Number.isFinite(value)) return {status:'unverified'};
    updates.set(cell,value);
  }
  const modeled = new Map(ast.worksheets);
  const sourceSheet: import('../spreadsheet/calculationTypes.js').CalculationSheet = current.model;
  const cells = sourceSheet.cells.filter(cell=>!updates.has(cell.reference));
  for (const [reference,value] of updates) cells.push({reference,...parseXlsxCellReference(reference),content:{kind:'number',value}});
  modeled.set(current.sheet.id,{...current.model,cells});
  const references = new Map<string,[string,string]>();
  const targetRef={sheetId:current.sheet.id,cell:objective};
  const readRef=(ref:Ref)=>references.set(ref.sheetId+'!'+ref.cell,[ref.sheetId,ref.cell]);
  readRef(targetRef);
  for (const {rules} of groups) for (const rule of rules) {
    readRef(rule.left);
    if (rule.right && typeof rule.right!=='number') readRef(rule.right);
  }
  if (result.values.some(value=>!Number.isFinite(value) || request.nonnegative!==false && value< -1e-7)) return {status:'unverified'};
  const options={references:[...references.values()],preserveUnavailable:false,skipDataTables:true,...optionalField('formulaEnvironment', formulaEnvironment)};
  const before=calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings ?? [],{...options,references:[[current.sheet.id,objective]]});
  const calculated=calculateXlsxModel(ast.workbook,modeled,ast.sharedStrings ?? [],options);
  const read=(ref:Ref)=>{
    const value=calculated.value(ref.sheetId,ref.cell);
    return value?.kind==='blank' ? 0 : value?.kind==='number' && Number.isFinite(value.value) ? Number(value.value) : NaN;
  };
  const optimum=read(targetRef);
  const original=before.value(current.sheet.id,objective);
  if (!Number.isFinite(optimum) || !closeEnough(optimum,score.offset+score.factors.reduce((total,factor,index)=>total+factor*itemAt(result.values, index),0))
      || mode==='value' && !closeEnough(optimum,target)
      || !groups.every(({op,rules})=>op==='different'
        ? new Set(rules.map(rule=>read(rule.left))).size===rules.length && rules.every(rule=>valid(rule,read))
        : rules.every(rule=>valid(rule,read)))) return {status:'unverified'};
  const values=variables.map((cell,index)=>({cell,before:current.cells.get(cell)?.content?.kind==='number'
    ? current.cells.get(cell)?.content?.value : null,after:result.values[index]}));
  return {status:'optimal',objective,optimum,original:original?.kind==='number' ? original.value : null,values,
    constraints:groups.map(({rules})=>rules.map(rule=>({cell:rule.left.cell,op:rule.op,value:read(rule.left),
      right:typeof rule.right==='number' || rule.right===undefined ? rule.right : read(rule.right)}))),
    commands:values.filter(value=>value.before!==value.after).map(({cell,after})=>({kind:'sheet.setTypedCell',sheetId:current.sheet.id,cell,
      content:{kind:'number',value:after}}))};

  function activeCell(ref: Ref): string {
    if (ref.sheetId!==activeId) throw new Error('Changing cells must be on the active worksheet');
    return ref.cell;
  }
  function refs(source: string, sheet: SheetContext, limit: number): Ref[] {
    const resolved=resolveXlsxReference(parseXlsxFormula(source),sheet,undefined,referenceContext,new Set<string>(),undefined);
    if (!isList(resolved) || !resolved.length) throw new Error(`Enter a valid cell or range: ${source}`);
    return expand(resolved,limit);
  }
  function expand(areas: Area[], limit: number): Ref[] {
    const count=areas.reduce((size,area)=>size+xlsxAreaSize(area),0);
    if (count>limit) throw new Error(`Solver range exceeds ${limit} cells`);
    return areas.flatMap(area=>{
      const refs: Ref[]=[];
      for (let row=area.top; row<=area.bottom; row++) for (let column=area.left; column<=area.right; column++) {
        refs.push({sheetId:area.sheetId,cell:address({row,column})});
      }
      return refs;
    });
  }
  function cellExpression(ref: Ref): Affine {
    const index=ref.sheetId===activeId ? variableIndex.get(ref.cell) : undefined;
    if (index!==undefined) {
      const basis=zero();
      basis.factors[index]=1;
      return basis;
    }
    const key=ref.sheetId+'!'+ref.cell;
    const memo=cache.get(key);
    if (memo) return memo;
    if (evaluating.has(key)) throw new Error(`Solver encountered a circular dependency at ${ref.cell}`);
    if (evaluating.size>128 || ++expanded>8_000) throw new Error('The Solver dependency graph exceeds the calculation limit');
    const sheet=byId.get(ref.sheetId);
    if (!sheet) throw new Error('A referenced worksheet is unavailable');
    const cell=sheet.cells.get(ref.cell);
    if (cell) evaluating.add(key);
    try {
      let value: Affine;
      if (cell?.formula && formulaKinds.has(cell.formula.kind)) {
        const expression=formulaText(cell);
        if (!expression) throw new Error(`Solver cannot read the formula in ${ref.cell}`);
        const numeric=scalar(derive(parseXlsxFormula(expression),sheet,cell,0));
        value=numeric.blank ? zero() : numeric;
      } else if (!cell?.formula && !cell?.formulaMembership && !cell?.metadata) {
        const content=cell?.content;
        if (!content || content.kind==='blank') value={...zero(),blank:true};
        else if (content.kind==='number' && numeric(content.value)) value=zero(content.value);
        else throw new Error(`Solver formula references a non-numeric cell: ${ref.cell}`);
      } else throw new Error(`Solver cannot vary a data table or array formula: ${ref.cell}`);
      cache.set(key,value);
      return value;
    } finally { evaluating.delete(key) }
  }
  function derive(node: Formula, sheet: SheetContext, location: Coordinate, depth: number): Affine[] {
    if (depth>96 || ++expanded>8_000) throw new Error('The Solver expression exceeds the calculation limit');
    const deriveHere=(child:Formula)=>derive(child,sheet,location,depth+1);
    if (isReferenceExpression.has(node.kind)) {
      const areas=resolveXlsxReference(node,sheet,location,referenceContext,new Set<string>(),undefined);
      if (isList(areas) && areas.length) return expand(areas,1_000).map(cellExpression);
      if (node.kind==='name') {
        const scoped=resolveXlsxName(node,sheet,referenceContext);
        if (scoped?.expression && areas===undefined) return derive(scoped.expression,scoped.target,location,depth+1);
      }
      throw new Error('The linear method requires local, finite worksheet ranges');
    }
    if (node.kind==='number') return [zero(node.value)];
    if (node.kind==='group') return deriveHere(node.expression);
    if (node.kind==='percent') return [scale(scalar(deriveHere(node.operand)),0.01)];
    if (node.kind==='unary' && (node.operator==='+' || node.operator==='-')) return [scale(scalar(deriveHere(node.operand)),node.operator==='-'?-1:1)];
    if (node.kind==='binary') {
      const left=scalar(deriveHere(node.left)), right=scalar(deriveHere(node.right));
      if (node.operator==='+') return [sum(left,right)];
      if (node.operator==='-') return [sum(left,scale(right,-1))];
      if (node.operator==='*') return [product(left,right)];
      if (node.operator==='/' && !variable(right) && right.offset!==0) return [scale(left,1/right.offset)];
      if (node.operator==='^' && !variable(right)) {
        if (right.offset===1) return [left];
        if (right.offset===0) return [zero(1)];
        if (!variable(left)) return [zero(left.offset**right.offset)];
      }
    }
    if (node.kind==='call') {
      const name=node.name?.toUpperCase();
      if (name==='SUM' || name==='AVERAGE' || name==='PRODUCT' || name==='SUMPRODUCT') {
        const args=node.arguments.map(deriveHere);
        const flat=args.flat().filter(value=>!value.blank);
        if (name==='SUM') return [flat.reduce(sum,zero())];
        if (name==='AVERAGE' && flat.length) return [scale(flat.reduce(sum,zero()),1/flat.length)];
        if (name==='PRODUCT') return [flat.reduce(product,zero(1))];
        const first=args[0];
        if (name==='SUMPRODUCT' && first && args.every(arg=>arg.length===first.length)) {
          return [first.reduce((acc,_,index)=>sum(acc,args.reduce((productSoFar,row)=>product(productSoFar,itemAt(row, index)),zero(1))),zero())];
        }
      }
    }
    throw new Error(`The linear method does not support ${'name' in node ? node.name : 'operator' in node ? node.operator : node.kind} in this model`);
  }
}

function fieldText(value: unknown, label: string): string {
  if (typeof value!=='string' || !value.trim() || value.length>2_000) throw new Error(`${label} is required`);
  return value.trim();
}
function normalizeAddress(value: unknown): string {
  const source=fieldText(value,'Objective cell');
  return address(parseXlsxCellReference(source.replaceAll('$','').toUpperCase()));
}
function finiteText(value: unknown, label: string): number {
  const source=fieldText(value,label);
  const parsed=Number(source);
  if (!numberPattern.test(source) || !Number.isFinite(parsed)) throw new Error(`${label} must be a finite number`);
  return parsed;
}
function scalar(values: Affine[]): Affine {
  if (values.length!==1) throw new Error('Use a single numeric result inside the objective or a constraint cell');
  return itemAt(values, 0);
}
function valid(rule: Constraint, read: (ref: Ref)=>number): boolean {
  const left=read(rule.left);
  if (!Number.isFinite(left)) return false;
  if (rule.op==='binary') return left===0 || left===1;
  if (rule.op==='integer' || rule.op==='different') return Number.isSafeInteger(left);
  if(rule.right===undefined)return false;
  const right=typeof rule.right==='number' ? rule.right : read(rule.right);
  if (!Number.isFinite(right)) return false;
  return closeEnough(left,right) || rule.op==='le' && left<right || rule.op==='ge' && left>right;
}
