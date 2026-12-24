import { itemAt } from '@mokrew/contracts/field-values';
import { lexicalXlsxName, xlsxParameterName } from './formulaAreas.js';
import { xlsxReturnsArray } from './functionSignatures.js';
import { distributionStatistics } from './formulaStatistics.js';

export const textAggregates = new Map([['AVERAGEA', 'AVERAGE'], ['MAXA', 'MAX'], ['MINA', 'MIN'],
    ['STDEVA', 'STDEV'], ['STDEVPA', 'STDEVP'], ['VARA', 'VAR'], ['VARPA', 'VARP']]);
export const aggregateFunctions = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'PRODUCT', 'SUMSQ', 'MEDIAN',
    'VAR', 'VAR.S', 'VARP', 'VAR.P', 'STDEV', 'STDEV.S', 'STDEVP', 'STDEV.P', 'DEVSQ', 'GEOMEAN', 'HARMEAN',
    ...textAggregates.keys(), ...distributionStatistics]);

// Shape analysis for newly entered formulas. Never evaluate a cell, call a
// provider or infer ownership from cached values in the surrounding grid.
type Expression = {
  kind:string; value?:unknown; name?:string; namespace?:string; member?:unknown; sheet?:string; workbook?:number | string;
  callee?:Expression; expression?:Expression; arguments?:readonly Expression[];
  left?:Expression; right?:Expression; operator?:string; operand?:Expression;
};
// The same syntax may be a stored scalar expression or an array entry.
// Only value operands of scalar formulas intersect. An aggregate consumes
// a direct range whole, but an operation on that range can require an
// array calculation even when the aggregate returns a single value.
type OperandUse = 'value' | 'area' | 'opaque';
export function scalarFormulaContext(root:Expression) {
  while (root.kind==='group') root=root.expression!;
  let ranges:Set<Expression>|undefined;
  let arrayEntry=false, intersectResult=false;
  function visit(node:Expression, use:OperandUse, reduced:boolean):void {
    const operand = use==='area' ? 'value' : use;
    switch (node.kind) {
      case 'range': case 'axisRange':
        if (use==='value') {
          (ranges ??= new Set()).add(node);
          if (reduced) arrayEntry=true;
        }
        return;
      case 'group': return visit(node.expression!,use,reduced);
      case 'binary':
        visit(node.left!,operand,reduced);
        return visit(node.right!,operand,reduced);
      case 'unary': case 'percent':
        if (node.operator!=='@') visit(node.operand!,operand,reduced);
        return;
      case 'call': {
        if (node.namespace || node.sheet || node.workbook!==undefined || node.member || node.callee) return;
        const args=node.arguments!, name=node.name!;
        if (name==='TRANSPOSE' && args.length===1 && (reduced || node===root)) {
          // A result-level intersection and an argument intersection
          // are distinct. Explicit @ has already stopped the walk.
          if (node===root) intersectResult=true;
          return visit(itemAt(args, 0),'value',true);
        }
        if (aggregateFunctions.has(name)) {
          for (const arg of args) visit(arg,use==='opaque'?'opaque':'area',true);
        } else if (name==='SUMPRODUCT' || name==='ROWS' || name==='COLUMNS' ||
            name==='INDEX' && args.length===3 && args.slice(1).every(arg=>arg.kind==='number' && Number(arg.value)>0)) {
          for (const arg of args) visit(arg,'opaque',true);
        } else if (name==='IF' || name==='IFERROR' || name==='IFNA') {
          for (const arg of args) visit(arg,'opaque',reduced);
        }
      }
    }
  }
  visit(root,'value',false);
  return {ranges,arrayEntry,intersectResult};
}

type Result = 'array' | 'scalar' | { params:string[]; body:Expression; captured:Scope };
type Scope = Map<string,Result>;

export function authoredArrayResult(root:Expression, dynamicContext:boolean):boolean {
  // Recursive or repeated calls can revisit the same lambda many times.
  // Bound inspection independently of calculation, including both arms of IF.
  let remainingCalls=1024;
  const active=new Set<Expression>();
  function shape(node:Expression, scope:Scope, depth:number):Result {
    if (node.kind==='group') return shape(node.expression!,scope,depth);
    if (node.kind==='name') {
      const binding=xlsxParameterName(node);
      return binding ? scope.get(binding) ?? 'scalar' : 'scalar';
    }
    if (node.kind==='binary') return shape(node.left!,scope,depth)==='array' ||
      shape(node.right!,scope,depth)==='array' ? 'array' : 'scalar';
    if (node.kind!=='call' && node.kind!=='invoke') {
      return ['array','range','axisRange','spill','structured'].includes(node.kind) ? 'array' : 'scalar';
    }
    const args=node.arguments!, name=node.name;
    if (node.member) {
      // A direct rich-value selection may itself hold a grid. Inside
      // another expression, a field on a single record is not a range.
      if (node===root || name==='GETFIELDS' || name==='GETFIELDNAMES' || name==='GETFIELDVALUES') return 'array';
      if (shape(itemAt(args, 0),scope,depth)==='array') return 'array';
      return args[1] && ['HASFIELD','SETICON','SETENTITYTEXT','SETNUMBERFORMAT'].includes(name!) &&
        shape(args[1],scope,depth)==='array' ? 'array' : 'scalar';
    }
    const local=node.callee ? shape(node.callee,scope,depth) : scope.get(lexicalXlsxName(name!));
    if (local || node.kind==='invoke') {
      if (typeof local!=='object' || args.length!==local.params.length || depth>=128 || remainingCalls<=0) return 'scalar';
      remainingCalls--;
      const inner=new Map(local.captured);
      local.params.forEach((param,i)=>inner.set(param,shape(itemAt(args, i),scope,depth)));
      if (active.has(local.body)) return 'scalar';
      active.add(local.body);
      const result=shape(local.body,inner,depth+1);
      active.delete(local.body);
      return result;
    }
    if (name==='LET') {
      if (args.length<3 || args.length%2===0) return 'scalar';
      const inner=new Map(scope);
      for (let i=0;i<args.length-1;i+=2) {
        const binding=xlsxParameterName(itemAt(args, i));
        if (!binding) return 'scalar';
        inner.set(binding,shape(itemAt(args, i+1),inner,depth));
      }
      return shape(args.at(-1)!,inner,depth);
    }
    if (name==='LAMBDA' && args.length) {
      const params=args.slice(0,-1).map(xlsxParameterName);
      if (params.some(p=>!p) || new Set(params).size!==params.length) return 'scalar';
      return { params: params as string[],body:args.at(-1)!,captured:new Map(scope) };
    }
    if (xlsxReturnsArray(name!,dynamicContext && !node.namespace)) return 'array';
    // Aggregates consume arrays. Only functions forwarding a result pass
    // its shape to the owner. A scalar or an implicit intersection ends it.
    if (name==='FORMATNUMBER' || name==='VALUETOTEXT' || name==='IF' || name==='IFERROR' || name==='IFNA') {
      return args.some((arg,i)=>(name!=='IF' || i!==0) && shape(arg,scope,depth)==='array') ? 'array' : 'scalar';
    }
    return 'scalar';
  }
  while (root.kind==='group') root=root.expression!;
  // A dynamic anchor can own the result of a range, literal matrix or
  // array expression. Ordinary entries still require a spilling call.
  return (dynamicContext || root.kind==='call' || root.kind==='invoke') && shape(root,new Map(),0)==='array';
}
