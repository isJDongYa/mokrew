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
import type { CalculationIssue, FormulaValue, Graph, FormulaBinding, NumericValue } from './calculationTypes.js';

const maximumFormulaPasses=200_000;

export function calculateXlsxNumericIterations(
  settings: { iterate?:boolean; iterationCount?:number; iterationDelta?:number } | undefined,
  active: string[], graph: Graph, reverseGraph: Graph, formulas: Pick<Map<string, FormulaBinding>, 'has' | 'get'>,
  initial: ReadonlyMap<string, FormulaValue>, evaluate: (key:string,previous:Map<string,NumericValue>)=>FormulaValue,
  commit: (key:string,value:NumericValue)=>void, diagnose: (issue:CalculationIssue)=>void, signal?: AbortSignal,
) {
  if (!settings?.iterate || !active.length) return;
  const keys = new Set<string>();
  const order: string[] = [];
  // Walk the actual referenced formula graph without consuming the JavaScript call stack.
  for (const root of active) {
    signal?.throwIfAborted();
    if(keys.has(root)) continue;
    keys.add(root);
    const stack=[{key:root,index:0,edges:graph.get(root)??[]}];
    while(stack.length) {
      const item=itemAt(stack,stack.length-1);
      const next=item.edges[item.index++];
      if(next===undefined) {order.push(item.key);stack.pop();continue}
      if(!formulas.has(next)||keys.has(next)) continue;
      keys.add(next);
      stack.push({key:next,index:0,edges:graph.get(next)??[]});
    }
  }

  const seen=new Set<string>();
  const cycles: string[][]=[];
  for (const root of order.reverse()) {
    if(seen.has(root)) continue;
    const group: string[]=[];
    const todo=[root];
    seen.add(root);
    while(todo.length) {
      const key=todo.pop();
      if (key===undefined) break;
      group.push(key);
      for(const next of reverseGraph.get(key)??[]) {
        if(!keys.has(next)||seen.has(next)) continue;
        seen.add(next);
        todo.push(next);
      }
    }
    if(group.length>1 || graph.get(root)?.includes(root)) cycles.push(group);
  }

  const maxIteration=settings.iterationCount??100;
  const tolerance=settings.iterationDelta??0.001;
  let budget=maximumFormulaPasses;
  for(const group of cycles.reverse()) {
    if(group.some(key=>{
      const formula=formulas.get(key);
      return !formula?.ast || !['normal','shared'].includes(formula.cell.formula.kind);
    })) continue;
    const count=Math.min(maxIteration,Math.floor(budget/group.length));
    if (!Number.isSafeInteger(count)||count<1) {
      diagnose?.({kind:'iteration-limit',cell:itemAt(group, 0),code:'XLSX_ITERATION_BUDGET',iterations:0});
      continue;
    }
    let previous=new Map<string, NumericValue>(group.map(key=>{
      const value=initial.get(key);
      return [key,value?.kind==='number'?value:{kind:'number',value:0}];
    }));
    let valid=true,converged=false,lastDelta: number | undefined;
    for(let iteration=0;iteration<count;iteration++){
      signal?.throwIfAborted();
      const output=new Map<string,NumericValue>();
      let change=0;
      budget-=group.length;
      for(const key of group) {
        const value=evaluate(key,previous);
        if(value?.kind!=='number'||!Number.isFinite(value.value)){valid=false;break}
        output.set(key,value);
        change=Math.max(change,Math.abs(value.value-(previous.get(key)?.value??0)));
      }
      if(!valid) break;
      previous=output;
      lastDelta=change;
      if(change<=tolerance) {converged=true;break;}
    }
    if(valid && !converged) diagnose?.({kind:'iteration-limit',cell:itemAt(group, 0),
      code:count<maxIteration?'XLSX_ITERATION_BUDGET':'XLSX_ITERATION_LIMIT',
      iterations:count,...optionalField('delta', lastDelta),tolerance,members:group.length});
    if(valid) for(const [key,value] of previous) commit(key,value);
  }
}
