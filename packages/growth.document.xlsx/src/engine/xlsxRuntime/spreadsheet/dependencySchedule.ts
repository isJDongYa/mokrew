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
import { itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import { parseXlsxCellReference, formatXlsxCellReference } from './cellReference.js';
import { xlsxAreaContains } from './formulaAreas.js';

type Graph = ReadonlyMap<string, readonly string[]>;
type Area = {sheetId:string; top:number; bottom:number; left:number; right:number};
type Intervals = ReadonlyMap<string, readonly {key:string; area:Area}[]>;

export function canonicalCell(reference: string) {
  return formatXlsxCellReference(parseXlsxCellReference(reference.replaceAll('$', '')));
}
export function cellKey(sheetId: string, reference: string) {
  return sheetId + '!' + reference;
}

// Build the reverse side privately. A cancellation must never publish half
// of a formula rebind or mutate the previous revision's adjacency lists.
export function reverseDependencies(graph: Graph, signal?: AbortSignal) {
  const index = new Map<string, string[]>();
  let count = 0;
  for (const [formula, dependencies] of graph) {
    if ((count++ & 1023) === 0) signal?.throwIfAborted();
    for (const address of dependencies) {
      const prior = index.get(address);
      if (prior) prior.push(formula);
      else index.set(address,[formula]);
    }
  }
  const result = new Map<string,readonly string[]>();
  for (const [key,values] of index) result.set(key,Object.freeze([...new Set(values)].sort()));
  signal?.throwIfAborted();
  return result;
}

export function formulaDependents(key:string, reverse:Graph, wide:Intervals) {
  const split = key.lastIndexOf('!');
  const ranges = wide.get(key.slice(0,split));
  if (!ranges?.length) return reverse.get(key) ?? Object.freeze([]);
  const cell = parseXlsxCellReference(key.slice(split+1));
  const found = new Set(reverse.get(key));
  for (const {key:dependent,area} of ranges)
    if (xlsxAreaContains(area,cell.row,cell.column)) found.add(dependent);
  return Object.freeze([...found].sort());
}

export function affectedFormulaCells(references:readonly (readonly [string,string])[], reverse:Graph,
  wide:Intervals, signal?:AbortSignal) {
  if (!isList(references)) throw new TypeError('XLSX affectedBy references must be an array');
  const pending = new Set(references.map(([sheet,ref])=>cellKey(sheet,canonicalCell(ref))));
  let count = 0;
  // Set iteration visits keys added during traversal exactly once, including
  // a merge reached via multiple predecessors and a cycle back to a root.
  for (const address of pending) {
    if ((count++ & 1023) === 0) signal?.throwIfAborted();
    for (const next of formulaDependents(address,reverse,wide)) pending.add(next);
  }
  return Object.freeze([...pending].sort());
}

// Visit only requested formulas. A reference on a lazy, unselected branch
// must not force evaluation. Cycles are left to the iterative evaluator.
export function executionOrder(active: readonly string[], graph: Graph, signal?:AbortSignal) {
  const pending = new Set(active);
  const ordered: string[] = [];
  const visit = (key:string) => ({key,index:0,edges:graph.get(key) ?? []});
  let work = 0;
  for (const root of active) {
    if (!pending.delete(root)) continue;
    const stack = [visit(root)];
    while (stack.length) {
      if ((work++ & 1023) === 0) signal?.throwIfAborted();
      const top = stack.at(-1);
      if (!top) break;
      if (top.index === top.edges.length) {
        ordered.push(top.key);
        stack.pop();
      } else {
        const key = itemAt(top.edges, top.index++);
        if (pending.delete(key)) stack.push(visit(key));
      }
    }
  }
  return ordered;
}

// A partial calculation can reach a long *unchanged* chain via a join. Do
// not use the last cached value or force every unselected IF arm to compute.
// Only scalar arithmetic with unconditional, local references is eligible.
export function demandedPredecessors(root:string, graph:Graph, state:ReadonlyMap<string,string>,
  eligible:(cell:string)=>boolean, signal?:AbortSignal) {
  const nodes = new Set<string>([root]);
  for (const key of nodes) {
    if ((nodes.size & 1023) === 0) signal?.throwIfAborted();
    if (!eligible(key)) return [];
    for (const dependency of graph.get(key) ?? []) {
      if (!graph.has(dependency) || state.get(dependency) === 'done') continue;
      if (state.has(dependency)) return [];
      nodes.add(dependency);
    }
  }
  if (nodes.size < 2) return [];
  const order = executionOrder([...nodes],graph,signal);
  const ready = new Set<string>();
  for (const key of order) {
    // Keep cycles with the evaluator, including its iterative calculation mode.
    if (graph.get(key)?.some(child=>nodes.has(child) && !ready.has(child))) return [];
    ready.add(key);
  }
  return order;
}
