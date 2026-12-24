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
import type { XlsxSourceRelationship as Edge } from './packageSource.js';

type Graph = {
  incoming: Map<string, Edge[]>;
  outgoing: Map<string, Edge[]>;
  cycle: Map<string, string>;
  cycleCount: number;
};
const cache = new WeakMap<readonly Edge[],Graph>();

// A drawing or custom part can legally reference its owner. Annotate strongly
// connected components, without following external addresses or rejecting cycles.
export function relationshipGraph(edges: readonly Edge[]): Graph {
  const cached = cache.get(edges);
  if (cached) return cached;
  const incoming = new Map<string, Edge[]>(), outgoing = new Map<string, Edge[]>();
  const forward = new Map<string,string[]>(), reverse = new Map<string,string[]>();
  const add = <T>(map: Map<string,T[]>, key: string, value: T) => {
    if (!map.has(key)) map.set(key, []);
    map.get(key)?.push(value);
  };
  for (const edge of edges) {
    add(outgoing, edge.source, edge);
    if (edge.mode !== 'Internal') continue;
    const target = itemAt(edge.resolved.split(/[?#]/u, 1), 0);
    add(incoming, target, edge);
    if (edge.issue) continue;
    add(forward, edge.source, target);
    add(reverse, target, edge.source);
  }
  const visited = new Set<string>(), order:string[] = [];
  for (const path of forward.keys()) {
    if (visited.has(path)) continue;
    visited.add(path);
    const stack = [{path,index:0}];
    while (stack.length) {
      const frame = itemAt(stack, stack.length - 1);
      const next = forward.get(frame.path)?.[frame.index++];
      if (next === undefined) {
        order.push(frame.path);
        stack.pop();
      } else if (!visited.has(next)) {
        visited.add(next);
        stack.push({path:next,index:0});
      }
    }
  }
  visited.clear();
  const cycle = new Map<string,string>();
  let cycleCount = 0;
  for (const path of order.reverse()) {
    if (visited.has(path)) continue;
    const component = [path];
    visited.add(path);
    let id = path;
    for (let i = 0; i < component.length; i++) {
      for (const next of reverse.get(itemAt(component, i)) ?? []) {
        if (visited.has(next)) continue;
        visited.add(next);
        component.push(next);
        if (next < id) id = next;
      }
    }
    if (component.length === 1 && !forward.get(path)?.includes(path)) continue;
    for (const member of component) cycle.set(member,id);
    cycleCount++;
  }
  const graph = { incoming, outgoing, cycle, cycleCount };
  cache.set(edges, graph);
  return graph;
}
