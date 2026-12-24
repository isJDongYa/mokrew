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
import { AsyncLocalStorage } from 'node:async_hooks';

// A child workbook can have lower limits of its own. The enclosing read must
// also bound the combined cost of all child packages and repeated references.
const defaults = {
  maxChildArchives: 512,
  maxExpandedBytes: 1024 * 1024 * 1024,
  maxNumericCharacters: 256,
  maxDepth: 512,
  maxRelationships: 250_000,
  maxReferencesPerTarget: 20_000,
  maxRelationshipDepth: 512,
};
function isLimit(key: string): key is keyof typeof defaults {
  return Object.hasOwn(defaults, key);
}
export type OoxmlReadLimits = Partial<typeof defaults>;
type Options = { limits?: OoxmlReadLimits; signal?: AbortSignal };

class ReadBudget {
  private readonly limits: typeof defaults;
  private archives = 0;
  private expanded = 0;
  private failure?: RangeError;
  constructor(private readonly options: Options) {
    this.limits = { ...defaults };
    for (const [key,value] of Object.entries(options.limits ?? {})) {
      if (!isLimit(key) || !Number.isSafeInteger(value) || value < 0 || !value && key !== 'maxChildArchives') {
        throw new TypeError('Invalid OOXML read budget ' + key);
      }
      this.limits[key] = Math.min(value,defaults[key]);
    }
  }
  checkpoint() {
    this.options.signal?.throwIfAborted();
    if (this.failure) throw this.failure;
  }
  private check(key: keyof typeof defaults, actual: number, part: string) {
    if (actual <= this.limits[key]) return;
    this.failure ??= new RangeError('OOXML ' + (key === 'maxDepth' ? 'XML depth' : key) + ' limit exceeded in ' + part + ' [' + key + ']' + ' (' + actual + ' > ' + this.limits[key] + ')');
    throw this.failure;
  }
  archive() {
    this.checkpoint();
    this.check('maxChildArchives',this.archives++,'embedded package');
  }
  expand(part: string, size: number) {
    this.checkpoint();
    this.expanded += size;
    this.check('maxExpandedBytes',this.expanded,part);
  }
  element(part: string, depth: number, number: number) {
    if ((number & 255) === 0) this.checkpoint();
    this.check('maxDepth',depth,part);
  }
  attribute(part: string, value: string) {
    if (value.length > this.limits.maxNumericCharacters && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?%?$/u.test(value)) {
      this.check('maxNumericCharacters',value.length,part);
    }
  }
  graph(sets: readonly { sourcePart:string; relationships:readonly { resolvedTarget?:string; targetMode:string }[] }[]) {
    const edges = new Map<string,string[]>(), counts = new Map<string,number>();
    let total = 0;
    for (const set of sets) {
      this.checkpoint();
      const targets: string[] = [];
      for (const relation of set.relationships) {
        this.check('maxRelationships',++total,set.sourcePart);
        if (relation.targetMode !== 'Internal' || !relation.resolvedTarget) continue;
        const target = relation.resolvedTarget.replace(/[?#].*$/u,'');
        const n = (counts.get(target) ?? 0)+1;
        this.check('maxReferencesPerTarget',n,target);
        counts.set(target,n);
        targets.push(target);
      }
      edges.set(set.sourcePart,targets);
    }
    // Master/layout and notes/slide pairs intentionally point back at each
    // other. Visit once, including disconnected components, without recursion.
    const seen = new Set<string>();
    for (const start of ['',...edges.keys()]) {
      if (seen.has(start)) continue;
      const queue = [{part:start,depth:0}];
      seen.add(start);
      for (const {part,depth} of queue) {
        this.checkpoint();
        this.check('maxRelationshipDepth',depth,part);
        for (const child of edges.get(part) ?? []) if (!seen.has(child)) {
          seen.add(child);
          queue.push({ part:child,depth:depth+1 });
        }
      }
    }
  }
}
const storage = new AsyncLocalStorage<ReadBudget>();
export const activeOoxmlBudget = () => storage.getStore();
export function withOoxmlReadBudget<T>(options: Options, run: (budget:ReadBudget)=>T): T {
  const budget = new ReadBudget(options);
  return storage.run(budget,()=>{
    budget.checkpoint();
    try { return run(budget) }
    finally { budget.checkpoint() }
  });
}

export async function withOoxmlReadBudgetAsync<T>(options: Options, run: (budget: ReadBudget) => Promise<T>): Promise<T> {
  const budget = new ReadBudget(options);
  return storage.run(budget, async () => {
    budget.checkpoint();
    try { return await run(budget) }
    finally { budget.checkpoint() }
  });
}
