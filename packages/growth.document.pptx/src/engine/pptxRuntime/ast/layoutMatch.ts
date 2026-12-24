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
import { masterPlaceholderType, matchPptxSlot, type PptxPlaceholder } from './placeholder.js';

type Drawing = { id: string; placeholder?: PptxPlaceholder };
type Layout = { name?: string; type?: string; partPath: string; master?: { partPath: string };
  elements: readonly Drawing[] };
type Presentation = { layouts: readonly Layout[]; slides: readonly {
  layout?: { partPath: string }; master?: { partPath: string } }[] };

const identity = (part:Layout) => ({ name:part.name, type:part.type, partPath:part.partPath, masterPartPath:part.master?.partPath });
const normalized = (name?: string) => name?.trim().toLowerCase();

// A shared path or display name does not establish identity across archives.
// Prefer the insertion master's layouts. Never invent an index mapping for an
// unmatched placeholder. Its local content and position must remain explicit.
export function pptxLayoutMatches(source:Presentation, target:Presentation, position:number, preferExisting=false) {
  const anchor = target.slides[position-1] ?? target.slides[position];
  const preferred = target.layouts.filter(layout=>layout.master?.partPath===anchor?.master?.partPath);
  const choices = preferred.length ? preferred : target.layouts;
  const matches = new Map<string,ReturnType<typeof match>>();
  function match(input: Layout) {
    const slots = input.elements.flatMap(e => e.placeholder && e.placeholder.index !== 0xffffffff ? [{ id: e.id, placeholder: e.placeholder }] : []);
    const ranked = choices.map(layout=>{
      const bindings = slots.map(e=>{
        const slot = e.placeholder;
        const candidate = matchPptxSlot(slot,layout.elements,shape=>shape.placeholder,'layout');
        const target = candidate.shape;
        const compatible = target?.placeholder && masterPlaceholderType(target.placeholder.type)===masterPlaceholderType(slot.type);
        return { id:e.id, role:slot.type, index:slot.index ?? 0,
          ...(compatible ? {targetId:target.id} : {reason:candidate.ambiguous.length ? 'ambiguous' : target ? 'role-mismatch' : 'missing'}) };
      });
      const unmatched = bindings.filter(b=>!('targetId' in b)).length;
      const type = (input.type ?? 'cust')===(layout.type ?? 'cust');
      const name = !!input.name && normalized(input.name)===normalized(layout.name);
      const active = anchor?.layout?.partPath===layout.partPath;
      return { layout, bindings, unmatched, type, name, active };
    });
    ranked.sort((a,b)=>Number(b.type)-Number(a.type) || a.unmatched-b.unmatched ||
      Number(b.name)-Number(a.name) || Number(b.active)-Number(a.active));
    const same = preferExisting && target.layouts.find(l=>l.partPath===input.partPath);
    const best = ranked[0];
    const layout = same || best?.layout;
    const selected = ranked.find(candidate=>candidate.layout===layout);
    return { source:identity(input), target:layout && identity(layout),
      reason:same ? 'existing' : !selected ? 'no-layout' : selected.type && selected.name ? 'type-name' :
        selected.type ? 'type' : selected.name ? 'name' : 'fallback',
      unmatched:selected?.unmatched ?? slots.length, bindings:selected?.bindings ?? [] };
  }
  for (const layout of source.layouts) matches.set(layout.partPath,match(layout));
  return matches;
}
