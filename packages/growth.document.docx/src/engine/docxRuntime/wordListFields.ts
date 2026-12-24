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
import { formatListCounter } from '@mokrew/docx-shared/list-numbering';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';

type ListLevel = {
  index: number; start: number; format: string; levelText: string; customFormat?: string; legal?: boolean;
  restartAfterLevel?: number | null;
};
type AbstractList = { id: string; name?: string; levels: ListLevel[] };
type ListInstance = { id: string; abstractId: string; levels: ListLevel[] };
export type FieldNumbering = { abstracts: AbstractList[]; instances: ListInstance[] };
type ListParagraph = { numberingId?: string; numberingLevel?: number; listMarker?: { fieldCounters?: (number|undefined)[] } };
type ListInstruction = NonNullable<ReturnType<typeof parseWordFieldInstruction>>;
type Counter = { lastLevel?: number; values: Map<number, number> };
const builtin = new Map<string, ListLevel[]>([
  ['numberdefault', ([
    ['decimal', '%1)'], ['lowerLetter', '%2)'], ['lowerRoman', '%3)'],
    ['decimal', '(%4)'], ['lowerLetter', '(%5)'], ['lowerRoman', '(%6)'],
    ['decimal', '%7.'], ['lowerLetter', '%8.'], ['lowerRoman', '%9.'],
  ] as const).map(([format, levelText], index) => ({ index, start: 1, format: format, levelText: levelText }))],
  ['legaldefault', Array.from({ length: 9 }, (_, index) => ({
    index, start: 1, format: 'decimal', levelText: Array.from({ length: index + 1 }, (_, part) => '%' + (part + 1)).join('.') + '.',
  }))],
  ['outlinedefault', ([
    ['upperRoman', '%1.'], ['upperLetter', '%2.'], ['decimal', '%3.'],
    ['lowerLetter', '%4.'], ['decimal', '(%5)'], ['lowerLetter', '(%6)'],
    ['lowerRoman', '(%7)'], ['lowerLetter', '%8)'], ['lowerRoman', '%9)'],
  ] as const).map(([format, levelText], index) => ({ index, start: 1, format: format, levelText: levelText }))],
]);

export function createWordListFieldCounter(numbering: FieldNumbering | undefined, blocks: ListParagraph[]) {
  const instances = new Map(numbering?.instances.map(instance => [instance.id, instance]));
  const definitionsByName = new Map<string, AbstractList[]>();
  for (const definition of numbering?.abstracts ?? []) {
    if (!definition.name) continue;
    const key = definition.name.toLowerCase();
    definitionsByName.set(key, [...(definitionsByName.get(key) ?? []), definition]);
  }
  let paragraphIndex = -1;
  let nearest: ListParagraph | undefined;
  let lastList: { id: string; levels: ListLevel[] } | undefined;
  const counters = new Map<string, Counter>();

  return (instruction: ListInstruction, location: number | undefined): string | undefined => {
    if (location === undefined || instruction.args.length > 1
      || [...instruction.switches.keys()].some(key => !['l', 's', '*'].includes(key))) return undefined;
    while (paragraphIndex < location) {
      const paragraph = blocks[++paragraphIndex];
      if (!paragraph?.numberingId) continue;
      nearest = paragraph;
      const instance = instances.get(paragraph.numberingId);
      if (instance) {
        const id = 'instance:' + instance.id;
        lastList = { id, levels: instance.levels };
        if (paragraph.listMarker?.fieldCounters) {
          counters.set(id, { lastLevel: paragraph.numberingLevel ?? 0,
            values: new Map(paragraph.listMarker.fieldCounters.flatMap((value, index) => value!==undefined && Number.isSafeInteger(value) ? [[index, value]] : [])) });
        }
      }
    }
    const name = instruction.args[0]?.toLowerCase();
    let list = lastList ?? { id: 'builtin:numberdefault', levels: builtin.get('numberdefault') ?? [] };
    if (name) {
      const definitions = definitionsByName.get(name);
      if (definitions?.length === 1) {
        const definition = itemAt(definitions, 0);
        const instance = nearest?.numberingId ? instances.get(nearest.numberingId) : undefined;
        list = instance?.abstractId === definition.id ? { id: 'instance:' + instance.id, levels: instance.levels }
          : { id: 'definition:' + definition.id, levels: definition.levels };
      } else if (!definitions?.length && builtin.has(name)) list = { id: 'builtin:' + name, levels: builtin.get(name) ?? [] };
      else return undefined;
    }
    const counter = counters.get(list.id) ?? { values: new Map<number, number>() };
    const levelValue = instruction.switches.get('l')?.at(-1);
    const level = typeof levelValue === 'string' && /^[1-9]$/u.test(levelValue) ? Number(levelValue) - 1
      : levelValue === undefined ? counter.lastLevel ?? blocks[location]?.numberingLevel ?? 0 : undefined;
    if (level === undefined) return undefined;
    const byLevel = new Map(list.levels.map(definition => [definition.index, definition]));
    const definition = byLevel.get(level);
    if (!definition?.levelText || ['bullet', 'none'].includes(definition.format)) return undefined;
    const reset = instruction.switches.get('s')?.at(-1);
    const parsed = typeof reset === 'string' && /^\d{1,9}$/u.test(reset) ? Number(reset) : undefined;
    if (reset !== undefined && parsed === undefined) return undefined;
    const previous = counter.values.get(level);
    const count = parsed ?? (previous === undefined ? definition.start : previous + 1);
    if (!Number.isSafeInteger(count)) return undefined;
    counter.values.set(level, count);
    counter.lastLevel = level;
    for (const [index, next] of byLevel) {
      if (index > level && next.restartAfterLevel !== null && level <= (next.restartAfterLevel ?? index - 1)) counter.values.delete(index);
    }
    counters.set(list.id, counter);
    lastList = list;
    return definition.levelText.replace(/%([1-9])/gu, (_whole, placeholder: string) => {
      const index = Number(placeholder) - 1;
      if (index > level) return '';
      const source = byLevel.get(index);
      const value = counter.values.get(index) ?? source?.start ?? 1;
      const format = definition.legal ? 'decimal' : source?.format ?? 'decimal';
      return formatListCounter(value, format, source?.customFormat);
    });
  };
}
