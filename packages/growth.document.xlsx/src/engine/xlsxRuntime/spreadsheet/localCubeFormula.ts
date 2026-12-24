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
import { cubeKey, type CubeMember, type LocalCube } from './localCubeModel.js';

export const localCubeFunctions = new Set(['CUBEKPIMEMBER', 'CUBEMEMBER', 'CUBEMEMBERPROPERTY',
  'CUBERANKEDMEMBER', 'CUBESET', 'CUBESETCOUNT', 'CUBEVALUE']);

type ScalarValue = {kind: 'text'; value: string} | {kind: 'number'; value: number} | {kind: 'boolean'; value: boolean};
type ErrorValue = {kind: 'error'; code: string};
type CubeValue = ScalarValue | ErrorValue;
import type { FormulaValue as Input } from './calculationTypes.js';
type Tuple = CubeMember[];
type Token = {cube: LocalCube; tuples: Tuple[]; kind: 'member' | 'set'};
const error = (code: string): ErrorValue => ({kind: 'error', code});
const text = (value: string): ScalarValue => ({kind: 'text', value});
const number = (value: number): ScalarValue => ({kind: 'number', value});
const tupleCaption = (tuple: Tuple) => tuple.at(-1)?.caption ?? '';
const maxTuples = 512;

export function createXlsxLocalCubeEvaluator(resolve: (connection: string) => LocalCube | undefined) {
  const tokens = new WeakMap<Input, Token>();
  const collator = new Intl.Collator('und', {sensitivity: 'base'});
  let work = 20_000_000;
  const tokenValue = (caption: string, cube: LocalCube, tuples: Tuple[], kind: Token['kind']): ScalarValue => {
    const result = Object.freeze(text(caption));
    tokens.set(result, {cube, tuples, kind});
    return result;
  };
  function tupleInput(cube: LocalCube, input: Input): Tuple | undefined {
    const token = tokens.get(input);
    if (token) return token.cube === cube && token.kind === 'member' ? token.tuples[0] : undefined;
    if (input.kind === 'text') return parseTuple(cube, input.value);
    const values = arrayItems(input);
    if (!values?.length || values.length > 25) return;
    const tuples = values.map(item => tupleInput(cube, item));
    return tuples.every((tuple): tuple is Tuple => tuple !== undefined) ? joinTuple(tuples.flat()) : undefined;
  }
  function setInput(cube: LocalCube, input: Input): Tuple[] | undefined {
    const token = tokens.get(input);
    if (token) return token.cube === cube ? token.tuples : undefined;
    if (input.kind === 'text') return parseSet(cube, input.value);
    const values = arrayItems(input);
    if (!values || values.length > maxTuples) return;
    const sets = values.filter(value => value.kind !== 'blank').map(value => setInput(cube, value));
    return sets.every((set): set is Tuple[] => set !== undefined) ? compatibleSet(sets.flat()) : undefined;
  }
  function valueOf(cube: LocalCube, slicers: Tuple[][]): number | null | undefined {
    const all = slicers.flat();
    const explicit = new Set(all.flatMap(tuple => tuple.filter(member => member.measure)));
    if (explicit.size > 1) return;
    const measure = explicit.values().next().value ?? cube.defaultMeasure;
    const callerTuples = slicers.filter(set => set.length === 1).flat().flat().filter(member => !member.measure);
    if (callerTuples.some((member, index) => callerTuples.slice(0, index)
      .some(other => other.group === member.group && !isAncestor(member, other) && !isAncestor(other, member)))) return;
    work -= cube.facts.length * (all.reduce((count, tuple) => count + tuple.length, 0) + 1);
    if (work < 0) throw new RangeError('Local cube calculation work limit');
    let count = 0;
    let total = 0;
    let min = Infinity;
    let max = -Infinity;
    for (const fact of cube.facts) {
      const value = fact.values.get(measure);
      if (value === undefined || !slicers.every(set => set.some(tuple => tuple.every(member =>
        member.measure || isAncestor(fact.coordinates.get(member.group), member))))) continue;
      count++;
      total += value;
      min = Math.min(min, value);
      max = Math.max(max, value);
    }
    const aggregate = measure.measure?.aggregate;
    if (aggregate === 'count') return count;
    if (!count) return null;
    return aggregate === 'average' ? total / count : aggregate === 'min' ? min : aggregate === 'max' ? max : total;
  }
  function sortByMeasure(cube: LocalCube, set: Tuple[], measure: Tuple, direction: number): Tuple[] | undefined {
    const sortable = set.map(tuple => ({tuple, value: valueOf(cube, [[tuple], [measure]])}));
    if (sortable.some(item => item.value === undefined)) return;
    return sortable.sort((a, b) => direction * ((a.value ?? -Infinity) - (b.value ?? -Infinity))).map(item => item.tuple);
  }
  function parseSet(cube: LocalCube, raw: string, depth = 0): Tuple[] | undefined {
    const source = raw.trim();
    if (source.length > 2048 || depth > 8) return;
    const named = cube.sets.get(cubeKey(source));
    if (named) return compatibleSet(named.map(member => [member]));
    const order = /^Order\s*\((.*)\)$/isu.exec(source);
    if (order) {
      const items = splitMdx(order[1]??'');
      if (items?.length !== 3) return;
      const [target, expression, direction] = items;
      if (target===undefined || expression===undefined || direction===undefined) return;
      if (!/^(?:ASC|DESC)$/iu.test(direction)) return;
      const set = parseSet(cube, target, depth + 1);
      const measure = parseTuple(cube, expression);
      return set && measure && sortByMeasure(cube, set, measure, /^ASC$/iu.test(direction) ? 1 : -1);
    }
    const hierarchy = /^(.*)\.(children|members)$/isu.exec(source);
    if (hierarchy) {
      const key = cubeKey(hierarchy[1]??'');
      if (!key) return;
      const parent = cube.members.get(key);
      const children = hierarchy[2]?.toLowerCase() === 'children';
      const list = children
        ? parent && cube.orderedMembers.filter(member => member.parent === parent)
        : cube.orderedMembers.filter(member => cubeKey(member.level ?? '') === key || member.group === key);
      // A leaf has an empty set of children. An unknown hierarchy is not an
      // empty set: returning one would turn a bad selector into a valid zero.
      if (!children && !list?.length && !cube.hierarchyColumns.has(key)) return;
      return list && compatibleSet(list.map(member => [member]));
    }
    if (source.startsWith('{') && source.endsWith('}')) {
      const terms = splitMdx(source.slice(1, -1));
      if (!terms) return;
      if (!terms.length) return [];
      const sets = terms.map(term => parseSet(cube, term, depth + 1));
      return sets.every((set): set is Tuple[] => set !== undefined) ? compatibleSet(sets.flat()) : undefined;
    }
    const tuple = parseTuple(cube, source);
    return tuple ? [tuple] : undefined;
  }
  function evaluate(name: string, args: Input[]): CubeValue | undefined {
    const first = args[0];
    if (name === 'CUBESETCOUNT') {
      if (args.length !== 1) return error('#VALUE!');
      const token = first && tokens.get(first);
      if (first?.kind === 'error') return first;
      // MS-OI29500 §2.1.916. A display caption is neither an MDX set nor
      // a connection name. Consume only a live token from this evaluation.
      return token?.kind === 'set' ? number(token.tuples.length) : error('#N/A');
    }
    const connectionName = stringArg(first);
    const cube = connectionName === undefined ? undefined : resolve(connectionName);
    if (!cube) return;
    const inheritedError = args.find((arg): arg is ErrorValue => arg.kind === 'error');
    if (inheritedError) return inheritedError;
    const expression = args[1];
    if (name === 'CUBEKPIMEMBER') {
      if (args.length < 3 || args.length > 4) return error('#VALUE!');
      const component = intArg(args[2]);
      const kpi = stringArg(expression);
      const member = kpi !== undefined && component !== undefined && cube.kpis.get(cubeKey(kpi))?.get(component);
      if (!member) return error('#N/A');
      const caption = component === 1 ? kpi : `${kpi} ${member.caption}`;
      return tokenValue(optionalCaption(args[3], caption), cube, [[member]], 'member');
    }
    if (name === 'CUBEMEMBER' || name === 'CUBEMEMBERPROPERTY') {
      if (name === 'CUBEMEMBERPROPERTY' && args.length !== 3 || args.length < 2 || args.length > 3) return error('#VALUE!');
      const tuple = expression && tupleInput(cube, expression);
      if (!tuple) return error('#N/A');
      if (name === 'CUBEMEMBER') return tokenValue(optionalCaption(args[2], tupleCaption(tuple)), cube, [tuple], 'member');
      const propertyName = stringArg(args[2]);
      if (tuple.length !== 1 || propertyName === undefined) return error('#VALUE!');
      const member = itemAt(tuple, 0);
      const key = cubeKey(propertyName);
      const value = key === 'member_caption' ? member.caption : key === 'member_unique_name' ? member.name : member.properties.get(key);
      return value === undefined ? error('#N/A') : typeof value === 'number' ? number(value)
        : typeof value === 'boolean' ? {kind: 'boolean', value} : text(value);
    }
    if (name === 'CUBERANKEDMEMBER' || name === 'CUBESET') {
      const ranked = name === 'CUBERANKEDMEMBER';
      if (args.length < (ranked ? 3 : 2) || args.length > (ranked ? 4 : 5)) return error('#VALUE!');
      let set = expression && setInput(cube, expression);
      if (!set) return error('#N/A');
      if (ranked) {
        const rank = intArg(args[2]);
        if (rank === undefined) return error('#VALUE!');
        const tuple = set[rank - 1];
        return tuple ? tokenValue(optionalCaption(args[3], tupleCaption(tuple)), cube, [tuple], 'member') : error('#N/A');
      }
      const sort = args[3]?.kind === 'blank' || !args[3] ? 0 : numericArg(args[3]);
      if (sort === undefined) return error('#VALUE!');
      if (!Number.isInteger(sort) || sort < 0 || sort > 6) return error('#N/A');
      if (sort === 1 || sort === 2) {
        if (!args[4] || args[4].kind === 'blank') return error('#VALUE!');
        const measure = tupleInput(cube, args[4]);
        set = measure && sortByMeasure(cube, set, measure, sort === 1 ? 1 : -1);
        if (!set) return error('#N/A');
      } else if (sort > 2) {
        const compare = sort < 5 ? (a: Tuple, b: Tuple) => collator.compare(tupleCaption(a), tupleCaption(b)) : compareNatural;
        const direction = sort % 2 === 1 ? 1 : -1;
        set = set.slice().sort((a, b) => direction * compare(a, b));
      }
      const caption = stringArg(expression) ?? '';
      return tokenValue(optionalCaption(args[2], caption), cube, set, 'set');
    }
    if (name === 'CUBEVALUE') {
      if (args.length > 255) return error('#VALUE!');
      const slicers = args.slice(1).map(input => {
        const token = tokens.get(input);
        if (token) return token.cube === cube ? token.tuples : undefined;
        const tuple = tupleInput(cube, input);
        return tuple && [tuple];
      });
      if (!slicers.every((set): set is Tuple[] => set !== undefined)) return error('#N/A');
      const result = valueOf(cube, slicers);
      return result === undefined ? error('#N/A') : result === null ? text('')
        : Number.isFinite(result) ? number(result) : error('#NUM!');
    }
    return undefined;
  }
  return (name: string, args: Input[]) => {
    try { return evaluate(name, args); }
    catch (cause) { if (!(cause instanceof RangeError)) throw cause; }
    return undefined;
  };
}

function arrayItems(input: Input): Input[] | undefined {
  if (input.kind === 'array') return input.rows.flat();
  if (input.kind === 'sparse' && input.implicitBlanks === 0) return input.values;
  return undefined;
}
function stringArg(input: Input | undefined): string | undefined {
  if (input?.kind === 'text') return input.value;
  return undefined;
}
function numericArg(input: Input | undefined): number | undefined {
  const value = input?.kind === 'number' ? input.value : input?.kind === 'text' && input.value.trim() ? Number(input.value) : NaN;
  return Number.isFinite(value) ? value : undefined;
}
function intArg(input: Input | undefined): number | undefined {
  const value = numericArg(input);
  return value === undefined ? undefined : Math.trunc(value);
}
function optionalCaption(input: Input | undefined, fallback: string) {
  return stringArg(input) ?? fallback;
}
function isAncestor(member: CubeMember | undefined, ancestor: CubeMember): boolean {
  for (let current = member; current; current = current.parent) if (current === ancestor) return true;
  return false;
}
function compareNatural(left: Tuple, right: Tuple) {
  for (let index = 0; index < left.length; index++) {
    const order = itemAt(left, index).order - itemAt(right, index).order;
    if (order) return order;
  }
  return 0;
}
function compatibleSet(set: Tuple[]): Tuple[] | undefined {
  if (set.length > maxTuples) return;
  const groups = set[0]?.map(member => member.group).sort().join('\u0000');
  return set.every(tuple => tuple.map(member => member.group).sort().join('\u0000') === groups) ? set : undefined;
}
function joinTuple(members: CubeMember[]): Tuple | undefined {
  return new Set(members.map(member => member.group)).size === members.length ? members : undefined;
}
function parseTuple(cube: LocalCube, raw: string): Tuple | undefined {
  const source = raw.trim();
  if (source.length > 2048) return;
  const single = cube.members.get(cubeKey(source));
  if (single) return [single];
  if (!source.startsWith('(') || !source.endsWith(')')) return;
  const terms = splitMdx(source.slice(1, -1));
  if (!terms?.length || terms.length > 25) return;
  const members = terms.map(term => cube.members.get(cubeKey(term)));
  if (members.every((member): member is CubeMember => member !== undefined)) return joinTuple(members);
  return undefined;
}
function splitMdx(source: string): string[] | undefined {
  if (!source.trim()) return [];
  const tokens: string[] = [];
  const stack: string[] = [];
  let insideName = false;
  let start = 0;
  for (let index = 0; index < source.length; index++) {
    const character = source[index];
    if (insideName) {
      if (character === ']' && source[index + 1] === ']') index++;
      else if (character === ']') insideName = false;
    } else if (character === '[') insideName = true;
    else if (character === '(' || character === '{') stack.push(character === '(' ? ')' : '}');
    else if (character === ')' || character === '}') { if (stack.pop() !== character) return; }
    else if (character === ',' && !stack.length) {
      tokens.push(source.slice(start, index).trim());
      start = index + 1;
    }
  }
  if (insideName || stack.length) return;
  tokens.push(source.slice(start).trim());
  return tokens.every(Boolean) ? tokens : undefined;
}
