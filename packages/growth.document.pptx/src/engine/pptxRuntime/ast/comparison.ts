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
import { optionalField, omitUndefined, itemAt, isList, isObject } from '@mokrew/contracts/field-values';
import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { hasPptxStagedResources, readPptxResourceBytes } from './resourceBytes.js';
import { effectivePptxRun } from './textCascade.js';
import { pptxTimingRecords } from './timingStructure.js';
import { comparePresentationExtensions } from './comparisonExtensions.js';
import { selectSlideByIdOrPage } from './agentView.js';

import type {PresentationSnapshot, PresentationSlide, PresentationDrawing, PresentationCell, PresentationEdit} from '../presentationTypes.js';
import type {PresentationParagraph} from '../presentation/drawingModel.js';

type Deck = PresentationSnapshot['presentation'];
type Drawing = PresentationDrawing;
type Drawings = readonly Drawing[];
type TextOwner = Drawing | PresentationCell;
type Theme = PresentationSlide['theme'];
type Identity = Pick<PresentationSlide,'id'> & Partial<Pick<PresentationSlide,'name'|'elements'|'layout'>> &
  Partial<Pick<Drawing,'bounds'|'type'|'text'|'rows'|'columns'|'resourceId'|'geometry'|'placeholder'|'children'|'chartType'|'title'>>;
type Location = {
  slideId?:string; shapeId?:string; field?:string; basis?:string; requiresConfirmation?:boolean; slideBasis?:string;
  hostKind?:string; partPath?:string; page?:number; previousPage?:number; previousSlideId?:string; previousShapeId?:string;
  paragraph?:number; run?:number; series?:number; role?:string; groupPath?:readonly string[]; cellId?:string;
  previousRange?:{start:number;end:number}; range?:{start:number;end:number};
  name?:string; position?:number; parent?:string; hostShapeId?:string; path?:string; inheritedFromTheme?:string; kind?:string;
  beforeIsFallback?:boolean; afterIsFallback?:boolean;
};
export type ComparisonOptions = {
  slideId?:string; shapeId?:string; page?:number; offset?:number; limit?:number; ignoreStyles?:boolean;
  snapshot?:string; baselineSnapshot?:string;
};
export type Version = { initialSlides?: readonly PresentationSlide[]; sourceDigest?: string; readComments?: boolean; ast: PresentationSnapshot; entries: ReadonlyMap<string, Uint8Array>; snapshot: string; origin: string };
type Match<T extends Identity> = { previous: T; current: T; from: number; to: number; basis: string; moved?: boolean };
type Emit = (kind: string, target: Location, oldValue?: unknown, newValue?: unknown, command?: PresentationEdit) => void;

const digest = (input: string | Uint8Array) => createHash('sha256').update(input).digest('hex');
function hasKey<T extends object>(node:T, key:string):key is keyof T & string {
  return Object.hasOwn(node,key);
}
function property<T extends object>(node:T, key:string) {
  return hasKey(node,key) ? node[key] : undefined;
}
function select<T extends object>(node:T | undefined, keys:string) {
  const subset: Partial<T> = {};
  if (node) for (const key of keys.split(' ')) {
    if (hasKey(node,key) && node[key] !== undefined) subset[key] = node[key];
  }
  return subset;
}
const id = (n: Identity) => n.id;
const body = (n?: TextOwner) => n?.textBody?.paragraphs ?? [];
const members = (n: Identity) => n.elements ?? n.children ?? [];
const text = (n: Identity) => n.text ?? n.rows?.flatMap(r => r.cells.map(c => c.text)).join('\n') ?? n.title ?? '';
const styleKeys = 'fontFamily resolvedFontFamily fontSize fontRoles textPaint color transparency bold italic underline strike baseline spacing language kerning capitalization';
const semanticPaint = (value: unknown): unknown => {
  if (isList(value)) return value.map(semanticPaint);
  if (!isObject(value)) return value;
  const nested = 'textPaint' in value ? value.textPaint : undefined;
  const alias = ('scheme' in value ? value.scheme : undefined) ??
    (nested && typeof nested === 'object' && 'scheme' in nested ? nested.scheme : undefined);
  return Object.fromEntries(Object.entries(value).filter(([k]) => k !== 'resolvedFontFamily' &&
    !(alias && k === 'color')).map(([k, v]) => [k, semanticPaint(v)]));
};
const styles = (node?: object) => select(node, styleKeys);
const shapeKey = (n: Identity) => [n.type, n.placeholder?.type, n.placeholder?.index, n.geometry?.preset, n.chartType, n.rows?.length, n.columns?.length];
type Structure = [ReturnType<typeof shapeKey>, string | undefined, Structure[]];
const structure = (n: Identity): Structure => [shapeKey(n), n.layout?.type, members(n).map(structure)];
const anchor = (n: Identity) => JSON.stringify([structure(n), n.bounds, members(n).map(m => m.bounds)]);
// Identical repeated slide bodies share only the digest of their exact
// signature within this call. Resource bytes are still read on each side.
function fingerprint(n: Identity, version: Version, digests:Map<string,string>): string {
  const image = n.resourceId && readPptxResourceBytes(version.ast, version.entries, n.resourceId);
  const signature = JSON.stringify([shapeKey(n), text(n), image ? digest(image) : undefined,
    members(n).map(m => fingerprint(m, version, digests))]);
  if (signature.length > 2048) return digest(signature);
  const known = digests.get(signature);
  if (known) return known;
  const value = digest(signature);
  if (digests.size < 256) digests.set(signature, value);
  return value;
}

// Only the relative order of matched nodes counts. An insertion alone cannot
// move every following slide. Mark indices outside a longest increasing subsequence.
function moves(matches: Match<Identity>[]) {
  const tails: number[] = [], parent: number[] = [];
  for (const [i, match] of matches.entries()) {
    let a = 0, b = tails.length;
    while (a < b) {
      const mid = (a + b) >>> 1;
      if (itemAt(matches, itemAt(tails, mid)).from < match.from) a = mid + 1;
      else b = mid;
    }
    parent[i] = tails[a - 1] ?? -1;
    tails[a] = i;
    match.moved = true;
  }
  for (let i = tails.at(-1) ?? -1; i >= 0; i = itemAt(parent, i)) itemAt(matches, i).moved = false;
}

function align<T extends Identity>(old: readonly T[], next: readonly T[], base: Version, live: Version, lineage: boolean, kind: string, target: Location, emit: Emit, selectedSlide?: string) {
  const a = new Set(old.keys()), b = new Set(next.keys()), pairs: Match<T>[] = [];
  function index(nodes: readonly T[], indices: Set<number>, key: (n: Identity) => string) {
    const map = new Map<string, number[]>();
    for (const i of indices) {
      const k = key(itemAt(nodes, i));
      const list = map.get(k) ?? [];
      list.push(i); map.set(k, list);
    }
    return map;
  }
  function pair(from: number, to: number, basis: string) {
    pairs.push({ previous: itemAt(old, from), current: itemAt(next, to), from, to, basis });
    a.delete(from); b.delete(to);
  }
  // Empty rectangles often have identical content. Only refine a tied bucket
  // if the *entire* set of positions is a bijection within the same parent.
  // Do not guess from proximity, ordinal, or a leftover singleton after a move.
  function matchPositions(xs: number[], ys: number[]) {
    if (xs.length < 2 || xs.length !== ys.length) return false;
    const positions = new Map<string, number>();
    const identities = new Map<string, number>();
    for (const to of ys) {
      const n = itemAt(next, to);
      if (!n.bounds) return false;
      const key = anchor(n);
      if (positions.has(key)) return false;
      positions.set(key, to);
      if (n.id && n.name) identities.set(JSON.stringify([n.id, n.name]), to);
    }
    const resolved: [number, number][] = [];
    for (const from of xs) {
      const n = itemAt(old, from);
      if (!n.bounds) return false;
      const key = anchor(n), to = positions.get(key);
      if (to === undefined) return false;
      // An unchanged native identity elsewhere can mean two objects swapped
      // places. Geometry alone cannot disambiguate that edit.
      const named = identities.get(JSON.stringify([n.id, n.name]));
      if (named !== undefined && named !== to) return false;
      positions.delete(key);
      resolved.push([from, to]);
    }
    for (const [from, to] of resolved) pair(from, to, 'content-and-position');
    return true;
  }
  function match(basis: string, left: (n: Identity) => string, right = left, ambiguous = false) {
    const leftKeys = index(old, a, left), rightKeys = index(next, b, right);
    for (const key of new Set([...leftKeys.keys(), ...rightKeys.keys()])) {
      const xs = leftKeys.get(key) ?? [], ys = rightKeys.get(key) ?? [];
      if (key && xs.length === 1 && ys.length === 1) {
        pair(itemAt(xs, 0), itemAt(ys, 0), basis);
      } else if (ambiguous && (!key || xs.length > 1 || ys.length > 1)) {
        if (kind === 'shape' && basis === 'content-and-resources' && matchPositions(xs, ys)) continue;
        emit(kind + '-ambiguous', { ...target, basis, requiresConfirmation: true }, xs.map(i => id(itemAt(old, i))), ys.map(i => id(itemAt(next, i))));
        xs.forEach(i => a.delete(i)); ys.forEach(i => b.delete(i));
      }
    }
  }
  if (lineage) match('native-id', id, id, true);
  else {
    // Two pictures may share one raster fallback even though they have
    // different SVG sources. A resave can drop one fallback and re-encode the
    // other. Compare each picture in its fixed slot before tying on the bytes.
    if (kind === 'shape') {
      const pictureKey = (nodes: readonly T[], indices: Set<number>) => {
        const position = (n: Identity) => n.type === 'image' && n.bounds ? anchor(n) : '';
        const slots = index(nodes, indices, position);
        return (n: Identity) => {
          const key = position(n);
          return key && slots.get(key)?.length === 1 && n.id && n.name
            ? JSON.stringify([n.id, n.name, key]) : '';
        };
      };
      match('named-picture-and-position', pictureKey(old, a), pictureKey(next, b));
    }
    const digests = new Map<string,string>();
    match('content-and-resources', n => fingerprint(n, base, digests), n => fingerprint(n, live, digests), true);
    // On an explicitly selected slide, a deletion changes the entire slide's
    // structural signature. Retain a unique native match on this page, never
    // an ordinal guess. Cross-document pairs remain read-only (no restore).
    if (kind === 'slide' && selectedSlide) {
      match('selected-slide-id', node => node.id === selectedSlide ? selectedSlide : '');
    }
    match('structure-and-position', anchor);
    if (kind === 'shape' && target.slideBasis === 'selected-slide-id') {
      match('named-shape-id', node => node.id && node.name ? JSON.stringify([node.id, node.name, shapeKey(node)]) : '');
    }
    match('structure', n => JSON.stringify(structure(n)), n => JSON.stringify(structure(n)), true);
  }
  for (const i of a) emit(kind + '-deleted', { ...target, [kind + 'Id']: id(itemAt(old, i)) }, i, null);
  for (const i of b) emit(kind + '-added', { ...target, [kind + 'Id']: id(itemAt(next, i)) }, null, i);
  pairs.sort((x, y) => x.to - y.to);
  moves(pairs);
  return pairs;
}

function paragraphDiff(previous: TextOwner, current: TextOwner, oldDirect: TextOwner | undefined, newDirect: TextOwner | undefined,
  target: Location, ignoreStyles: boolean, emit: Emit, allowRestore: boolean, oldTheme?: Theme, newTheme?: Theme) {
  const a = body(previous), b = body(current);
  const before = body(oldDirect), after = body(newDirect);
  for (let paragraph = 0; paragraph < Math.max(a.length, b.length); paragraph++) {
    const left = a[paragraph], right = b[paragraph];
    const location = { ...target, paragraph };
    if (!left || !right) { emit('paragraph', location, left?.text, right?.text); continue }
    const old = left.text ?? '', next = right.text ?? '';
    if (old !== next) {
      const l = Array.from<string>(old), r = Array.from<string>(next);
      let start = 0, suffix = 0;
      while (start < Math.min(l.length, r.length) && l[start] === r[start]) start++;
      while (start + suffix < Math.min(l.length, r.length) && l.at(-1 - suffix) === r.at(-1 - suffix)) suffix++;
      const begin = l.slice(0, start).join('').length;
      const range = (s: string[]) => ({ start: begin, end: s.slice(0, s.length - suffix).join('').length });
      const oldRuns = left.runs ?? [], newRuns = right.runs ?? [];
      const simple = allowRestore && oldRuns.length === newRuns.length && oldRuns.every((run, i) =>
        [run, itemAt(newRuns, i)].every(v => typeof v.text === 'string' && !v.math && !v.field && !v.break));
      const replacements = simple ? oldRuns.flatMap((run, runIndex) => run.text !== itemAt(newRuns, runIndex).text ?
        [{ paragraphIndex: paragraph, runIndex, expected: itemAt(newRuns, runIndex).text, text: run.text }] : []) : [];
      const command = replacements.length && old.length + next.length <= 16384 ? {
        kind: 'presentation.setShapeTextCharacters', ...optionalField('slideId', target.slideId), ...optionalField('shapeId', target.shapeId), replacements,
      } : undefined;
      emit('text', { ...location, previousRange: range(l), range: range(r) }, old, next, command);
    }
    if (ignoreStyles) continue;
    const fields = 'alignment level marginLeft marginRight indent rightToLeft spaceBefore spaceAfter lineSpacing';
    emit('paragraph-style', location, select(left, fields), select(right, fields));
    const describe = (para: PresentationParagraph, direct: PresentationParagraph | undefined, theme?: Theme) => {
      let offset = 0;
      return (para.runs ?? []).map((run, i) => {
        const start = offset;
        offset += run.text?.length ?? 0;
        const { values, sources } = effectivePptxRun(para, run, theme?.fonts);
        return { start, end: offset, effective: styles(values), direct: styles(direct?.runs?.[i] ?? run),
          sources: select(sources, styleKeys + ' fontRoles.latin fontRoles.complexScript fontRoles.eastAsian fontRoles.symbol'),
          defaults: styles(para.defaultRunProperties) };
      });
    };
    const x = describe(left, before[paragraph], oldTheme), y = describe(right, after[paragraph], newTheme);
    for (let run = 0; run < Math.max(x.length, y.length); run++) {
      const keys = 'direct effective defaults sources';
      if (isDeepStrictEqual(select(x[run], keys), select(y[run], keys))) continue;
      emit('run-style', { ...location, run }, x[run], y[run]);
    }
  }
}

function timing(slide: PresentationSlide) {
  return new Map(pptxTimingRecords(slide).map(n => [n.path, {
    kind: n.kind, text: n.text, attributes: Object.fromEntries(n.attributes.map(attr => [attr.name.qualifiedName, attr.value])),
  }]));
}
type SnapshotValue = null | boolean | number | string | SnapshotValue[] | { [key:string]:SnapshotValue };
function isSnapshotValue(value:unknown):value is SnapshotValue {
  if (value === null || typeof value === 'boolean' || typeof value === 'string' || typeof value === 'number') return true;
  return isList(value) ? value.every(isSnapshotValue) : isObject(value) && Object.values(value).every(isSnapshotValue);
}
type Difference = Location & {
  kind:string; before:SnapshotValue; after:SnapshotValue;
  conflict?:string;
  restore?:{command:PresentationEdit; snapshot:string; requiresPreflight:true; impacts:(string|undefined)[];
    baseRevision?:number; changedNodeIds?:readonly string[]; validated?:true};
};

function bounded(value: unknown):SnapshotValue {
  if (value === undefined) return null;
  const json = JSON.stringify(value, (key, v:unknown) => /^(?:markup|syntax|sourceAnchor|workbookAst|dataBase64|meta|bytes|rawXml)$/iu.test(key) ? undefined : v);
  if (json.length > 8192) return { truncated: true, length: json.length, sha256: digest(json) };
  const parsed:unknown = JSON.parse(json);
  if (!isSnapshotValue(parsed)) throw new TypeError('Invalid PPTX comparison data');
  return parsed;
}

// Two independent sessions can start from identical bytes. Skip the nested
// diff only when each slide is still its own immutable source object at the
// same original position, including after a reorder. Always align first.
function originalPairs(base: Version, live: Version) {
  if (!base.initialSlides || !live.initialSlides || !base.sourceDigest || base.sourceDigest !== live.sourceDigest ||
    base.ast.identityConflicts?.length || live.ast.identityConflicts?.length ||
    hasPptxStagedResources(base.ast) || hasPptxStagedResources(live.ast)) return;
  const pairs = new Map<PresentationSlide,PresentationSlide>();
  for (const [i, original] of base.initialSlides.entries()) {
    const other = live.initialSlides[i];
    if (other && other.id === original.id) pairs.set(original,other);
  }
  return pairs;
}

// A drawing ID is local to its slide. Check both revisions so a deleted shape
// can still be selected without accidentally returning a same-numbered sibling
// from another slide. Never infer a page from its ordinal in the other deck.
function comparisonSlide(previous: Deck, current: Deck, selector: ComparisonOptions, signal?: AbortSignal) {
  if (selector.slideId!==undefined || selector.page!==undefined) return selectSlideByIdOrPage(current,selector).slide.id;
  const requested=selector.shapeId;
  if (requested===undefined) return;
  if (typeof requested!=='string' || !requested || requested.length>256) throw new TypeError('需要有效的 PPTX 对象 ID。');
  const owners = new Set<string>();
  function visit(elements: Drawings, slideId: string) {
    for (const shape of elements) {
      if (shape.id===requested) {
        owners.add(slideId);
        if (owners.size>1) throw new Error('多个幻灯片使用同一对象 ID，请指定页码或幻灯片 ID。');
      }
      if (shape.children) visit(shape.children,slideId);
    }
  }
  for (const deck of [current,previous]) for (const slide of deck.slides) {
    signal?.throwIfAborted();
    visit(slide.elements,slide.id);
  }
  const [slideId]=owners;
  if (!slideId) throw new Error('两份演示文稿中都未找到此对象，请重新选择。');
  if (!current.slides.some(s=>s.id===slideId)) throw new Error('对象所在的幻灯片已删除，请改为整稿比对。');
  return selectSlideByIdOrPage(current,{slideId}).slide.id;
}

// A selected child is only comparable after its containing groups have been
// paired. A missing child of a matched group is a deletion. An unpaired group,
// or a move between different groups, requires confirmation instead.
function selectedParents(previous: Drawings, current: Drawings, requested: string) {
  type Owner = { elements: Drawings; path: string[] };
  function parents(elements: Drawings, found: Owner[] = [], path: string[] = []) {
    for (const shape of elements) {
      if (shape.id === requested) found.push({elements,path});
      if (shape.children) parents(shape.children,found,[...path,shape.id]);
    }
    return found;
  }
  const left = parents(previous), right = parents(current);
  const unique = left.length <= 1 && right.length <= 1 &&
    (!left.length || !right.length || isDeepStrictEqual(itemAt(left, 0).path,itemAt(right, 0).path));
  return {
    left, right,
    resolved: unique && left[0]?.elements === right[0]?.elements,
    match(x: Drawings, y: Drawings) {
      if (unique && (!left.length || left[0]?.elements === x) && (!right.length || right[0]?.elements === y)) this.resolved = true;
    },
  };
}

function extensionShape(node: NonNullable<PresentationSnapshot['source']['opaqueMarkup']>[number]): string | undefined {
  if (node.shapeIds.length===1) return node.shapeIds[0];
  if (node.boundary!=='identity' || !node.drawingCreationId || !node.shapeIds.length) return;
  // For a creation ID nested in a group, the collector includes each ancestor.
  // Do not assign an opaque multi-object wrapper to the last ID it references.
  const owners = Array.from(String(node.parent).matchAll(/#([0-9]+)(?=\/|$)/gu), match => match[1]);
  if (owners.length===node.shapeIds.length && owners.every((id,index)=>id===node.shapeIds[index])) return owners.at(-1);
  return undefined;
}

export function compareVersions(live: Version, base: Version, selector: ComparisonOptions, sameSession: boolean, signal?: AbortSignal,
  review?: (kind: string, field?: string) => boolean) {
  const { offset = 0, limit = 24, ignoreStyles = false } = selector;
  if (![offset, limit].every(Number.isSafeInteger) || offset < 0 || limit <= 0 || limit > 100) throw new RangeError('比较分页无效。');
  if (selector.snapshot !== undefined && selector.snapshot !== live.snapshot || selector.baselineSnapshot !== undefined && selector.baselineSnapshot !== base.snapshot ||
    offset && (!selector.snapshot || !selector.baselineSnapshot)) throw new Error('比较需要双方当前的快照，请重新读取。');
  const a = base.ast.presentation, b = live.ast.presentation;
  const scope = comparisonSlide(a,b,selector,signal);
  let total = 0;
  const counts: Record<string, number> = {};
  const items: Difference[] = [];
  let parents: ReturnType<typeof selectedParents> | undefined;
  const emit: Emit = (kind, target, before, after, command) => {
    if (parents && !parents.resolved && target.basis !== 'unmatched-parent') return;
    if (review && !review(kind, target.field)) return;
    if (!kind.endsWith('-ambiguous') && isDeepStrictEqual(before, after)) return;
    if ((scope && kind==='slide-ambiguous') || (selector.shapeId!==undefined && kind==='shape-ambiguous')) {
      // Keep the ambiguity, but do not enumerate candidates outside this query.
      const id = kind==='slide-ambiguous' ? scope : selector.shapeId;
      const left = isList(before) ? before.filter(item=>item===id) : [];
      const right = isList(after) ? after.filter(item=>item===id) : [];
      if (!left.length && !right.length) return;
      before = left;
      after = right;
      target = omitUndefined({ ...target, slideId: scope, ...(selector.shapeId!==undefined ? {shapeId:selector.shapeId} : {}) });
    }
    if (scope && target.slideId !== scope) return;
    if (selector.shapeId !== undefined && target.shapeId !== selector.shapeId) return;
    counts[kind] = (counts[kind] ?? 0) + 1;
    if (total++ < offset || items.length >= limit) return;
    items.push({ kind, ...target, before: bounded(before), after: bounded(after),
      ...(command ? { restore: { command, snapshot: live.snapshot, requiresPreflight: true, impacts: [target.slideId, target.shapeId] } } : {}) });
  };
  const changes = (kind: string, target: Location, x: object, y: object, keys: string) => {
    for (const field of keys.split(' ')) emit(kind, { ...target, field }, property(x,field), property(y,field));
  };
  const assets = new Map<Version, Map<string, string>>();
  function asset(version: Version, resource: string | undefined) {
    if (!resource) return;
    const cache = assets.get(version) ?? new Map<string, string>();
    assets.set(version, cache);
    if (!cache.has(resource)) {
      const bytes = readPptxResourceBytes(version.ast, version.entries, resource);
      cache.set(resource, bytes ? digest(bytes) : 'missing');
    }
    return { resource, sha256: cache.get(resource) };
  }
  function shapes(x: Drawings, y: Drawings, left: Drawings, right: Drawings, page: Location, groupPath: string[], trusted: boolean,
    oldTheme: Theme, newTheme: Theme, explain: Emit) {
    parents?.match(x,y);
    const oldDirect = new Map(left.map(n => [n.id, n])), newDirect = new Map(right.map(n => [n.id, n]));
    for (const pair of align(x, y, base, live, trusted, 'shape', { ...page, groupPath }, emit)) {
      signal?.throwIfAborted();
      const { previous: u, current: v, basis } = pair;
      const target = { ...page, groupPath, shapeId: v.id, previousShapeId: u.id, basis };
      const address = { ...optionalField('slideId', page.slideId), shapeId: v.id };
      if (pair.moved) emit('shape-moved', target, pair.from, pair.to);
      if (u === v) continue;
      const dx = oldDirect.get(u.id), dy = newDirect.get(v.id);
      const editable = trusted && u.type === v.type && !v.locks?.noSelect && !v.locks?.noTextEdit;
      changes('object', target, u, v, 'type name hidden description title hyperlink action');
      const transform = 'bounds rotation flipHorizontal flipVertical';
      emit('transform', target, select(u, transform), select(v, transform), editable && u.bounds ? {
        kind: 'presentation.setShapeTransform', ...address, bounds:u.bounds,
        rotation: u.rotation ?? 0, flipHorizontal: !!u.flipHorizontal, flipVertical: !!u.flipVertical,
      } : undefined);
      emit('crop', target, u.crop, v.crop, editable && v.type === 'image' ? {
        kind: 'presentation.setImageCrop', ...address, crop: u.crop ?? { left: 0, top: 0, right: 0, bottom: 0 },
      } : undefined);
      if (!ignoreStyles) for (const field of ['fill', 'line', 'effects', 'transparency', 'pictureEffects', 'appearance3d'] as const) {
        explain('appearance', { ...target, field }, u[field], v[field]);
      }
      changes('geometry', target, u, v, 'geometry childBounds fillMode tile');
      const related = (n: Drawing, field: 'resourceId'|'posterResourceId'|'fallbackResourceId'|'vector'|'original'|'embedded') => {
        const direct = property(n,field);
        if (typeof direct === 'string') return direct;
        if (field === 'resourceId' || field === 'posterResourceId') return;
        return field === 'fallbackResourceId' ? n.pictureSources?.fallbackResourceId : n.pictureSources?.[field]?.resourceId;
      };
      const isFallback = (n: Drawing) => !!n.resourceId && n.resourceId === related(n, 'fallbackResourceId');

      for (const field of ['resourceId', 'posterResourceId', 'fallbackResourceId', 'vector', 'original', 'embedded'] as const) {
        const oldKey = related(u, field), newKey = related(v, field);
        if ((field === 'embedded' || field === 'fallbackResourceId') && oldKey === u.resourceId && newKey === v.resourceId) continue;
        const before = asset(base, oldKey), after = asset(live, newKey);
        const role = field === 'resourceId' && (isFallback(u) || isFallback(v))
          ? { beforeIsFallback: isFallback(u), afterIsFallback: isFallback(v) } : {};
        emit(before?.sha256 === after?.sha256 ? 'resource-path' : 'resource-content', { ...target, field, ...role }, before, after);
      }
      changes('link', target, u, v, 'externalSource linkTarget clickAction hoverAction');
      emit('link', { ...target, field: 'pictureSources.link' }, u.pictureSources?.link?.target, v.pictureSources?.link?.target);
      // Compare the external SVG relationship without following or disclosing its URL.
      const vectorTarget = (node: Drawing) => {
        const url = node.pictureSources?.vectorLink?.target;
        return typeof url === 'string' ? { sha256: digest(url) } : undefined;
      };
      emit('link', { ...target, field: 'pictureSources.vectorLink' }, vectorTarget(u), vectorTarget(v));
      paragraphDiff(u, v, dx, dy, target, ignoreStyles, explain, editable && v.type === 'shape', oldTheme, newTheme);
      if (u.rows || v.rows) {
        const grid = (n: Drawing) => ({ rows: n.rows?.map(r => r.height), columns: n.columns?.map(c => c.width) });
        emit('table-grid', target, grid(u), grid(v));
        const cells = (n?: Drawing) => new Map<string, PresentationCell>((n?.rows ?? []).flatMap(row => row.cells.map(c => [c.id, c])));
        const l = cells(u), r = cells(v), dl = cells(dx), dr = cells(dy);
        for (const key of new Set([...l.keys(), ...r.keys()])) {
          const old = l.get(key), next = r.get(key), cell = { ...target, cellId: key };
          const span = 'row column rowSpan columnSpan horizontalMerge verticalMerge';
          emit('table-cell', cell, select(old, span), select(next, span));
          if (old && next) paragraphDiff(old, next, dl.get(key), dr.get(key), cell, ignoreStyles, explain, false, oldTheme, newTheme);
          else emit('cell-text', cell, old?.text, next?.text);
          if (!ignoreStyles) explain('cell-fill', cell, old?.fill, next?.fill);
        }
      }
      changes('chart', target, u, v, 'chartType sourceWorkbook');
      for (let series = 0; series < Math.max(u.series?.length ?? 0, v.series?.length ?? 0); series++) {
        changes('chart-series', { ...target, series }, u.series?.[series] ?? {}, v.series?.[series] ?? {},
          'index order name categories values nameFormula valueFormula categoryFormula bubbleSizes xValues yValues');
        const inputs = (n: Drawing) => {
          const item = n.series?.[series];
          return item && 'sources' in item && item.sources ? item.sources : {};
        };
        for (const role of new Set([...Object.keys(inputs(u)), ...Object.keys(inputs(v))])) {
          const source = (n: Drawing) => select(property(inputs(n),role), 'kind formula formatCode');
          emit('chart-source', { ...target, series, role }, source(u), source(v));
        }
      }
      // A selected group member cannot be inferred from a different parent
      // with an identical child arrangement, even when its shape ID matches.
      if ((u.children || v.children) && (!parents || u.id === v.id)) shapes(u.children ?? [], v.children ?? [], dx?.children ?? [], dy?.children ?? [], page, [...groupPath, v.id], trusted, oldTheme, newTheme, explain);
      emit('extension', target, u.meta?.extensionSlots, v.meta?.extensionSlots);
    }
  }
  if (!scope) {
    changes('presentation', {}, a, b, 'slideSize sections customShows showProperties');
    comparePresentationExtensions(base.ast,live.ast,emit,signal);
  }
  const themes = new Set<string>();
  const dependents = new Map<string, { partPath?: string; count: number; samples: Location[] }>();
  const originals = sameSession && base.ast !== live.ast ? originalPairs(base, live) : undefined;
  for (const pair of align(a.slides, b.slides, base, live, sameSession, 'slide', {}, emit, scope)) {
    signal?.throwIfAborted();
    const { previous: u, current: v } = pair;
    if (scope && v.id !== scope) continue;
    const target = { slideId: v.id, previousSlideId: u.id, page: pair.to + 1, previousPage: pair.from + 1, slideBasis: pair.basis };
    if (pair.moved) emit('slide-moved', target, pair.from + 1, pair.to + 1);
    if (u === v || originals?.get(u) === v) continue;
    // The displayed ordinal follows the roster. An explicit name such as
    // "Slide 1" is still authored content even when it equals that label.
    emit('slide', {...target, field:'name'}, u.inferredName ? undefined : u.name, v.inferredName ? undefined : v.name);
    changes('slide', target, u, v, 'hidden transition');
    emit('notes', target, u.notes?.text, v.notes?.text);
    if (base.readComments !== false && live.readComments !== false) {
      changes('comments', target, u, v, 'comments modernComments');
    }
    const key = JSON.stringify([u.theme?.partPath, v.theme?.partPath, u.theme?.colorMap, v.theme?.colorMap]);
    const changedTheme = !ignoreStyles && !isDeepStrictEqual(select(u.theme, 'colors fonts colorMap'), select(v.theme, 'colors fonts colorMap'));
    const explain: Emit = (kind, location, before, after, command) => {
      if (changedTheme && !isDeepStrictEqual(before, after) && isDeepStrictEqual(semanticPaint(before), semanticPaint(after))) {
        if (selector.shapeId !== undefined) return emit(kind, omitUndefined({ ...location, inheritedFromTheme: v.theme?.partPath }), before, after);
        const row = dependents.get(key) ?? { ...optionalField('partPath', v.theme?.partPath), count: 0, samples: [] };
        row.count++;
        if (row.samples.length < 16) row.samples.push({ ...location, kind });
        dependents.set(key, row);
        return;
      }
      emit(kind, location, before, after, command);
    };
    if (!ignoreStyles) {
      if (!themes.has(key)) {
        themes.add(key);
        changes('theme', omitUndefined({ ...(scope ? {slideId:scope} : {}), partPath: v.theme?.partPath }), u.theme ?? {}, v.theme ?? {}, 'colors fonts colorMap');
      }
      const inheritance = (n: PresentationSlide) => ({ master: n.master?.partPath, layout: n.layout?.partPath, theme: n.theme?.partPath });
      emit('inheritance', target, inheritance(u), inheritance(v));
      explain('background', target, u.background?.fill, v.background?.fill);
    }
    if (u.activeTiming !== v.activeTiming || u.transitionMarkup !== v.transitionMarkup) {
      const l = timing(u), r = timing(v);
      for (const path of new Set([...l.keys(), ...r.keys()])) emit(l.get(path)?.kind === 'extension' || r.get(path)?.kind === 'extension' ?
        'timing-extension' : 'timing', { ...target, path }, l.get(path), r.get(path));
    }
    if (selector.shapeId !== undefined) parents = selectedParents(u.elements,v.elements,selector.shapeId);
    shapes(u.elements, v.elements, u.directElements ?? [], v.directElements ?? [], target, [], sameSession, u.theme, v.theme, explain);
    if (parents && !parents.resolved) {
      const { left, right } = parents;
      emit('shape-ambiguous', { ...target, basis:'unmatched-parent', requiresConfirmation:true },
        left.length ? [selector.shapeId] : [], right.length ? [selector.shapeId] : []);
      // Neither unpaired labels nor opaque records are safe to attribute.
      continue;
    }
    emit('extension', target, u.meta?.extensionSlots, v.meta?.extensionSlots);
    emit('extension', { ...target, hostKind:'slide', partPath:v.partPath, field:'creationId', name:'p14:creationId' },
      u.creationId, v.creationId);
  }
  for (const { partPath, count, samples } of dependents.values()) {
    emit('theme-impact', omitUndefined({ ...(scope ? {slideId:scope} : {}), partPath }), undefined, { count, samples, truncated: samples.length < count });
  }
  // Uninterpreted content stays opaque. Never include lexical XML, protected
  // comment content or an unbounded subtree in the comparison projection.
  if (base.ast.source !== live.ast.source) {
    const index = (version: Version) => {
      const records = new Map<string, { location: Location; digest: string }>();
      const byPath = new Map<string, string>(version.ast.presentation.slides.map(s => [s.partPath, s.id]));
      for (const node of version.ast.source?.opaqueMarkup ?? []) {
        const slideId = byPath.get(node.partPath);
        if (!slideId || scope && slideId !== scope) continue;
        const location = { slideId, hostKind:'slide', partPath: node.partPath, parent: node.parent, name: node.name,
          position: node.position, ...optionalField('shapeId', extensionShape(node)), boundary: node.boundary };
        records.set(JSON.stringify(location), { location, digest: node.fingerprint });
      }
      return records;
    };
    const previous = index(base), current = index(live);
    for (const k of new Set([...previous.keys(), ...current.keys()])) {
      const l = previous.get(k), r = current.get(k);
      const entry = r ?? l;
      if (entry) emit('extension', entry.location, l?.digest, r?.digest);
    }
  }
  signal?.throwIfAborted();
  return { scope: 'comparison', baseline: { snapshot: base.snapshot, origin: base.origin }, current: { snapshot: live.snapshot, origin: live.origin },
    slideId: scope, ignoreStyles, counts, differences: { total, items, offset, ...(offset + items.length < total ? { nextOffset: offset + items.length } : {}) } };
}
