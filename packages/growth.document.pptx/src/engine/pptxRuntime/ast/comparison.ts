import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { readPptxResourceBytes } from './resourceBytes.js';
import { effectivePptxRun } from './textCascade.js';
import { pptxTimingRecords } from './timingStructure.js';
import { selectPptxPage } from './agentView.js';

type Node = Readonly<Record<string, any>>;
type Version = { readComments?: boolean; ast: Node; entries: ReadonlyMap<string, Uint8Array>; snapshot: string; origin: string };
type Match = { previous: Node; current: Node; from: number; to: number; basis: string; moved?: boolean };
type Emit = (kind: string, target: Node, oldValue?: unknown, newValue?: unknown, command?: Node) => void;

const digest = (input: string | Uint8Array) => createHash('sha256').update(input).digest('hex');
const select = (node: Node | undefined, keys: string) => Object.fromEntries(keys.split(' ').filter(k =>
  node?.[k] !== undefined).map(k => [k, node![k]]));
const id = (n: Node) => n.id as string;
const body = (n?: Node): Node[] => n?.textBody?.paragraphs ?? [];
const members = (n: Node): Node[] => n.elements ?? n.children ?? [];
const text = (n: Node) => n.text ?? n.rows?.flatMap((r: Node) => r.cells.map((c: Node) => c.text)).join('\n') ?? n.title ?? '';
const styleKeys = 'fontFamily resolvedFontFamily fontSize fontRoles textPaint color transparency bold italic underline strike baseline spacing language kerning capitalization';
const semanticPaint = (value: unknown): unknown => {
  if (Array.isArray(value)) return value.map(semanticPaint);
  if (!value || typeof value !== 'object') return value;
  const source = value as Node;
  const alias = source.scheme ?? source.textPaint?.scheme;
  return Object.fromEntries(Object.entries(source).filter(([k]) => k !== 'resolvedFontFamily' &&
    !(alias && k === 'color')).map(([k, v]) => [k, semanticPaint(v)]));
};
const styles = (node?: Node) => select(node, styleKeys);
const shapeKey = (n: Node) => [n.type, n.placeholder?.type, n.placeholder?.index, n.geometry?.preset, n.chartType, n.rows?.length, n.columns?.length];
const structure = (n: Node): unknown => [shapeKey(n), n.layout?.type, members(n).map(structure)];
const anchor = (n: Node) => JSON.stringify([structure(n), n.bounds, members(n).map(m => m.bounds)]);
function fingerprint(n: Node, version: Version): string {
  const image = n.resourceId && readPptxResourceBytes(version.ast, version.entries, n.resourceId);
  return digest(JSON.stringify([shapeKey(n), text(n), image ? digest(image) : undefined, members(n).map(m => fingerprint(m, version))]));
}

// Only the relative order of matched nodes counts. An insertion alone cannot
// move every following slide. Mark indices outside a longest increasing subsequence.
function moves(matches: Match[]) {
  const tails: number[] = [], parent: number[] = [];
  for (const [i, match] of matches.entries()) {
    let a = 0, b = tails.length;
    while (a < b) {
      const mid = (a + b) >>> 1;
      if (matches[tails[mid]!]!.from < match.from) a = mid + 1;
      else b = mid;
    }
    parent[i] = tails[a - 1] ?? -1;
    tails[a] = i;
    match.moved = true;
  }
  for (let i = tails.at(-1) ?? -1; i >= 0; i = parent[i]!) matches[i]!.moved = false;
}

function align(old: Node[], next: Node[], base: Version, live: Version, lineage: boolean, kind: string, target: Node, emit: Emit, selectedSlide?: string) {
  const a = new Set(old.keys()), b = new Set(next.keys()), pairs: Match[] = [];
  function index(nodes: Node[], indices: Set<number>, key: (n: Node) => string) {
    const map = new Map<string, number[]>();
    for (const i of indices) {
      const k = key(nodes[i]!);
      const list = map.get(k) ?? [];
      list.push(i); map.set(k, list);
    }
    return map;
  }
  function match(basis: string, left: (n: Node) => string, right = left, ambiguous = false) {
    const leftKeys = index(old, a, left), rightKeys = index(next, b, right);
    for (const key of new Set([...leftKeys.keys(), ...rightKeys.keys()])) {
      const xs = leftKeys.get(key) ?? [], ys = rightKeys.get(key) ?? [];
      if (key && xs.length === 1 && ys.length === 1) {
        const from = xs[0]!, to = ys[0]!;
        pairs.push({ previous: old[from]!, current: next[to]!, from, to, basis });
        a.delete(from); b.delete(to);
      } else if (ambiguous && (!key || xs.length > 1 || ys.length > 1)) {
        emit(kind + '-ambiguous', { ...target, basis, requiresConfirmation: true }, xs.map(i => id(old[i]!)), ys.map(i => id(next[i]!)));
        xs.forEach(i => a.delete(i)); ys.forEach(i => b.delete(i));
      }
    }
  }
  if (lineage) match('native-id', id, id, true);
  else {
    match('content-and-resources', n => fingerprint(n, base), n => fingerprint(n, live), true);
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
  for (const i of a) emit(kind + '-deleted', { ...target, [kind + 'Id']: id(old[i]!) }, i, null);
  for (const i of b) emit(kind + '-added', { ...target, [kind + 'Id']: id(next[i]!) }, null, i);
  pairs.sort((x, y) => x.to - y.to);
  moves(pairs);
  return pairs;
}

function paragraphDiff(previous: Node, current: Node, oldDirect: Node | undefined, newDirect: Node | undefined,
  target: Node, ignoreStyles: boolean, emit: Emit, allowRestore: boolean, oldTheme?: Node, newTheme?: Node) {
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
      const oldRuns: Node[] = left.runs ?? [], newRuns: Node[] = right.runs ?? [];
      const simple = allowRestore && oldRuns.length === newRuns.length && oldRuns.every((run, i) =>
        [run, newRuns[i]!].every(v => typeof v.text === 'string' && !v.math && !v.field && !v.break));
      const replacements = simple ? oldRuns.flatMap((run, runIndex) => run.text !== newRuns[runIndex]!.text ?
        [{ paragraphIndex: paragraph, runIndex, expected: newRuns[runIndex]!.text, text: run.text }] : []) : [];
      const command = replacements.length && old.length + next.length <= 16384 ? {
        kind: 'presentation.setShapeTextCharacters', slideId: target.slideId, shapeId: target.shapeId, replacements,
      } : undefined;
      emit('text', { ...location, previousRange: range(l), range: range(r) }, old, next, command);
    }
    if (ignoreStyles) continue;
    const fields = 'alignment level marginLeft marginRight indent rightToLeft spaceBefore spaceAfter lineSpacing';
    emit('paragraph-style', location, select(left, fields), select(right, fields));
    const describe = (para: Node, direct: Node | undefined, theme?: Node) => {
      let offset = 0;
      return (para.runs ?? []).map((run: Node, i: number) => {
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

function timing(slide: Node) {
  return new Map(pptxTimingRecords(slide as Parameters<typeof pptxTimingRecords>[0]).map(n => [n.path, {
    kind: n.kind, text: n.text, attributes: Object.fromEntries(n.attributes.map(attr => [attr.name.qualifiedName, attr.value])),
  }]));
}
function bounded(value: unknown) {
  if (value === undefined) return null;
  const json = JSON.stringify(value, (key, v) => /^(?:markup|syntax|sourceAnchor|workbookAst|dataBase64|meta|bytes|rawXml)$/iu.test(key) ? undefined : v);
  if (json.length > 8192) return { truncated: true, length: json.length, sha256: digest(json) };
  return JSON.parse(json);
}

export function compareVersions(live: Version, base: Version, selector: Node, sameSession: boolean, signal?: AbortSignal) {
  const { offset = 0, limit = 24, ignoreStyles = false } = selector;
  if (![offset, limit].every(Number.isSafeInteger) || offset < 0 || limit <= 0 || limit > 100) throw new RangeError('比较分页无效。');
  if (selector.snapshot !== undefined && selector.snapshot !== live.snapshot || selector.baselineSnapshot !== undefined && selector.baselineSnapshot !== base.snapshot ||
    offset && (!selector.snapshot || !selector.baselineSnapshot)) throw new Error('比较需要双方当前的快照，请重新读取。');
  const a = base.ast.presentation, b = live.ast.presentation;
  const scope = selector.slideId !== undefined || selector.page !== undefined ? selectPptxPage(b, selector).slide.id : undefined;
  let total = 0;
  const counts: Record<string, number> = {};
  const items: Node[] = [];
  const emit: Emit = (kind, target, before, after, command) => {
    if (!kind.endsWith('-ambiguous') && isDeepStrictEqual(before, after)) return;
    if (scope && target.slideId && target.slideId !== scope) return;
    if (selector.shapeId !== undefined && target.shapeId !== selector.shapeId) return;
    counts[kind] = (counts[kind] ?? 0) + 1;
    if (total++ < offset || items.length >= limit) return;
    items.push({ kind, ...target, before: bounded(before), after: bounded(after),
      ...(command ? { restore: { command, snapshot: live.snapshot, requiresPreflight: true, impacts: [target.slideId, target.shapeId] } } : {}) });
  };
  const changes = (kind: string, target: Node, x: Node, y: Node, keys: string) => {
    for (const field of keys.split(' ')) emit(kind, { ...target, field }, x[field], y[field]);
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
  function shapes(x: Node[], y: Node[], left: Node[], right: Node[], page: Node, groupPath: string[], trusted: boolean,
    oldTheme: Node, newTheme: Node, explain: Emit) {
    const oldDirect = new Map(left.map(n => [n.id, n])), newDirect = new Map(right.map(n => [n.id, n]));
    for (const pair of align(x, y, base, live, trusted, 'shape', { ...page, groupPath }, emit)) {
      signal?.throwIfAborted();
      const { previous: u, current: v, basis } = pair;
      const target = { ...page, groupPath, shapeId: v.id, previousShapeId: u.id, basis };
      const address = { slideId: page.slideId, shapeId: v.id };
      if (pair.moved) emit('shape-moved', target, pair.from, pair.to);
      if (u === v) continue;
      const dx = oldDirect.get(u.id), dy = newDirect.get(v.id);
      const editable = trusted && u.type === v.type && !v.locks?.noSelect && !v.locks?.noTextEdit;
      changes('object', target, u, v, 'type name hidden description title hyperlink action');
      const transform = 'bounds rotation flipHorizontal flipVertical';
      emit('transform', target, select(u, transform), select(v, transform), editable && u.bounds ? {
        kind: 'presentation.setShapeTransform', ...address, ...select(u, transform),
        rotation: u.rotation ?? 0, flipHorizontal: !!u.flipHorizontal, flipVertical: !!u.flipVertical,
      } : undefined);
      emit('crop', target, u.crop, v.crop, editable && v.type === 'image' ? {
        kind: 'presentation.setImageCrop', ...address, crop: u.crop ?? { left: 0, top: 0, right: 0, bottom: 0 },
      } : undefined);
      if (!ignoreStyles) for (const field of ['fill', 'line', 'effects', 'transparency', 'pictureEffects', 'appearance3d']) {
        explain('appearance', { ...target, field }, u[field], v[field]);
      }
      changes('geometry', target, u, v, 'geometry childBounds fillMode tile');
      const related = (n: Node, field: string) => n[field] ?? n.pictureSources?.[field]?.resourceId;

      for (const field of ['resourceId', 'posterResourceId', 'fallbackResourceId', 'vector', 'original', 'embedded']) {
        const oldKey = related(u, field), newKey = related(v, field);
        if (field === 'embedded' && oldKey === u.resourceId && newKey === v.resourceId) continue;
        const before = asset(base, oldKey), after = asset(live, newKey);
        emit(before?.sha256 === after?.sha256 ? 'resource-path' : 'resource-content', { ...target, field }, before, after);
      }
      changes('link', target, u, v, 'externalSource linkTarget clickAction hoverAction');
      emit('link', { ...target, field: 'pictureSources.link' }, u.pictureSources?.link?.target, v.pictureSources?.link?.target);
      paragraphDiff(u, v, dx, dy, target, ignoreStyles, explain, editable && v.type === 'shape', oldTheme, newTheme);
      if (u.rows || v.rows) {
        const grid = (n: Node) => ({ rows: n.rows?.map((r: Node) => r.height), columns: n.columns?.map((c: Node) => c.width) });
        emit('table-grid', target, grid(u), grid(v));
        const cells = (n?: Node) => new Map<string, Node>((n?.rows ?? []).flatMap((row: Node) => row.cells.map((c: Node) => [c.id, c])));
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
        const inputs = (n: Node) => n.series?.[series]?.sources ?? {};
        for (const role of new Set([...Object.keys(inputs(u)), ...Object.keys(inputs(v))])) {
          const source = (n: Node) => select(inputs(n)[role], 'kind formula formatCode');
          emit('chart-source', { ...target, series, role }, source(u), source(v));
        }
      }
      if (u.children || v.children) shapes(u.children ?? [], v.children ?? [], dx?.children ?? [], dy?.children ?? [], page, [...groupPath, v.id], trusted, oldTheme, newTheme, explain);
      emit('extension', target, u.meta?.extensionSlots, v.meta?.extensionSlots);
    }
  }
  changes('presentation', {}, a, b, 'slideSize sections customShows showProperties');
  const themes = new Set<string>();
  const dependents = new Map<string, { partPath: string; count: number; samples: Node[] }>();
  for (const pair of align(a.slides, b.slides, base, live, sameSession, 'slide', {}, emit, selector.slideId)) {
    signal?.throwIfAborted();
    const { previous: u, current: v } = pair;
    if (scope && v.id !== scope) continue;
    const target = { slideId: v.id, previousSlideId: u.id, page: pair.to + 1, previousPage: pair.from + 1, slideBasis: pair.basis };
    if (pair.moved) emit('slide-moved', target, pair.from + 1, pair.to + 1);
    if (u === v) continue;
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
        if (selector.shapeId !== undefined) return emit(kind, { ...location, inheritedFromTheme: v.theme?.partPath }, before, after);
        const row = dependents.get(key) ?? { partPath: v.theme?.partPath, count: 0, samples: [] as Node[] };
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
        changes('theme', { partPath: v.theme?.partPath }, u.theme ?? {}, v.theme ?? {}, 'colors fonts colorMap');
      }
      const inheritance = (n: Node) => ({ master: n.master?.partPath, layout: n.layout?.partPath, theme: n.theme?.partPath });
      emit('inheritance', target, inheritance(u), inheritance(v));
      explain('background', target, u.background?.fill, v.background?.fill);
    }
    if (u.activeTiming !== v.activeTiming || u.transitionMarkup !== v.transitionMarkup) {
      const l = timing(u), r = timing(v);
      for (const path of new Set([...l.keys(), ...r.keys()])) emit(l.get(path)?.kind === 'extension' || r.get(path)?.kind === 'extension' ?
        'timing-extension' : 'timing', { ...target, path }, l.get(path), r.get(path));
    }
    shapes(u.elements, v.elements, u.directElements ?? [], v.directElements ?? [], target, [], sameSession, u.theme, v.theme, explain);
    emit('extension', target, u.meta?.extensionSlots, v.meta?.extensionSlots);
  }
  for (const { partPath, count, samples } of dependents.values()) {
    emit('theme-impact', { partPath }, undefined, { count, samples, truncated: samples.length < count });
  }
  // Uninterpreted content stays opaque. Never include lexical XML, protected
  // comment content or an unbounded subtree in the comparison projection.
  if (base.ast.source !== live.ast.source) {
    const index = (version: Version) => {
      const records = new Map<string, { location: Node; digest: string }>();
      const byPath = new Map<string, string>(version.ast.presentation.slides.map((s: Node) => [s.partPath, s.id]));
      for (const node of version.ast.source?.opaqueMarkup ?? []) {
        const slideId = byPath.get(node.partPath);
        if (!slideId || scope && slideId !== scope) continue;
        const location = { slideId, partPath: node.partPath, parent: node.parent, name: node.name, position: node.position,
          shapeId: node.shapeIds.length === 1 ? node.shapeIds[0] : undefined, boundary: node.boundary };
        records.set(JSON.stringify(location), { location, digest: node.fingerprint });
      }
      return records;
    };
    const previous = index(base), current = index(live);
    for (const k of new Set([...previous.keys(), ...current.keys()])) {
      const l = previous.get(k), r = current.get(k);
      emit('extension', (r ?? l)!.location, l?.digest, r?.digest);
    }
  }
  signal?.throwIfAborted();
  return { scope: 'comparison', baseline: { snapshot: base.snapshot, origin: base.origin }, current: { snapshot: live.snapshot, origin: live.origin },
    slideId: scope, ignoreStyles, counts, differences: { total, items, offset, ...(offset + items.length < total ? { nextOffset: offset + items.length } : {}) } };
}
