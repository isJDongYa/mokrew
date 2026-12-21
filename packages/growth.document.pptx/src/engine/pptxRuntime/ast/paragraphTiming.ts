import { isDeepStrictEqual } from 'node:util';
import {
  childOoxmlElements, cloneOoxmlNode, findOoxmlElements, firstOoxmlElement,
  getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxLocalReferenceId, pptxTimingNodeReference } from './timingReferences.js';

type Node = Parameters<typeof getOoxmlAttribute>[0];
type Shape = { id: string; children?: readonly Shape[]; textBody?: { paragraphs: readonly { level?: number }[] } };
const read = (node: Node, key: string) => getOoxmlAttribute(node, '', key);
const set = (node: Node, key: string, value?: string) => setOoxmlAttribute(node, ooxmlName('', key, ''), value);
const first = (node: Node, key: string) => node && firstOoxmlElement(node, node.name.namespaceUri, key);
const all = (node: Node, key: string) => findOoxmlElements(node, node.name.namespaceUri, key) as Node[];

function buildKey(shape: string, group: string) {
  return pptxLocalReferenceId(shape) + ':' + pptxLocalReferenceId(group);
}

export function paragraphBuilds(timing: Node) {
  const builds = new Map<string, Node>();
  const list = first(timing, 'bldLst');
  for (const entry of list ? childOoxmlElements(list, timing.name.namespaceUri, 'bldP') : []) {
    const key = buildKey(read(entry, 'spid'), read(entry, 'grpId'));
    builds.set(key, builds.has(key) ? undefined : entry);
  }
  return (shape: string, group?: string) => group === undefined ? undefined : builds.get(buildKey(shape, group));
}

// An authored build may carry templates, reverse order or automatic timing.
// Such a build is not the plain paragraph sequence produced by this editor.
function plainBuild(entry: Node) {
  return read(entry, 'build') === 'p' && entry.attributes.length === 3 && !entry.children.length;
}

// Only the first effect of an ordinary main-sequence click can own the
// generated steps. A condition target is never an animated text target.
function click(group: Node) {
  const hold = (branch: Node, delay: string) => {
    const owner = first(branch, 'cTn');
    const when = first(owner, 'stCondLst');
    const cond = first(when, 'cond');
    if (read(owner, 'fill') === 'hold' && owner.attributes.length === 2 && owner.children.length === 2 &&
        when?.children.length === 1 && read(cond, 'delay') === delay &&
        cond.attributes.length === 1 && !cond.children.length) return first(owner, 'childTnLst');
  };
  const phases = hold(group, 'indefinite');
  const effects = hold(first(phases, 'par'), '0');
  const effect = first(first(effects, 'par'), 'cTn');
  if (read(effect, 'nodeType') !== 'clickEffect' || read(effect, 'presetClass') !== 'entr') return;
  const when = first(effect, 'stCondLst');
  const condition = first(when, 'cond');
  if (when?.children.length !== 1 || all(effect, 'cond').length !== 1 || read(condition, 'delay') === undefined ||
      condition.attributes.length !== 1 || condition.children.length || first(effect, 'iterate')) return;
  const targets = all(effect, 'cBhvr').map(behavior => first(first(behavior, 'tgtEl'), 'spTgt'));
  const shape = read(targets[0], 'spid');
  if (!shape || targets.some(t => read(t, 'spid') !== shape) ||
      all(effect, 'spTgt').length !== targets.length || all(effect, 'tn').length) return;
  return { phases, effects, effect, targets, shape };
}

function paragraphCounts(shapes: readonly Shape[]) {
  const counts = new Map<string, number>();
  function visit(items: readonly Shape[]) {
    for (const shape of items) {
      const key = pptxLocalReferenceId(shape.id)!;
      counts.set(key, counts.has(key) ? 0 : shape.textBody?.paragraphs?.length ?? 0);
      if (shape.children) visit(shape.children);
    }
  }
  visit(shapes);
  return counts;
}

function mainGroups(timing: Node) {
  const root = first(first(first(timing, 'tnLst'), 'par'), 'cTn');
  const list = first(root, 'childTnLst');
  return list ? childOoxmlElements(list, timing.name.namespaceUri, 'seq')
    .map((sequence: Node) => first(sequence, 'cTn'))
    .filter((owner: Node) => read(owner, 'nodeType') === 'mainSeq')
    .map((owner: Node) => first(owner, 'childTnLst')).filter(Boolean) as Node[] : [];
}

function referencesIn(timing: Node) {
  const references = new Set(all(timing, 'tn').map(ref => pptxTimingNodeReference(ref, timing.name.namespaceUri)));
  return (group: Node) => references.size > 0 &&
    all(group, 'cTn').some(node => references.has(pptxLocalReferenceId(read(node, 'id'))));
}

type Click = NonNullable<ReturnType<typeof click>>;

function paragraphRange(step: Click) {
  const range = first(first(step.targets[0], 'txEl'), 'pRg');
  const from = Number(read(range, 'st')), to = Number(read(range, 'end'));
  if (!Number.isSafeInteger(from) || !Number.isSafeInteger(to) || from < 0 || to < from) return;
  for (const target of step.targets) {
    const text = first(target, 'txEl'), item = first(text, 'pRg');
    if (target.children.length !== 1 || text?.attributes.length !== 0 || text.children.length !== 1 ||
        item?.attributes.length !== 2 || item.children.length ||
        read(item, 'st') !== String(from) || read(item, 'end') !== String(to)) return;
  }
  return { from, to };
}

function targetParagraph(step: Click, index: number, bounded: boolean) {
  // A fixed selection has explicit paragraph targets, not a level build
  // that grows when the user later appends a paragraph.
  if (!bounded) set(step.effect, 'bldLvl', '0');
  for (const target of step.targets) {
    if (bounded) {
      const range = first(first(target, 'txEl'), 'pRg');
      set(range, 'st', String(index));
      set(range, 'end', String(index));
      continue;
    }
    const name = (local: string) => ooxmlName(target.name.prefix, local, target.name.namespaceUri);
    const range = ooxmlElement(name('pRg'));
    set(range, 'st', String(index));
    set(range, 'end', String(index));
    const text: Node = ooxmlElement(name('txEl'));
    text.children.push(range);
    target.children.push(text);
  }
}

/** Materialize the click schedule on the compiler's private copy. Sibling
 * effects that follow the paragraph build stay attached to the final click. */
export function writeParagraphClicks(timing: Node, shapes: readonly Shape[], boundedIds: ReadonlySet<string>) {
  if (!first(timing, 'bldLst')) return;
  const build = paragraphBuilds(timing), counts = paragraphCounts(shapes);
  const referenced = boundedIds.size ? referencesIn(timing) : undefined;
  let last = all(timing, 'cTn').reduce((max, node) => Math.max(max, Number(read(node, 'id')) || 0), 0);
  let expanded = 0;
  for (const groups of mainGroups(timing)) {
    groups.children = groups.children.flatMap((group: Node) => {
      if (group.kind !== 'element' || group.name.localName !== 'par' || group.name.namespaceUri !== timing.name.namespaceUri) return group;
      const step = click(group);
      if (!step || read(step.effect, 'bldLvl') !== undefined ||
          !plainBuild(build(step.shape, read(step.effect, 'grpId')))) return group;
      const total = counts.get(pptxLocalReferenceId(step.shape)!);
      if (!total) return group;
      const range = boundedIds.has(read(step.effect, 'id')) ? paragraphRange(step) : undefined;
      if (range) {
        if (range.to >= total || range.from === range.to || referenced?.(group)) return group;
      } else if (step.targets.some(target => target.children.length)) return group;
      const from = range?.from ?? 0, count = (range?.to ?? total - 1) - from + 1;
      expanded += count;
      if (expanded > 10_000) throw new RangeError('动画分段超过单页计算上限。');
      const clicks = [];
      if (count > 1) {
        const template = cloneOoxmlNode(group);
        const { phases, effects } = click(template)!;
        phases.children = [first(phases, 'par')];
        effects.children = [first(effects, 'par')];
        for (let i = 0; i + 1 < count; ++i) {
          const copy = cloneOoxmlNode(template);
          for (const node of all(copy, 'cTn')) {
            if (++last > 0xffffffff) throw new RangeError('PPTX timing node id space is exhausted');
            set(node, 'id', String(last));
          }
          targetParagraph(click(copy)!, from + i, !!range);
          clicks.push(copy);
        }
      }
      targetParagraph(step, from + count - 1, !!range);
      return [...clicks, group];
    });
  }
}

/** Fold only complete generated series. A hand-edited delay, range, order,
 * reference or competing target leaves the original native sequence intact. */
export function readParagraphClicks(timing: Node, shapes: readonly Shape[], boundedIds: Set<string>) {
  if (!first(timing, 'bldLst')) return timing;
  const ids = new Set<string>();
  let marked = false;
  for (const node of all(timing, 'cTn')) {
    const id = pptxLocalReferenceId(read(node, 'id'));
    if (!id || ids.has(id)) return timing;
    ids.add(id);
    if (read(node, 'bldLvl') === '0' || read(node, 'grpId') !== undefined) marked = true;
  }
  if (!marked) return timing;
  const logical = cloneOoxmlNode(timing);
  const counts = paragraphCounts(shapes), build = paragraphBuilds(logical);
  const referenced = referencesIn(timing);
  const boundedBuilds = new Set<string>();
  let changed = false;
  for (const groups of mainGroups(logical)) {
    for (let i = groups.children.length - 1; i >= 0; --i) {
      const group = groups.children[i];
      if (group.kind !== 'element' || group.name.localName !== 'par' || group.name.namespaceUri !== timing.name.namespaceUri) continue;
      const step = click(group);
      if (!step || !plainBuild(build(step.shape, read(step.effect, 'grpId')))) continue;
      const total = counts.get(pptxLocalReferenceId(step.shape)!);
      const range = paragraphRange(step);
      if (!total || !range || range.to >= total || range.from !== range.to) continue;
      const bounded = read(step.effect, 'bldLvl') === undefined;
      let count = total;
      if (bounded) {
        count = 1;
        while (count <= i && count <= range.to && count < 10_000) {
          const earlier = groups.children[i - count];
          const prior = earlier.kind === 'element' && click(earlier);
          if (!prior || prior.shape !== step.shape || read(prior.effect, 'grpId') !== read(step.effect, 'grpId')) break;
          const target = paragraphRange(prior);
          if (!target || target.from !== range.to - count || target.to !== target.from) break;
          ++count;
        }
        if (count === 1) continue;
      } else if (read(step.effect, 'bldLvl') !== '0' || range.to !== total - 1) continue;
      if (count > i + 1 || count > 10_000) continue;
      // A dependency on the last click, including its retained node ID,
      // pins the authored paragraph just as a dependency on the first does.
      const start = i + 1 - count;
      if (groups.children.slice(start, i + 1).some((node: Node) => node.kind !== 'element' || referenced(node))) return timing;
      groups.children.splice(start, count - 1);
      i -= count - 1;
      if (bounded) {
        boundedBuilds.add(read(step.effect, 'id'));
        for (const target of step.targets) set(first(first(target, 'txEl'), 'pRg'), 'st', String(range.to - count + 1));
      } else {
        for (const target of step.targets) target.children = [];
        set(step.effect, 'bldLvl');
      }
      changed = true;
    }
  }
  if (!changed) return timing;
  const check = cloneOoxmlNode(logical);
  writeParagraphClicks(check, shapes, boundedBuilds);
  if (!isDeepStrictEqual(check, timing)) return timing;
  for (const id of boundedBuilds) boundedIds.add(id);
  return logical;
}
