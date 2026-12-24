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
import { optionalField } from '@mokrew/contracts/field-values';
import { pdfStructureInclusionRules } from './pdfStructureInclusionRules.js';
import { isStandardPdfStructureRole } from './pdfStructureRoles.js';

interface StructureKid {
  kind: string;
  ref?: string;
}
interface StructureElement {
  id: string;
  ref?: string;
  treeParentId?: string;
  mismatchedParent?: boolean;
  effectiveRole?: { role?: string; namespace?: { standard?: string }; cycle?: boolean };
  kids: StructureKid[];
}
interface HierarchyIssue {
  parent: string;
  child?: string;
  parentId?: string;
  childId?: string;
  reason: 'parent' | 'quantity' | 'sequence' | 'grouping' | 'namespace' | 'links' | 'content';
}
interface Child {
  role: string;
  id?: string;
}

const transparent = new Set(['Part','Div','NonStruct']);
const inline = new Set('Sub Lbl Em Strong Span Quote Reference Ruby RB RT RP Warichu WT WP'.split(' '));
const contentItem = 'content-item';
const root = 'StructTreeRoot';
const unknown = 'unknown-structure';
const rules = new Map(Object.entries(pdfStructureInclusionRules).map(([parent, row]) => [parent,
  new Map(Object.entries({...row}).flatMap(([kind, children]) => children.split(' ').map(child => [child, kind] as const))),
]));

function roleOf(element: StructureElement): string {
  const { role, namespace, cycle } = element.effectiveRole ?? {};
  if (!role || cycle) return unknown;
  if (namespace?.standard === 'MathML') return 'MathML';
  if (!namespace?.standard || !isStandardPdfStructureRole(role, namespace.standard)) return unknown;
  return /^H[1-9][0-9]*$/u.test(role) ? 'Hn' : role;
}

export function inspectPdfStructureHierarchy(tree: { elements: StructureElement[]; topLevelKids?: StructureKid[] } | undefined) {
  const issues: HierarchyIssue[] = [];
  const manual: HierarchyIssue[] = [];
  const elements = tree?.elements ?? [];
  const byRef = new Map(elements.flatMap(element => element.ref ? [[element.ref, element] as const] : []));
  const inlineByParent = new Map<string, StructureElement[]>();
  for (const element of elements) {
    if (element.ref) continue;
    const parent = element.treeParentId ?? root;
    const children = inlineByParent.get(parent) ?? [];
    children.push(element);
    inlineByParent.set(parent, children);
  }
  const roles = new Map(elements.map(element => [element.id, roleOf(element)]));
  const childrenOf = (parent: string, kids: StructureKid[]): Child[] => {
    let inlineIndex = 0;
    return kids.map(kid => {
      if (kid.kind === 'unresolved') return { role: unknown };
      if (kid.kind !== 'element') return { role: contentItem };
      const element = kid.ref ? byRef.get(kid.ref) : inlineByParent.get(parent)?.[inlineIndex++];
      const role = element && roles.get(element.id);
      return { role: role ?? unknown, ...optionalField('id', element?.id) };
    });
  };
  const children = new Map(elements.map(element => [element.id, childrenOf(element.id, element.kids)]));
  const top = childrenOf(root, tree?.topLevelKids ?? []);
  const topDocument = elements.find(element => element.id === top[0]?.id);
  if (top.length !== 1 || top[0]?.role !== 'Document' || topDocument?.effectiveRole?.namespace?.standard !== 'PDF2.0') {
    issues.push({ parent:root, ...optionalField('child', top[0]?.role), ...optionalField('childId', top[0]?.id), reason:'quantity' });
  }

  function inheritedChildren(kids: Child[], remainingDepth: number, visited: Set<string>): Child[] {
    return kids.flatMap(child => {
      if (!child.id || !transparent.has(child.role)) return [child];
      if (!remainingDepth || visited.has(child.id)) return [{ role:unknown, id:child.id }];
      visited.add(child.id);
      return inheritedChildren(children.get(child.id) ?? [], remainingDepth - 1, visited);
    });
  }
  const parentsWithBrokenLinks = new Set<string>();
  const existingChildren = new Set<string>();
  for (const [parentId, kids] of [[root,top] as const,...children]) for (const child of kids) {
    if (!child.id) continue;
    if (existingChildren.has(child.id)) parentsWithBrokenLinks.add(parentId);
    existingChildren.add(child.id);
  }
  for (const element of elements) {
    const parent = roles.get(element.id) ?? unknown;
    const parentId = element.id;
    const declaredRules = rules.get(parent);
    if (element.mismatchedParent || parentsWithBrokenLinks.has(parentId)) issues.push({ parent, parentId, reason:'links' });
    if (parent === unknown) {
      manual.push({ parent, parentId, reason:'namespace' });
      continue;
    }
    if (parent === 'MathML') continue;
    const actualKids = children.get(parentId) ?? [];
    for (const child of actualKids) {
      if (child.role === unknown) {
        manual.push({ parent, parentId, ...optionalField('childId', child.id), reason:'namespace' });
        continue;
      }
      if (child.role === 'MathML' && parent === 'Formula') continue;
      if (!declaredRules?.has(child.role)) {
        issues.push({ parent, child:child.role, parentId, ...optionalField('childId', child.id), reason:'parent' });
      }
    }
    if (transparent.has(parent)) continue;
    const direct = new Set(actualKids);
    const semanticKids = inheritedChildren(actualKids, 80, new Set([parentId]));
    const grouped = !semanticKids.some(child => child.role === contentItem || inline.has(child.role));
    const counts = new Map<string, number>();
    for (const child of semanticKids) {
      const kind = declaredRules?.get(child.role);
      const count = (counts.get(child.role) ?? 0) + 1;
      counts.set(child.role, count);
      const location = { parent, child:child.role, parentId, ...optionalField('childId', child.id) };
      if (kind === 'once' && count > 1 || child.role === 'Caption' && count > 1 && kind === 'grouped') {
        issues.push({ ...location, reason:'quantity' });
      } else if (kind === 'grouped' && !grouped) {
        issues.push({ ...location, reason:'grouping' });
      } else if (kind === 'special' && child.role === contentItem) {
        manual.push({ ...location, reason:'content' });
      } else if (!kind && !direct.has(child) && child.role !== unknown && child.role !== 'MathML') {
        issues.push({ ...location, reason:'parent' });
      }
    }
    if (parent === 'Ruby' || parent === 'Warichu') {
      const sequence = semanticKids.map(child => child.role).filter(child => declaredRules?.get(child) === 'sequence').join(' ');
      const valid = parent === 'Ruby' ? sequence === 'RB RT' || sequence === 'RB RP RT RP' : sequence === 'WP WT WP';
      if (!valid) issues.push({ parent, parentId, reason:'sequence' });
    }
  }
  return { passed:issues.length ? false : manual.length ? null : true, issues, manual };
}
