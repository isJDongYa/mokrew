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
type Link = {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly resolvedTarget: string;
  readonly targetMode: 'Internal' | 'External';
};
type SetRecord = { readonly sourcePart: string; readonly relationshipPart?: string; readonly relationships: readonly Link[] };
type Part = { readonly partPath: string; readonly bytes: number; readonly contentType?: string };
type Source = {
  readonly relationshipSets: readonly SetRecord[];
  readonly parts: readonly Part[];
  readonly presentationPart: string;
  readonly contentTypes: { readonly defaults: Readonly<Record<string, string>>; readonly overrides: Readonly<Record<string, string>> };
};
type Edge = Readonly<{
  owner: string;
  relationshipPart?: string;
  link: Link;
  kind: string;
  destination?: string;
  status: 'external' | 'internal' | 'missing';
}>;
const standard = new Set([
  'officeDocument', 'slide', 'slideLayout', 'slideMaster', 'notesMaster', 'handoutMaster', 'notesSlide',
  'theme', 'themeOverride', 'presProps', 'viewProps', 'printerSettings', 'tableStyles', 'comments', 'commentAuthors',
  'image', 'audio', 'video', 'hyperlink', 'font', 'chart', 'chartUserShapes', 'oleObject', 'package', 'tags',
  'diagramData', 'diagramLayout', 'diagramQuickStyle', 'diagramColors', 'vmlDrawing', 'customXml', 'customXmlProps',
  'custom-properties', 'customProperties', 'extended-properties', 'extendedProperties', 'customProperty',
]);
const opc = new Set(['metadata/thumbnail', 'metadata/core-properties', 'digital-signature/origin', 'digital-signature/signature',
  'digital-signature/certificate']);
const extensions = new Set(['media', 'chartEx', 'chartStyle', 'chartColorStyle', 'diagramDrawing', 'model3d',
  'vbaProject', 'vbaProjectSignature', 'comments', 'authors', 'person', 'tags', 'ink', 'closedCaptions']);
function classify(uri: string) {
  const office = /^http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument)\/relationships\/(.+)$/u.exec(uri);
  if (uri === 'http://purl.oclc.org/ooxml/officeDocument/relationships/metadata/thumbnail') return 'metadata/thumbnail';
  if (office?.[1] && standard.has(office[1])) return office[1];
  const pack = /^http:\/\/schemas\.openxmlformats\.org\/package\/2006\/relationships\/(.+)$/u.exec(uri);
  if (pack?.[1] && opc.has(pack[1])) return pack[1];
  const extension = /^http:\/\/schemas\.microsoft\.com\/office\/\d{4}(?:\/\d{2})?\/relationships\/(.+)$/u.exec(uri);
  return extension?.[1] && extensions.has(extension[1]) ? extension[1] : 'unknown';
}

// Cache only immutable parser results. Import and clipboard projections can
// supply transient, mutable sets with renamed owners and must not be cached.
const owners = new WeakMap<readonly SetRecord[], Map<string, SetRecord>>();
const none = Object.freeze([]);
export function pptxOwnerRelationships(model: Pick<Source, 'relationshipSets'>, owner: string) {
  const sets = model.relationshipSets;
  if (!Object.isFrozen(sets)) return sets.find(set => set.sourcePart === owner)?.relationships ?? none;
  let lookup = owners.get(sets);
  if (!lookup) {
    lookup = new Map<string, SetRecord>();
    for (const set of sets) if (!lookup.has(set.sourcePart)) lookup.set(set.sourcePart, set);
    owners.set(sets, lookup);
  }
  return lookup.get(owner)?.relationships ?? none;
}

const indexes = new WeakMap<Source, ReturnType<typeof indexSource>>();

/** Source package only. Current edits and staged relationships belong to the
 * live AST and must be considered separately by writers and deletion checks. */
export function pptxSourceGraph(source: Source) {
  const cached = indexes.get(source);
  if (cached) return cached;
  const index = indexSource(source);
  if (Object.isFrozen(source) && Object.isFrozen(source.relationshipSets) && Object.isFrozen(source.parts)) indexes.set(source, index);
  return index;
}

function indexSource(source: Source) {
  const parts = new Map(source.parts.map(part => [part.partPath, part]));
  const incoming = new Map<string, Edge[]>();
  const outgoing = new Map<string, Edge[]>();
  const scoped = new Map<string, Map<string, Edge>>();
  for (const set of source.relationshipSets) {
    const owner = set.sourcePart;
    const edges = outgoing.get(owner) ?? [];
    const ids = scoped.get(owner) ?? new Map<string, Edge>();
    outgoing.set(owner, edges);
    scoped.set(owner, ids);
    for (const link of set.relationships) {
      const destination = link.targetMode === 'Internal' ? link.resolvedTarget.split(/[?#]/u, 1)[0] : undefined;
      const edge: Edge = Object.freeze({ owner, ...optionalField('relationshipPart', set.relationshipPart), link,
        kind: classify(link.type), ...optionalField('destination', destination), status: destination === undefined ? 'external'
          : parts.has(destination) ? 'internal' : 'missing' });
      edges.push(edge);
      if (ids.has(link.id)) throw new Error('Duplicate PPTX relationship in ' + owner + ': ' + link.id);
      ids.set(link.id, edge);
      if (destination !== undefined) {
        const references = incoming.get(destination) ?? [];
        references.push(edge);
        incoming.set(destination, references);
      }
    }
  }
  for (const edges of incoming.values()) Object.freeze(edges);
  for (const edges of outgoing.values()) Object.freeze(edges);
  function reachable(start = '', signal?: AbortSignal) {
    const visited = new Set<string>([start]);
    const edges: Edge[] = [];
    // Set iteration also visits later additions, without recursing through
    // slide/layout/master cycles. External destinations are never opened.
    for (const owner of visited) {
      signal?.throwIfAborted();
      for (const edge of outgoing.get(owner) ?? []) {
        edges.push(edge);
        if (edge.status === 'internal' && edge.destination !== undefined) visited.add(edge.destination);
      }
    }
    visited.delete('');
    return Object.freeze({ parts: Object.freeze([...visited].filter(path => parts.has(path))), edges: Object.freeze(edges) });
  }
  return Object.freeze({
    root: source.presentationPart, declarations: source.contentTypes, part: (path: string) => parts.get(path),
    edge: (owner: string, id: string) => scoped.get(owner)?.get(id),
    outgoing: (owner: string): readonly Edge[] => outgoing.get(owner) ?? none,
    incoming: (target: string): readonly Edge[] => incoming.get(target) ?? none,
    reachable,
  });
}
