import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import type { DocxXmlPart } from './xmlPart.js';

type LinkSet = {sourcePart:string; relationships:readonly {id:string; type:string}[]};
type Tag = {namespaceUri:string; localName:string};
type Tree = {name?:Tag; attributes?: readonly {name:Tag; value:string}[]; children?:readonly Tree[]};
type Markers = Map<string, {starts:number; ends:number; missing:number}>;
type NativeIndex = {
  references: {id:string; owner:string; image:boolean}[];
  markers: Markers;
  commentRanges: Markers;
};
export type MissingDocxTarget = Readonly<{ part: string; id: string; target: string }>;
export type ReferenceProblem = Readonly<{part:string; kind:string; id:string; owner:string; count:number}>;
const byPart = new WeakMap<DocxXmlPart,NativeIndex>();

function nativeIndex(part:DocxXmlPart) {
  const cached = byPart.get(part);
  if (cached) return cached;
  const index:NativeIndex = {references:[], markers:new Map(), commentRanges:new Map()};
  function visit(node:Tree) {
    const tag = node.name;
    if (tag) {
      const local = tag.localName;
      const word = tag.namespaceUri === ns.wordprocessingml || tag.namespaceUri === ns.strictWordprocessingml;
      const comment = local === 'commentRangeStart' || local === 'commentRangeEnd';
      if (word && (comment || local === 'bookmarkStart' || local === 'bookmarkEnd')) {
        const markers = comment ? index.commentRanges : index.markers;
        const id = node.attributes?.find(a => a.name.localName === 'id' && a.name.namespaceUri === tag.namespaceUri)?.value ?? '';
        const counts = markers.get(id) ?? {starts:0, ends:0, missing:0};
        if (!id) ++counts.missing;
        if (local.endsWith('Start')) ++counts.starts;
        else ++counts.ends;
        markers.set(id,counts);
      }
      for (const {name,value} of node.attributes ?? []) {
        if (name.namespaceUri !== ns.relationshipAttributes && name.namespaceUri !== ns.strictRelationshipAttributes) continue;
        if (!['id','embed','link'].includes(name.localName)) continue;
        index.references.push({id:value,owner:local + '/@' + name.localName,image:local === 'blip' || local === 'svgBlip'});
      }
    }
    for (const child of node.children ?? []) visit(child);
  }
  visit(part.tree);
  if (Object.isFrozen(part)) byPart.set(part,index);
  return index;
}

// The same rId in a header and in the main story denotes two independent relationships.
// An authored defect may survive a round trip but must not multiply or move to a new owner.
export function docxReferenceProblems(parts: Iterable<DocxXmlPart>, sets:readonly LinkSet[]) {
  const relationships = new Map(sets.map(set => [set.sourcePart,new Map(set.relationships.map(r => [r.id,r.type]))]));
  const problems = new Map<string,ReferenceProblem>();
  for (const part of parts) {
    const add = (kind:string,id:string,owner:string,count=1) => {
      const key = JSON.stringify([part.path,kind,id,owner]);
      problems.set(key,Object.freeze({part:part.path,kind,id,owner,count:count+(problems.get(key)?.count ?? 0)}));
    };
    const links = relationships.get(part.path);
    const {references,markers,commentRanges} = nativeIndex(part);
    for (const {id,owner,image} of references) {
      const type = links?.get(id);
      if (!type) add('missing-relationship',id,owner);
      else if (image && !type.endsWith('/image')) add('invalid-image-relationship',id,owner);
    }
    // Point comments have no range markers. Keep their IDs separate from
    // bookmarks and compare each start/end imbalance with the imported part.
    for (const [id, {starts,ends,missing}] of commentRanges) {
      if (missing) add('missing-comment-id',id,'commentRange',missing);
      if (starts !== ends) add('unpaired-comment',id,starts > ends ? 'commentRangeStart' : 'commentRangeEnd',Math.abs(starts-ends));
    }
    for (const [id, {starts,ends,missing}] of markers) {
      if (missing) add('missing-bookmark-id',id,'bookmark',missing);
      if (starts !== ends) add('unpaired-bookmark',id,starts > ends ? 'bookmarkStart' : 'bookmarkEnd', Math.abs(starts-ends));
      if (Math.min(starts,ends)>1) add('duplicate-bookmark',id,'bookmark',Math.min(starts,ends)-1);
    }
  }
  return Object.freeze([...problems.values()]);
}

export function assertDocxReferences(parts:Iterable<DocxXmlPart>, sets:readonly LinkSet[], original:readonly ReferenceProblem[] = []) {
  const key = ({part,kind,id,owner}:ReferenceProblem) => JSON.stringify([part,kind,id,owner]);
  const known = new Map(original.map(problem => [key(problem),problem.count]));
  const issue = docxReferenceProblems(parts,sets).find(problem => problem.count > (known.get(key(problem)) ?? 0));
  if (issue) throw new Error(`DOCX ${issue.kind} in ${issue.part} at ${issue.owner}#${issue.id}`);
}
