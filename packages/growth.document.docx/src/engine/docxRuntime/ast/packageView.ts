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
import { docxDefinitionView, type DefinitionWord } from './definitionView.js';
import { docxDrawingDeclarations } from './drawingDeclarations.js';
import { SUPPORTED_DOCX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { docxXmlPartLocations, type DocxXmlPart } from './xmlPart.js';
import { docxSharedValues } from './sharedValues.js';
import { docxPictureFields } from './pictureFields.js';
import { docxPropertyView } from './propertyValues.js';
import { freezeDocxTree } from './documentAst.js';
import { docxRelationshipFields, docxReferenceProblems, type MissingDocxTarget, type ReferenceProblem } from './nativeReferences.js';

const knownNamespaces: ReadonlySet<string> = SUPPORTED_DOCX_NAMESPACES;
const standardParts = freezeDocxTree([
  { part: 1, edition: 5, published: '2016-12' },
  { part: 2, edition: 5, published: '2021-12' },
  { part: 3, edition: 5, published: '2015-12' },
  { part: 4, edition: 5, published: '2016-12' },
]);

export function docxStandardProfile(profile: 'strict' | 'transitional') {
  const applicableParts = profile === 'strict' ? Object.freeze(standardParts.slice(0, 3)) : standardParts;
  return Object.freeze({ name: 'ECMA-376', profile, applicableParts });
}

type Attachment = Readonly<{
  id: string;
  sourcePart: string;
  kind: string;
  targetMode: string;
  targetPart?: string;
  contentType?: string;
  contentTypeSource?: string;
  diagnostic?: string;
}>;

export type DocxPackageView = {
  word?: DefinitionWord & { partDiagnostics?: readonly { part?: string }[] };
  source: {
    standard: ReturnType<typeof docxStandardProfile>;
    parts: readonly { path: string; contentType?: string; representation: 'xml-ast' | 'deferred-resource' | 'opaque-part' }[];
  };
  xmlParts: readonly DocxXmlPart[];
  container?: { auxiliary?: { attachments: readonly Attachment[] }; propertyParts?:{core?:string};properties?:{core?:Record<string,unknown>};coreDiagnostics?:readonly unknown[];
    parts?:readonly {path:string;contentType?:string;retainedDigest?:string}[];relationshipSets:Parameters<typeof docxReferenceProblems>[1]; missingTargets?:readonly MissingDocxTarget[] };
  sourceMissingTargets?:readonly MissingDocxTarget[];
  sourceReferenceProblems?:readonly ReferenceProblem[];
};

// Only inspect the current XML trees. The original counts are part of the
// import snapshot, so a retained error cannot hide a new occurrence.
function referenceReport(ast: DocxPackageView, part: string, xml?: DocxXmlPart) {
  if (!ast.container) return {};
  const source = new Set((ast.sourceMissingTargets ?? []).filter(item=>item.part===part)
    .map(item=>JSON.stringify([item.id,item.target])));
  const sourceSet = ast.container.relationshipSets.find(set=>set.relationshipPart===part);
  const owner = ast.container.relationshipSets.find(set=>set.sourcePart===part);
  const missing = (ast.container.missingTargets ?? []).filter(item=>item.part===part).map(({id,target})=>({
    kind:'missing-target', id, target, part, count:1,
    sourcePart:sourceSet?.sourcePart, relationshipPart:part,
    introduced:!source.has(JSON.stringify([id,target])),
  }));
  const key = ({kind,id,owner,retainedDigest}:ReferenceProblem) => JSON.stringify([kind,id,owner,retainedDigest]);
  const known = new Map((ast.sourceReferenceProblems ?? []).filter(item=>item.part===part).map(p=>[key(p),p.count]));
  const registry = (ast.container.parts ?? ast.source.parts).filter(p=>p.path===part);
  const issues = docxReferenceProblems(xml ? [xml] : [],ast.container.relationshipSets,registry).map(p=>({
    ...p, sourcePart:p.part, relationshipPart:owner?.relationshipPart,
    actualType:owner?.relationships.find(link=>link.id===p.id)?.type,
    introduced:p.count>(known.get(key(p))??0),
  }));
  const all = [...missing,...issues];
  return all.length ? {references:{total:all.length,items:all.slice(0,32).map(item=>({
    ...item, recovery:item.introduced ? ['undo','repair-before-save'] : ['retain-source','restore-from-original'],
  })),truncated:all.length>32}} : {};
}

type XmlNode = { kind: string; name?: { qualifiedName: string; namespaceUri: string }; children?: XmlNode[] };

type OpaqueNode = { kind:'opaque-xml'; name:string; namespace:string; path:readonly number[]; sourceSpan?: { start:number; end:number } };
function *opaqueNodes(part: DocxXmlPart) {
  const locations = docxXmlPartLocations(part);
  function *walk(node: XmlNode, path: readonly number[]): Generator<OpaqueNode, void, void> {
    if (node.kind === 'element' && node.name && !knownNamespaces.has(node.name.namespaceUri)) {
      yield { kind: 'opaque-xml', name: node.name.qualifiedName, namespace: node.name.namespaceUri,
        path, sourceSpan: locations?.get(node) };
      return;
    }
    for (const [index, child] of (node.children ?? []).entries()) {
      yield* walk(child, [...path, index]);
    }
  }
  yield* walk(part.tree, []);
}

export function readDocxPackageView(ast: DocxPackageView, id: string | undefined, offset: number, limit: number) {
  const { standard, parts } = ast.source;
  const changed = new Set(ast.xmlParts.filter(part => part.modified).map(part => part.path));
  const describe = (part: DocxPackageView['source']['parts'][number]) => ({
    ...part, ...(part.representation==='xml-ast' ? { modified:changed.has(part.path), origin:changed.has(part.path)?'ast':'source' } : {}),
  });
  if (id === undefined) {
    const end = Math.min(parts.length, offset + limit);
    return { standard, offset, total: parts.length, nextOffset: end < parts.length ? end : undefined, items: parts.slice(offset, end).map(describe) };
  }
  const part = parts.find(value => value.path === id);
  if (!part) throw new Error(`当前 Word AST 中没有部件 ${id}`);
  const xml = ast.xmlParts.find(value => value.path === part.path);
  const diagnostics = ast.word?.partDiagnostics?.filter(issue=>issue.part===part.path);
  const drawingDeclarations=xml&&docxDrawingDeclarations(xml,standard.profile,offset,limit);
  const sharedValues=xml&&docxSharedValues(xml,standard.profile,offset,limit);
  const pictureFields=xml&&docxPictureFields(xml,offset,limit);
  const propertyValues = xml && docxPropertyView(xml,standard.profile,part.contentType,offset,limit);
  const relationshipFields=xml&&ast.container&&docxRelationshipFields(xml,ast.container.relationshipSets,offset,limit);
  const attachments=ast.container?.auxiliary?.attachments.filter(item=>item.sourcePart===id);
  const detail = { ...describe(part), ...docxDefinitionView(ast.word,part.path,offset,limit), ...referenceReport(ast, part.path, xml),
    ...(drawingDeclarations?{drawingDeclarations}:{}),
    ...(sharedValues?{sharedValues}:{}),
    ...(pictureFields?{pictureFields}:{}),
    ...(propertyValues ? {propertyValues}:{}),
    ...(relationshipFields?{relationshipFields}:{}),
    ...(attachments?.length?{attachments:{
      offset,total:attachments.length,nextOffset:offset+limit<attachments.length?offset+limit:undefined,
      items:attachments.slice(offset,offset+limit).map(({id,kind,targetMode,targetPart,contentType,contentTypeSource,diagnostic})=>
        ({id,kind,targetMode,targetPart,contentType:contentTypeSource==='package'?contentType:undefined,diagnostic})),
    }}:{}),
    ...(diagnostics?.length ? { diagnostics } : {}),
    ...(ast.container?.propertyParts?.core===part.path ? {
      coreProperties:ast.container.properties?.core,coreDiagnostics:ast.container.coreDiagnostics ?? [],
    } : {}) };
  const items: OpaqueNode[] = [];
  let index = 0;
  for (const node of xml ? opaqueNodes(xml) : []) {
    if (index++ < offset) continue;
    if (items.length === limit) return { standard, part:detail, offset, nextOffset: offset + limit, items };
    items.push(node);
  }
  return { standard, part:detail, offset, items };
}
