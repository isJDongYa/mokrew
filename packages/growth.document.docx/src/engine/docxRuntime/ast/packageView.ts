import { SUPPORTED_DOCX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { docxXmlPartLocations, type DocxXmlPart } from './xmlPart.js';
import { freezeDocxTree } from './documentAst.js';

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

export type DocxPackageView = {
  source: {
    standard: ReturnType<typeof docxStandardProfile>;
    parts: readonly { path: string; contentType?: string; representation: 'xml-ast' | 'deferred-resource' | 'opaque-part' }[];
  };
  xmlParts: readonly DocxXmlPart[];
};

type XmlNode = { kind: string; name?: { qualifiedName: string; namespaceUri: string }; children?: XmlNode[] };

function *opaqueNodes(part: DocxXmlPart) {
  const locations = docxXmlPartLocations(part);
  function *walk(node: XmlNode, path: readonly number[]): Generator<unknown> {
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
  const items = [];
  let index = 0;
  for (const node of xml ? opaqueNodes(xml) : []) {
    if (index++ < offset) continue;
    if (items.length === limit) return { standard, part:describe(part), offset, nextOffset: offset + limit, items };
    items.push(node);
  }
  return { standard, part:describe(part), offset, items };
}
