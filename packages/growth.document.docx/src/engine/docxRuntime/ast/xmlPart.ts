import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

type XmlTree = ReturnType<typeof parseOoxmlXml>;
type SourceSpan = { start: number; end: number };

export type DocxXmlPart = Readonly<{
  path: string;
  tree: XmlTree;
  modified: boolean;
}>;

const locationsByTree = new WeakMap<XmlTree, WeakMap<object, SourceSpan>>();
const originalBytesByTree = new WeakMap<XmlTree, Uint8Array>();
// Pin only the immutable import, never an intermediate edit or an archive
// handle. Its element extents can be used by the incremental XML compiler.
const sources = new WeakMap<XmlTree, DocxXmlPart>();
function inheritSource(part:DocxXmlPart,tree:XmlTree) {
  const source=sources.get(part.tree)??part;
  if(originalBytesByTree.has(source.tree))sources.set(tree,source);
}
export function docxXmlPartSource(part:DocxXmlPart) {
  const source=sources.get(part.tree);
  if (source?.path===part.path) return source;
}

export type DocxArchiveReader = Pick<ReadonlyMap<string, Uint8Array>, 'get' | 'has' | 'keys' | 'size'> & {
  peekXmlTree?: (path: string) => XmlTree | undefined;
};

export function parsedDocxXmlPart(path: string, tree: XmlTree, locations: WeakMap<object, SourceSpan>,
  bytes?: Uint8Array): DocxXmlPart {
  locationsByTree.set(tree, locations);
  if (bytes !== undefined) originalBytesByTree.set(tree, bytes);
  return snapshot(path, tree, false);
}

export function originalDocxXmlPartBytes(part: DocxXmlPart) {
  return originalBytesByTree.get(part.tree);
}

export function forkDocxXmlPart(part: DocxXmlPart, path: string): DocxXmlPart {
  return Object.freeze({ ...part, path });
}

export function docxXmlPartLocations(part: Pick<DocxXmlPart,'tree'>) {
  return locationsByTree.get(part.tree);
}

/** Copy just the requested subtree and its ancestors. The location map is append-only:
 * new nodes have fresh identities and old nodes keep their immutable source spans. */
export function editDocxSubtree(part: DocxXmlPart, path: readonly number[], edit: (draft: any) => void) {
  const locations = locationsByTree.get(part.tree);
  function remember(source: any, copy: any) {
    const span = locations?.get(source);
    if (span) locations!.set(copy, span);
    return copy;
  }
  function clone(node: any): any {
    if (node.kind === 'text') return remember(node, { ...node });
    const copy = structuredClone(node);
    function map(source: any, target: any) {
      remember(source, target);
      source.children?.forEach((child: any, i: number) => map(child, target.children[i]));
    }
    map(node, copy);
    return copy;
  }
  function descend(node: any, depth: number): any {
    if (depth === path.length) {
      const draft = clone(node);
      edit(draft);
      freezeXml(draft);
      return draft;
    }
    const i = path[depth]!;
    // The XML child lists are dense frozen arrays. The array iterator
    // avoids the generic per-index slice path on frozen V8 arrays.
    const children = [...node.children];
    children[i] = descend(children[i], depth + 1);
    // All siblings and the parent's attributes belong to the frozen input snapshot.
    // Walking the entire body again here makes each keystroke visit every paragraph.
    Object.freeze(children);
    return remember(node, Object.freeze({ ...node, children }));
  }
  const tree = descend(part.tree, 0);
  inheritSource(part,tree);
  if (locations) locationsByTree.set(tree, locations);
  return changedDocxXmlPart(part.path, tree);
}

export function createDocxXmlPartDraft(part: DocxXmlPart) {
  const tree = structuredClone(part.tree);
  inheritSource(part,tree);
  const original = locationsByTree.get(part.tree);
  if (original) {
    const copied = new WeakMap<object, SourceSpan>();
    const retainLocation = (source: { children?: object[] }, target: { children?: object[] }) => {
      const span = original.get(source);
      if (span) copied.set(target, span);
      source.children?.forEach((child, index) => {
        const copy = target.children?.[index];
        if (copy) retainLocation(child, copy);
      });
    };
    retainLocation(part.tree, tree);
    locationsByTree.set(tree, copied);
  }
  return {
    tree,
    commit: () => changedDocxXmlPart(part.path, tree),
  };
}

export function changedDocxXmlPart(path: string, tree: XmlTree): DocxXmlPart {
  return snapshot(path, tree, true);
}

function snapshot(path: string, tree: XmlTree, modified: boolean): DocxXmlPart {
  freezeXml(tree);
  return Object.freeze({ path, tree, modified });
}

function freezeXml(value: object) {
  if (Object.isFrozen(value)) return;
  for (const child of Object.values(value)) {
    if (child && typeof child === 'object') freezeXml(child);
  }
  Object.freeze(value);
}
