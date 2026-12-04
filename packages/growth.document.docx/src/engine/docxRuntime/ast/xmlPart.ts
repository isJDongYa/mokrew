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

export type DocxArchiveReader = Pick<ReadonlyMap<string, Uint8Array>, 'get' | 'has' | 'keys' | 'size'>;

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

export function docxXmlPartLocations(part: DocxXmlPart) {
  return locationsByTree.get(part.tree);
}

export function createDocxXmlPartDraft(part: DocxXmlPart) {
  const tree = structuredClone(part.tree);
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
  for (const child of Object.values(value)) {
    if (child && typeof child === 'object' && !Object.isFrozen(child)) freezeXml(child);
  }
  Object.freeze(value);
}
