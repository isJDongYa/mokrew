import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { readArchiveText } from '@mokrew/document/opc/opc/package';

type XmlTree = ReturnType<typeof parseOoxmlXml>;
type SourceSpan = { start: number; end: number };

export type DocxMainPart = Readonly<{
  path: string;
  tree: XmlTree;
  modified: boolean;
}>;

const locationsByTree = new WeakMap<XmlTree, WeakMap<object, SourceSpan>>();

export function readDocxMainPart(path: string, entries: ReadonlyMap<string, Uint8Array>): DocxMainPart {
  const bytes = entries.get(path);
  const source = bytes === undefined ? readArchiveText(entries, path) : decodeOoxmlXmlSource(bytes);
  const locations = new WeakMap<object, SourceSpan>();
  const tree = parseOoxmlXml(source, path, { locations });
  locationsByTree.set(tree, locations);
  return snapshot(path, tree, false);
}

export function docxMainPartLocations(part: DocxMainPart) {
  return locationsByTree.get(part.tree);
}

export function createDocxMainPartDraft(part: DocxMainPart) {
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
    commit: () => snapshot(part.path, tree, true),
  };
}

function snapshot(path: string, tree: XmlTree, modified: boolean): DocxMainPart {
  freezeXml(tree);
  return Object.freeze({ path, tree, modified });
}

function freezeXml(value: object) {
  for (const child of Object.values(value)) {
    if (child && typeof child === 'object' && !Object.isFrozen(child)) freezeXml(child);
  }
  Object.freeze(value);
}
