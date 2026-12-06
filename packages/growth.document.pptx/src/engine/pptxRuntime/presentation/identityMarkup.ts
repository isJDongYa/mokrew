import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import {
  childOoxmlElements, firstOoxmlElement, getOoxmlAttribute,
  ooxmlElement, ooxmlName, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxNativeId } from '../ast/nodeIdentity.js';

const EXTENSION_URI = '{AD3F1B77-4B8E-4380-A8D3-1A1C91765B30}';
const IDENTITY_NAMESPACE = 'urn:mokrew:pptx:node-identity:1';
type XmlName = ReturnType<typeof ooxmlName>;
type XmlAttribute = { name: XmlName; value: string };
type XmlElement = { name: XmlName; attributes: XmlAttribute[]; children: unknown[] };
const createElement = ooxmlElement as unknown as (name: XmlName, attributes?: XmlAttribute[]) => XmlElement;

function extensionSlot(root: XmlElement) {
  const namespace = root.name.namespaceUri;
  const list: XmlElement | undefined = firstOoxmlElement(root, namespace, 'extLst');
  const extension = list && (childOoxmlElements(list, namespace, 'ext') as XmlElement[])
    .find(item => getOoxmlAttribute(item, '', 'uri') === EXTENSION_URI);
  return { namespace, list, extension };
}

export function readPptxRetiredIds(root: XmlElement, minimum: number, maximum: number): readonly string[] {
  const { extension } = extensionSlot(root);
  const identity = extension && firstOoxmlElement(extension, IDENTITY_NAMESPACE, 'retired');
  const stored: string = getOoxmlAttribute(identity, '', 'ids') ?? '';
  const ids = stored.split(/\s+/u).map((value: string) => pptxNativeId(value, minimum, maximum));
  return Object.freeze([...new Set(ids.filter(value => value !== undefined).map(String))]);
}

export function writePptxRetiredIds(root: XmlElement, ids: readonly string[]): boolean {
  const { namespace, list, extension } = extensionSlot(root);
  const identity = extension && firstOoxmlElement(extension, IDENTITY_NAMESPACE, 'retired');
  const value = ids.join(' ');
  if (identity && getOoxmlAttribute(identity, '', 'ids') === value || !identity && !ids.length) return false;
  if (list && extension && identity && !ids.length) {
    extension.children.splice(extension.children.indexOf(identity), 1);
    if (!childOoxmlElements(extension, undefined, undefined).length) list.children.splice(list.children.indexOf(extension), 1);
    if (!childOoxmlElements(list, undefined, undefined).length) root.children.splice(root.children.indexOf(list), 1);
    return true;
  }
  const targetList = list ?? createElement(ooxmlName(root.name.prefix, 'extLst', namespace));
  if (!list) root.children.push(targetList);
  const targetExtension = extension ?? createElement(ooxmlName(root.name.prefix, 'ext', namespace), [
    { name: ooxmlName('', 'uri', ''), value: EXTENSION_URI },
  ]);
  if (!extension) targetList.children.push(targetExtension);
  const target = identity ?? createElement(ooxmlName('mkIdentity', 'retired', IDENTITY_NAMESPACE), [
    { name: ooxmlName('xmlns', 'mkIdentity', OOXML_NAMESPACE.xmlns), value: IDENTITY_NAMESPACE },
  ]);
  if (!identity) targetExtension.children.push(target);
  setOoxmlAttribute(target, ooxmlName('', 'ids', ''), value);
  return true;
}
