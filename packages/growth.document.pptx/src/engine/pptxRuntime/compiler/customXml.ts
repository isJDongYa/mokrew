import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { customXmlNamespaces, type CustomXmlEdit } from '../ast/customXml.js';

type Element = { name:{ prefix:string }; attributes:{ name:ReturnType<typeof ooxmlName> }[] };
export function writePptxCustomXml(entries: Map<string,Uint8Array>, edits: readonly CustomXmlEdit[] | undefined,
  conformance: keyof typeof customXmlNamespaces) {
  if (!edits?.length) return;
  const ns = customXmlNamespaces[conformance];
  const prepared = new Map<string,ReturnType<typeof parseOoxmlXml>>();
  for (const { partPath, role, index, field, value } of edits) {
    if (!entries.has(partPath)) throw new Error('Missing PPTX custom XML metadata part');
    const document = prepared.get(partPath) ?? parseOoxmlXml(readArchiveText(entries,partPath),partPath);
    const rootName = role === 'schemaReference' ? 'datastoreItem'
      : role === 'schemaLibrary' ? 'schemaLibrary' : 'additionalCharacteristics';
    const uri = rootName==='datastoreItem' && childOoxmlElements(document,ns[rootName]+'DataProps',rootName).length
      ? ns[rootName]+'DataProps' : ns[rootName];
    const [root] = childOoxmlElements(document,uri,rootName);
    const owner = rootName === 'datastoreItem' ? childOoxmlElements(root!,uri,'schemaRefs')[0] : root;
    const name = role === 'schemaReference' ? 'schemaRef' : role === 'schemaLibrary' ? 'schema' : 'characteristic';
    const node = childOoxmlElements(owner!,uri,name)[index] as Element | undefined;
    if (!node) throw new Error('PPTX custom XML metadata target is no longer present');
    const attrUri = role === 'characteristic' ? '' : uri;
    const attribute = node.attributes.find(a => a.name.namespaceUri === attrUri && a.name.localName === field);
    let prefix = attribute?.name.prefix ?? node.name.prefix;
    if (attrUri && !prefix) {
      // A default element namespace does not qualify attributes.
      prefix = 'mkds';
      let n = 0;
      while (node.attributes.some(a => a.name.qualifiedName === 'xmlns:' + prefix)) prefix = 'mkds' + ++n;
      setOoxmlAttribute(node,ooxmlName('xmlns',prefix,'http://www.w3.org/2000/xmlns/'),uri);
    }
    setOoxmlAttribute(node,ooxmlName(attrUri ? prefix : '',field,attrUri),value);
    prepared.set(partPath,document);
  }
  for (const [path,document] of prepared) writeArchiveText(entries,path,serializeOoxmlXml(document));
}
