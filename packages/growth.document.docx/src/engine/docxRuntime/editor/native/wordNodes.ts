import { ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';

type Attributes = Record<string, string | number>;
type Name = ReturnType<typeof ooxmlName>;
export type NativeElement = { kind: 'element'; name: Name; attributes: { name: Name; value: string }[];
  children: Array<NativeElement | { kind:'text'; value:string }> };

// Keep names, attributes and text separate until the writer escapes them once.
export function wordNodes(namespaces: Record<string, string>) {
  const resolve = (qualified: string) => {
    const [prefix, local] = qualified.split(':');
    if (!local) return ooxmlName('', qualified, '');
    const uri = prefix === 'xmlns' ? 'http://www.w3.org/2000/xmlns/' : prefix === 'xml'
      ? 'http://www.w3.org/XML/1998/namespace' : namespaces[prefix!];
    if (!uri) throw new TypeError('Missing DOCX namespace for ' + prefix);
    return ooxmlName(prefix, local, uri);
  };
  function node(name: string, values: Attributes = {}, children: NativeElement['children'] = []): NativeElement {
    const attributes = Object.entries(values).map(([key, value]) => ({name:resolve(key),value:String(value)}));
    return { kind:'element', name:resolve(name), attributes, children };
  }
  const declarations = Object.fromEntries(Object.entries(namespaces).map(([prefix, uri]) => ['xmlns:' + prefix, uri]));
  return { node, declarations };
}

export function newWordPart(namespace: string, rootName: string, prefix = 'w', paragraph = false) {
  const { node, declarations } = wordNodes({ [prefix]: namespace });
  const root = node(prefix + ':' + rootName, declarations, paragraph ? [node(prefix + ':p')] : []);
  return { kind:'document' as const, children:[root] };
}
