// Typed subset shared by the flat grid adapter and local XML queries.
type Name={localName:string;namespaceUri:string;qualifiedName:string;prefix:string};
export type XmlNode=ElementNode|{kind:'text'|'cdata'|'comment'|'processingInstruction';value:string};
export type ElementNode={kind:'element';name:Name;attributes:{name:Name;value:string}[];children:XmlNode[]};
export function documentElement(tree:{children:XmlNode[]}):ElementNode{
  const root=tree.children.find(x=>x.kind==='element');
  if(!root||root.kind!=='element')throw new Error('Missing document element');
  return root;
}
