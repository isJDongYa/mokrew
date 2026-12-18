import { docxStage } from '../diagnostics.js';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { docxXmlPartLocations, docxXmlPartSource, originalDocxXmlPartBytes, type DocxXmlPart } from '../ast/xmlPart.js';

export function docxXmlPartBytes(part: DocxXmlPart) {
  const original = originalDocxXmlPartBytes(part);
  if (original) return Buffer.from(original);
  const source=docxXmlPartSource(part);
  if (source) {
    const encoded=serializeChanges(part,source);
    if (encoded) {
      docxStage('encode-xml',part.path);
      return encoded;
    }
  }
  return serializeDocxXmlTree(part);
}

export function serializeDocxXmlTree(part: DocxXmlPart) {
  docxStage('encode-xml', part.path);
  const document = part.tree as DocxXmlPart['tree'] & { declaration?: { encoding?: string } };
  const declaration = document.declaration;
  const utf8Document = declaration?.encoding
    ? { ...document, declaration: { ...declaration, encoding: 'UTF-8' } }
    : document;
  // XML normalizes literal CR to LF on read. Keep the CRs decoded from
  // character references in text nodes when rewriting an adjacent paragraph.
  return Buffer.from(serializeOoxmlXml(utf8Document).replaceAll('\r', '&#xD;'), 'utf8');
}

type Name = {qualifiedName:string;namespaceUri?:string};
type XmlNode = {kind:string; name?:Name; value?:string; target?:string; declaration?:{encoding?:string};
  attributes?:readonly {name:Name;value:string}[]; children?:readonly XmlNode[]};
function sameName(a:Name|undefined,b:Name|undefined) {
  return a?.qualifiedName===b?.qualifiedName && a?.namespaceUri===b?.namespaceUri;
}
function sameTag(a:XmlNode,b:XmlNode) {
  const attrs=a.attributes??[],rhs=b.attributes??[];
  return a.kind===b.kind && sameName(a.name,b.name) && a.target===b.target && a.value===b.value &&
    attrs.length===rhs.length && attrs.every((attr,i)=>attr.value===rhs[i]!.value && sameName(attr.name,rhs[i]!.name));
}

// The AST chooses which complete elements to emit. Unchanged siblings,
// namespace declarations, comments and XML declaration retain source bytes.
// Any unproven boundary falls back to the whole-tree encoder.
function serializeChanges(part:DocxXmlPart,source:DocxXmlPart) {
  const original=originalDocxXmlPartBytes(source),locations=docxXmlPartLocations(source);
  const before:XmlNode=source.tree,after:XmlNode=part.tree;
  if (!original || !locations || original[0]===0 || original[1]===0 || original[0]===0xff || original[0]===0xfe ||
      (before.declaration?.encoding && !/^utf-?8$/iu.test(before.declaration.encoding)) ||
      JSON.stringify(before.declaration)!==JSON.stringify(after.declaration))return;
  const changes:{start:number;end:number;node:XmlNode}[]=[];
  const visit=(a:XmlNode,b:XmlNode):boolean=>{
    if(a===b)return true;
    const old=a.children??[],next=b.children??[];
    const checkpoint=changes.length;
    if(sameTag(a,b) && old.length===next.length && old.every((item,i)=>visit(item,next[i]!)))return true;
    changes.length=checkpoint;
    const span=locations.get(a);
    if (!span || a.kind!=='element' || b.kind!=='element')return false;
    changes.push({...span,node:b});
    return true;
  };
  if (!visit(before,after))return;
  if (!changes.length)return Buffer.from(original);
  const bom=original[0]===0xef&&original[1]===0xbb&&original[2]===0xbf;
  const text=new TextDecoder('utf-8',{fatal:true}).decode(original);
  const chunks:string[]=bom?['\ufeff']:[];
  let cursor=0;
  for(const {start,end,node} of changes) {
    if(start<cursor || end<=start || text[start]!=='<' || text[end-1]!=='>')return;
    const encoded=serializeOoxmlXml({kind:'document',children:[node]}).replaceAll('\r','&#xD;');
    chunks.push(text.slice(cursor,start),encoded);
    cursor=end;
  }
  chunks.push(text.slice(cursor));
  return Buffer.from(chunks.join(''),'utf8');
}
