import { createHash } from 'node:crypto';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { preservedDocxText } from './nativeReferences.js';
import type { DocxXmlPart } from './xmlPart.js';

type Link = {id:string;type:string;target:string;targetMode:string;resolvedTarget:string};
type Package = {
  relationshipSets:readonly {sourcePart:string;relationships:readonly Link[]}[];
  parts:readonly {path:string;contentType?:string}[];
};
type Reader = Pick<ReadonlyMap<string,Uint8Array>,'get'>;
type Fingerprint = Readonly<{part:string;digest:string;targets:readonly string[]}>;
type Protected = {sourceTextMarkup?:readonly Fingerprint[];xmlParts:readonly DocxXmlPart[]};

// Keep the source reader out of the AST. Opening an unrelated story must not
// decompress a vendor payload just to establish its original relationship.
const originals = new WeakMap<readonly Fingerprint[],Reader>();

function fingerprint(part:DocxXmlPart, model:Package) {
  const items = preservedDocxText(part);
  if (!items.length) return;
  const references = new Set<string>();
  // Keep the order and multiplicity of the markup, even when two occurrences
  // point to the same local relationship. Source offsets can change on edit.
  const xml = JSON.stringify(items,(key,value)=>{
    if (key==='sourceSpan') return;
    const uri = value?.name?.namespaceUri;
    if ((uri===ns.relationshipAttributes || uri===ns.strictRelationshipAttributes)
      && typeof value.value==='string') references.add(value.value);
    return value;
  });
  const targets = new Set<string>();
  const local = model.relationshipSets.find(set=>set.sourcePart===part.path)?.relationships;
  const links = [...references].map(id=>{
    const link = local?.find(item=>item.id===id);
    if (!link) return [id,null];
    const path = link.targetMode==='Internal' ? link.resolvedTarget.split(/[?#]/u,1)[0] : undefined;
    if (path) targets.add(path);
    const type = path && model.parts.find(item=>item.path===path)?.contentType;
    return [id,link.type,link.targetMode,link.target,link.resolvedTarget,type];
  });
  const digest = createHash('sha256').update(xml).update(JSON.stringify(links)).digest('hex');
  return Object.freeze({part:part.path,digest,targets:Object.freeze([...targets])});
}

export function retainTextMarkup(parts:Iterable<DocxXmlPart>, model:Package, entries:Reader) {
  const result:Fingerprint[]=[];
  for (const part of parts) {
    const item = fingerprint(part,model);
    if (item) result.push(item);
  }
  if (result.length) originals.set(result,entries);
  return Object.freeze(result);
}

function lost(part:string):never {
  throw Object.assign(new Error('无法保留未识别的文字扩展及其关联内容，操作已取消。'+part),
    {code:'docx-text-extension-loss',part});
}

// Validate the draft before commit and the actual encoded parts before ZIP
// output. The original relationship can survive even after its owner is gone.
export function assertTextMarkup(ast:Protected, model:Package, entries:Reader, compiled=false) {
  const baseline = ast.sourceTextMarkup;
  if (!baseline?.length) return;
  const source = originals.get(baseline);
  for (const {part,digest,targets} of baseline) {
    const bytes = compiled && entries.get(part);
    const current = compiled
      ? bytes && {path:part,tree:parseOoxmlXml(decodeOoxmlXmlSource(bytes),part),modified:true}
      : ast.xmlParts.find(item=>item.path===part);
    if (!source || !current || fingerprint(current,model)?.digest!==digest) lost(part);
    for (const path of targets) {
      if (!compiled && ast.xmlParts.some(item=>item.path===path && item.modified)) lost(path);
      if (source===entries) continue;
      const before = source.get(path), after = entries.get(path);
      if (before!==after && (!before || !after || !Buffer.from(before).equals(after))) lost(path);
    }
  }
}
