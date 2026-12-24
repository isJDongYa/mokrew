/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { optionalField } from '@mokrew/contracts/field-values';
import { type OoxmlXmlElement, type OoxmlXmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE as ns, SUPPORTED_DOCX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { editableSymbolChoice } from '../wordExtendedSymbol.js';
import type { DocxXmlPart } from './xmlPart.js';

type LinkSet = {sourcePart:string; relationshipPart?:string; relationships:readonly {id:string; type:string}[]};
type Registration = {path:string; contentType?:string; retainedDigest?:string};
type Tag = {namespaceUri:string; localName:string};
type Markers = Map<string, {starts:number; ends:number; missing:number; refs:number}>;
type NativeIndex = {
  references: {id:string; owner:string; expected?:string; absent?:boolean}[];
  markers: Markers;
  commentRanges: Markers;
  preservedText: {owner:Tag; node:OoxmlXmlElement | OoxmlXmlAttribute}[];
};
export type MissingDocxTarget = Readonly<{ part: string; id: string; target: string }>;
export type ReferenceProblem = Readonly<{part:string; kind:string; id:string; owner:string; count:number; retainedDigest?:string}>;
const byPart = new WeakMap<DocxXmlPart,NativeIndex>();
const knownNamespaces: ReadonlySet<string> = SUPPORTED_DOCX_NAMESPACES;

// Use expanded names so that a vendor element named 'chart' or 'blip'
// cannot accidentally inherit the constraints of an Office element.
const wordLinks = new Map([
  ['headerReference','header'], ['footerReference','footer'], ['hyperlink','hyperlink'],
  ['altChunk','aFChunk'], ['sourceFileName','frame'], ['subDoc','subDocument'],
  ['printerSettings','printerSettings'], ['control','control'],
  ['attachedTemplate','attachedTemplate'], ['embedRegular','font'], ['embedBold','font'],
  ['embedItalic','font'], ['embedBoldItalic','font'],
]);
const diagramLinks = new Map([['dm','diagramData'], ['lo','diagramLayout'], ['qs','diagramQuickStyle'], ['cs','diagramColors']]);
const diagram=(uri:string)=>uri===ns.diagram||uri==='http://purl.oclc.org/ooxml/drawingml/diagram';
const drawing=(uri:string)=>uri===ns.drawingml||uri===ns.strictDrawingml;
const edges=new Map([['top',['id','topLeft','topRight']],['bottom',['id','bottomLeft','bottomRight']],
  ['left',['id']],['right',['id']]]);
const sounds=new Map([['audioFile','audio'],['videoFile','video'],['quickTimeFile','video'],['wavAudioFile','audio'],['snd','audio']]);
function relationshipKind(tag:Tag, attribute:string, word:boolean,parent?:Tag) {
  const {namespaceUri:uri,localName:local} = tag;
  if(word&&parent?.namespaceUri===uri&&parent.localName==='pgBorders'&&edges.get(local)?.includes(attribute))return 'image';
  if (word && attribute === 'id') return wordLinks.get(local);
  if (uri === ns.drawingml || uri === ns.strictDrawingml) {
    if (local === 'blip' && (attribute==='link'||attribute==='embed')) return 'image';
    if(attribute==='link'||attribute==='embed')return sounds.get(local);
    if (local === 'hlinkClick' || local === 'hlinkHover') return 'hyperlink';
  }
  if (uri === ns.drawingSvg && local === 'svgBlip') return 'image';
  if(uri===ns.vml) {
    if(local==='imagedata'&&attribute==='href')return 'hyperlink';
    if(local==='imagedata'&&(attribute==='id'||attribute==='pict')||local==='fill'&&attribute==='id')return 'image';
  }
  if ((uri === ns.chart || uri === ns.strictChart) && local === 'chart') return 'chart';
  if(diagram(uri)) {
    if(local==='relIds')return diagramLinks.get(attribute);
    if(local==='shape'&&attribute==='blip')return 'image';
  }
  return undefined;
}

const wordTag=(name:Tag)=>name.namespaceUri===ns.wordprocessingml || name.namespaceUri===ns.strictWordprocessingml;
const graphical=(name:Tag)=>wordTag(name) && (name.localName==='drawing'||name.localName==='pict'||name.localName==='object');

function inlineAlternative(node:OoxmlXmlElement) {
  if (editableSymbolChoice(node)) return false;
  return node.children.some(branch=>branch.kind==='element' && branch.children.some(child=>
    child.kind==='element' && !graphical(child.name)));
}

export function preservedDocxText(part:DocxXmlPart) {
  return nativeIndex(part).preservedText;
}

function nativeIndex(part:DocxXmlPart) {
  const cached = byPart.get(part);
  if (cached) return cached;
  const index:NativeIndex = {references:[], markers:new Map<string, { starts: number; ends: number; missing: number; refs: number }>(), commentRanges:new Map<string, { starts: number; ends: number; missing: number; refs: number }>(), preservedText:[]};
  function visit(node:OoxmlXmlElement,parent?:Tag, inText=false) {
    let text=false;
    const tag = node.name;
    const local = tag.localName;
    const word = wordTag(tag);
    // Text rewrites can replace whole runs or split their properties. Keep
    // unmodelled children and attributes, including inactive text branches,
    // separate from independently editable drawing and object vocabularies.
    text=word && (local==='r' || local==='rPr' || local==='hyperlink' ||
      inText && !graphical(tag) && local!=='fldChar');
    if (parent && inText && (!knownNamespaces.has(tag.namespaceUri) ||
        tag.namespaceUri===ns.markupCompatibility && local==='AlternateContent' && inlineAlternative(node)))
      index.preservedText.push({owner:parent,node});
    const comment = local === 'commentRangeStart' || local === 'commentRangeEnd' || local === 'commentReference';
    if (word && (comment || local === 'bookmarkStart' || local === 'bookmarkEnd')) {
      const markers = comment ? index.commentRanges : index.markers;
      const id = node.attributes.find(a => a.name.localName === 'id' && a.name.namespaceUri === tag.namespaceUri)?.value ?? '';
      const counts = markers.get(id) ?? {starts:0, ends:0, missing:0, refs:0};
      if (!id) ++counts.missing;
      if (local === 'commentReference') ++counts.refs;
      else if (local.endsWith('Start')) ++counts.starts;
      else ++counts.ends;
      markers.set(id,counts);
    }
    const required=diagram(tag.namespaceUri)&&local==='relIds'?[...diagramLinks.keys()]
      :drawing(tag.namespaceUri)&&sounds.has(local)?[local==='snd'||local==='wavAudioFile'?'embed':'link']
      :word&&['headerReference','footerReference','attachedTemplate','subDoc','printerSettings'].includes(local)?['id']:[];
    for(const attribute of required){
      if(!node.attributes.some(a=>a.name.localName===attribute&&(a.name.namespaceUri===ns.relationshipAttributes||a.name.namespaceUri===ns.strictRelationshipAttributes)))
        index.references.push({id:'',owner:local+'/@'+attribute,...optionalField('expected', relationshipKind(tag,attribute,word,parent)),absent:true});
    }
    for (const attribute of node.attributes) {
      const {name,value}=attribute;
      // A nonconforming producer can omit the attribute namespace entirely.
      if (text && !knownNamespaces.has(name.namespaceUri))
        index.preservedText.push({owner:tag,node:attribute});
      if (name.namespaceUri !== ns.relationshipAttributes && name.namespaceUri !== ns.strictRelationshipAttributes) continue;
      const expected = relationshipKind(tag, name.localName, word,parent);
      if (!expected && !['id','embed','link'].includes(name.localName)) continue;
      index.references.push({id:value,owner:local + '/@' + name.localName,...optionalField('expected', expected)});
    }
    for (const child of node.children) if(child.kind==='element') visit(child,tag,text);
  }
  for (const node of part.tree.children) if(node.kind==='element') visit(node);
  if (Object.isFrozen(part)) byPart.set(part,index);
  return index;
}

// The same rId in a header and in the main story denotes two independent relationships.
// An authored defect may survive a round trip but must not multiply or move to a new owner.
export function docxReferenceProblems(parts: Iterable<DocxXmlPart, void, void>, sets:readonly LinkSet[], registry:readonly Registration[] = []) {
  const relationships = new Map(sets.map(set => [set.sourcePart,new Map(set.relationships.map(r => [r.id,r.type]))]));
  const problems = new Map<string,ReferenceProblem>();
  for (const part of parts) {
    const add = (kind:string,id:string,owner:string,count=1) => {
      const key = JSON.stringify([part.path,kind,id,owner]);
      problems.set(key,Object.freeze({part:part.path,kind,id,owner,count:count+(problems.get(key)?.count ?? 0)}));
    };
    const links = relationships.get(part.path);
    const {references,markers,commentRanges} = nativeIndex(part);
    for (const {id,owner,expected,absent} of references) {
      if(absent){add('missing-relationship-id','',owner);continue}
      const type = links?.get(id);
      if (!type) add('missing-relationship',id,owner);
      else if (expected && type !== ns.relationshipAttributes + '/' + expected
        && type !== ns.strictRelationshipAttributes + '/' + expected) add('invalid-' + expected + '-relationship',id,owner);
    }
    // Point comments have no range markers. Keep their IDs separate from
    // bookmarks and compare each start/end imbalance with the imported part.
    for (const [id, {starts,ends,missing,refs}] of commentRanges) {
      if (missing) add('missing-comment-id',id,'commentRange',missing);
      if (!refs) add('missing-comment-reference',id,'commentReference');
      if (refs > 1) add('duplicate-comment-reference',id,'commentReference',refs-1);
      if (Math.min(starts,ends)>1) add('duplicate-comment-range',id,'commentRange',Math.min(starts,ends)-1);
      if (starts !== ends) add('unpaired-comment',id,starts > ends ? 'commentRangeStart' : 'commentRangeEnd',Math.abs(starts-ends));
    }
    for (const [id, {starts,ends,missing}] of markers) {
      if (missing) add('missing-bookmark-id',id,'bookmark',missing);
      if (starts !== ends) add('unpaired-bookmark',id,starts > ends ? 'bookmarkStart' : 'bookmarkEnd', Math.abs(starts-ends));
      if (Math.min(starts,ends)>1) add('duplicate-bookmark',id,'bookmark',Math.min(starts,ends)-1);
    }
  }
  for (const {path,contentType,retainedDigest} of registry) {
    if (contentType || path === '[Content_Types].xml') continue;
    problems.set(path,Object.freeze({part:path,kind:'missing-content-type',id:path,owner:'[Content_Types].xml',count:1,...optionalField('retainedDigest', retainedDigest)}));
  }
  return Object.freeze([...problems.values()]);
}

export function assertDocxReferences(parts:Iterable<DocxXmlPart, void, void>, sets:readonly LinkSet[], original:readonly ReferenceProblem[] = [],
  registry:readonly Registration[] = []) {
  const key = ({part,kind,id,owner,retainedDigest}:ReferenceProblem) => JSON.stringify([part,kind,id,owner,retainedDigest]);
  const known = new Map(original.map(problem => [key(problem),problem.count]));
  const issue = docxReferenceProblems(parts,sets,registry).find(problem => problem.count > (known.get(key(problem)) ?? 0));
  if (issue) throw new Error(`DOCX ${issue.kind} in ${issue.part} at ${issue.owner}#${issue.id}`);
}

// Each address is local to its source. Do not resolve a header's identifier
// against the main part, even if both tables happen to use the same string.
export function docxRelationshipFields(part:DocxXmlPart,sets:readonly LinkSet[],offset:number,limit:number) {
  const {references}=nativeIndex(part);
  if(!references.length)return;
  const source=sets.find(item=>item.sourcePart===part.path);
  const links=new Map(source?.relationships.map(link=>[link.id,link.type]));
  const end=Math.min(offset+limit,references.length);
  const items=references.slice(offset,end).map(({id,owner,expected,absent})=>{
    const type=absent?undefined:links.get(id);
    const state=absent?'absent':!type?'unresolved':!expected?'bound':
      [ns.relationshipAttributes,ns.strictRelationshipAttributes].some(base=>type===base+'/'+expected)?'bound':'wrong-type';
    return {owner,id:absent?undefined:id,expected,type,state};
  });
  return {sourcePart:part.path,relationshipPart:source?.relationshipPart,offset,total:references.length,
    nextOffset:end<references.length?end:undefined,items};
}
