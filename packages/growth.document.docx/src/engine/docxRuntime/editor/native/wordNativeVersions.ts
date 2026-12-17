import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { nextDocumentIdentifierBytes } from './wordIdentifiers.js';

type Name = {namespaceUri:string;localName:string};
type Attribute = {name:Name;value:string};
type Node = {kind:string;value?:string;name?:Name;children?:Node[];attributes?:Attribute[]};
const drawing = new Set<string>([ns.wordprocessingDrawing,ns.strictWordprocessingDrawing]);
const word = new Set<string>([ns.wordprocessingml,ns.strictWordprocessingml]);
const placement = (node:Node)=>!!node.name && drawing.has(node.name.namespaceUri) &&
  (node.name.localName==='anchor'||node.name.localName==='inline');

export function drawingIdentity(node:Node, name:Name) {
  if(name.namespaceUri===ns.word2010Drawing)
    return (name.localName==='anchorId'||name.localName==='editId') && placement(node);
  return name.namespaceUri===ns.word2010 && name.localName==='anchorId' && !!node.name &&
    word.has(node.name.namespaceUri) && (node.name.localName==='pict'||node.name.localName==='object');
}

// Reserve from the same transaction-wide pool as paragraph IDs. Unknown
// extension attributes with the same local name belong to their own schema.
export function reidentifyWordDrawing(node:Node) {
  for(const attr of node.attributes??[]) if(drawingIdentity(node,attr.name))
    attr.value=nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
}

export function forgetPlacementEdit(node:Node) {
  if(placement(node)&&node.attributes) node.attributes=node.attributes.filter(a=>
    a.name.namespaceUri!==ns.word2010Drawing||a.name.localName!=='editId');
}

const native=(node:Node,key:string)=>node.attributes?.find(a=>a.name.namespaceUri===ns.word2010&&a.name.localName===key);
export const hasTextVersion=(node:Node)=>!!native(node,'textId') && !!native(node,'paraId');

function paragraphText(node:Node) {
  let text='';
  function extract(node:Node) {
    if(node.name&&word.has(node.name.namespaceUri)){
      switch(node.name.localName){
        case 'pPr':case 'rPr':case 'del':case 'moveFrom':case 'txbxContent':case 'drawing':case 'pict':case 'object': return;
        case 'tab':text+='\t';return;
        case 'br':case 'cr':text+='\n';return;
        case 'softHyphen':text+='\u00ad';return;
        case 'noBreakHyphen':text+='\u2011';return;
        case 'sym':text+='\u0000'+node.attributes?.find(a=>a.name.localName==='char')?.value;return;
        case 't':
          for(const item of node.children??[])if(item.value)text+=item.value;
          return;
      }
    }
    for(const child of node.children??[])if(child.kind==='element')extract(child);
  }
  extract(node);
  return text;
}

export function updateWordTextVersion(source:Node,draft:Node) {
  const stamp=native(draft,'textId');
  if(stamp && native(draft,'paraId') && stamp.value===native(source,'textId')?.value &&
      paragraphText(source)!==paragraphText(draft))
    stamp.value=nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
}

function stamped(node:Node, visit:(key:string,item:Node)=>void) {
  if(placement(node)){
    const stamp=node.attributes?.find(a=>a.name.namespaceUri===ns.word2010Drawing&&a.name.localName==='editId');
    if(stamp){
      const properties=node.children?.find(n=>n.name?.namespaceUri===node.name!.namespaceUri&&n.name?.localName==='docPr');
      const id=properties?.attributes?.find(a=>!a.name.namespaceUri&&a.name.localName==='id')?.value;
      if(id)visit('d/'+id+'/'+stamp.value.toUpperCase(),node);
    }
  }else if(node.name?.localName==='p' && word.has(node.name.namespaceUri) && hasTextVersion(node)){
    visit('p/'+native(node,'paraId')!.value.toUpperCase()+'/'+native(node,'textId')!.value.toUpperCase(),node);
  }
  for(const child of node.children??[]) if(child.kind==='element')stamped(child,visit);
}

// Text inside a nested story has its own editing history. Updating that
// story alone leaves the drawing's edit stamp intact.
const shape=(item:Node)=>JSON.stringify(item,(_key,value)=>
  value?.name?.localName==='txbxContent'&&word.has(value.name.namespaceUri)?'txbxContent':value);
const originalStamps=new WeakMap<Node,Map<string,Node>>();
export function reconcileWordNativeVersions(source:Node,draft:Node) {
  let originals=originalStamps.get(source);
  if(!originals){
    const map=new Map<string,Node>();
    stamped(source,(key,node)=>map.set(key,node));
    originals=map;
    originalStamps.set(source,map);
  }
  if(originals.size)stamped(draft,(key,node)=>{
    const original=originals.get(key);
    if(!original||original===node)return;
    if(key.startsWith('p/'))updateWordTextVersion(original,node);
    else if(shape(original)!==shape(node))forgetPlacementEdit(node);
  });
}
