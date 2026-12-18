import {findOoxmlElements, getOoxmlAttribute, setOoxmlAttribute, OOXML_NAMESPACE} from '@mokrew/document/opc/ooxml/index';
import type {DocxXmlPart} from './ast/xmlPart.js';
import {wordControlBinding} from './wordControlBinding.js';

export const bindingChecksumNamespace='http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash';
type Name={namespaceUri:string;localName:string};
type Xml={name:Name;attributes:{name:Name;value:string}[]};
type Store={storeItemId?:string;customXmlPartPath?:string;storeItemChecksum?:string;checksumStatus?:string;checksumEncoding?:string};
type Control={sourcePartPath?:string;dataBinding?:unknown};
type Bytes=(path:string)=>Uint8Array|undefined;

// MS-OSHARED §2.4.3 uses a non-reflected 0xAF polynomial, independent of
// the ZIP CRC. Derive the caller's initial value and byte order only when
// the original uncompressed part verifies against the stored attribute.
function checksum(bytes:Uint8Array,start:number) {
  let crc=start;
  for(const b of bytes){
    crc^=b<<24;
    for(let k=0;k<8;k++)crc=(crc<<1)^(crc<0?0xaf:0);
  }
  return crc>>>0;
}
function encodings(bytes:Uint8Array) {
  const values=new Map<string,string>();
  const data=Buffer.alloc(4);
  for(const start of [0,0xffffffff]){
    const sum=checksum(bytes,start);
    data.writeUInt32LE(sum);values.set('le:'+start,data.toString('base64'));
    data.writeUInt32BE(sum);values.set('be:'+start,data.toString('base64'));
  }
  return values;
}

export function checkStoreChecksums(controls:Control[],read:Bytes) {
  const cached=new Map<string,ReturnType<typeof encodings>>();
  for(const {dataBinding} of controls){
    const bound=dataBinding as Store|undefined;
    if(bound?.storeItemChecksum===undefined)continue;
    const path=bound.customXmlPartPath;
    bound.checksumStatus='unavailable';
    if(!path)continue;
    let values=cached.get(path);
    if(!values){
      const bytes=read(path);
      if(!bytes)continue;
      values=encodings(bytes);cached.set(path,values);
    }
    const valid=[...values].filter(([,value])=>value===bound.storeItemChecksum?.trim());
    bound.checksumStatus=valid.length?'match':'mismatch';
    if(valid.length===1)bound.checksumEncoding=valid[0]![0];
  }
}

type Updated={readPart:(path:string)=>DocxXmlPart['tree'];write:(path:string,tree:DocxXmlPart['tree'])=>void};
export function refreshStoreChecksums(controls:readonly Control[]|undefined,changed:Bytes,edits:Updated){
  const compiled=new Map<string,ReturnType<typeof encodings>>();
  const byPart=new Map<string,Map<string,string|undefined>>();
  for(const {dataBinding,sourcePartPath} of controls??[]){
    const bound=dataBinding as Store|undefined;
    if(!sourcePartPath||bound?.storeItemChecksum===undefined || !bound.customXmlPartPath || !bound.storeItemId)continue;
    const path=bound.customXmlPartPath;
    let values=compiled.get(path);
    if(!values){
      const bytes=changed(path);
      if(!bytes)continue;
      values=encodings(bytes);compiled.set(path,values);
    }
    const next=values.get(bound.checksumEncoding??'');
    if(next===bound.storeItemChecksum)continue;
    const updates=byPart.get(sourcePartPath)??new Map<string,string|undefined>();
    updates.set(bound.storeItemId.toUpperCase()+':'+bound.storeItemChecksum,next);
    byPart.set(sourcePartPath,updates);
  }
  for(const [path,updates] of byPart) {
    const tree=edits.readPart(path);
    let dirty=false;
    for(const ns of [OOXML_NAMESPACE.wordprocessingml,OOXML_NAMESPACE.strictWordprocessingml]){
      for(const pr of findOoxmlElements(tree,ns,'sdtPr') as Xml[]){
        const node=wordControlBinding(pr);
        if(!node)continue;
        const store=getOoxmlAttribute(node,ns,'storeItemID');
        const mark=node.attributes.find((a:{name:Name})=>a.name.namespaceUri===bindingChecksumNamespace && a.name.localName==='storeItemChecksum');
        if(!store || !mark)continue;
        const key=store.toUpperCase()+':'+mark.value;
        if(!updates.has(key))continue;
        // A stale or ambiguous checksum has no known encoding. Remove
        // only that optional attribute if the underlying bytes changed.
        setOoxmlAttribute(node,mark.name,updates.get(key));
        dirty=true;
      }
    }
    if(dirty)edits.write(path,tree);
  }
}
