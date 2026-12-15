import {parseXlsxFormula} from '@mokrew/document/xlsx/formula-language';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {ooxmlContentTypeForPart} from '@mokrew/document/opc/ooxml/packageModel';
import {childOoxmlElements, getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import type {XmlElement} from './xmlMappedFields.js';

// Observed WPS 12.1.29182 package grammar. The name, not picture order,
// numeric shape id, cached text or a guessed path, identifies a picture.
export const wpsImageLink='http://www.wps.cn/officeDocument/2020/cellImage';
export const wpsImagesNamespace='http://www.wps.cn/officeDocument/2017/etCustomData';
export const wpsImagesMime='application/vnd.wps-officedocument.cellimage+xml';
type Link={id:string;type:string;targetMode:string;resolvedTarget?:string};
type Graph={contentTypes:unknown;relationshipSets:readonly {sourcePart:string;relationships:readonly Link[]}[]};
type Tree={children:unknown[]};
type Profile={drawingml:string;relationshipAttributes:string;documentRelationships:string};
export type EmbeddedPicture={partPath:string;relationshipId:string;contentType:string;alt?:string};
type Problem='catalog'|'ambiguous-id'|'missing-id'|'media'|'mode'|'expression';
type Picture=EmbeddedPicture & {imageId:string;catalogPart:string};
type Catalog={partPath?:string;byName:ReadonlyMap<string,Picture|Problem>};
export type WpsPictureBinding={imageId?:string;mode?:number;derived?:boolean;picture?:Picture;issue?:Problem};

const nodes=(parent:Tree|undefined,uri:string,name:string):XmlElement[]=>
  parent ? childOoxmlElements(parent,uri,name) : [];
function one(parent:Tree|undefined,uri:string,name:string){
  const children=nodes(parent,uri,name);
  return children.length===1 ? children[0] : undefined;
}
export function wpsPictureNodes(record:XmlElement,profile:Profile){
  const xdr=profile.drawingml===ns.strictDrawingml ? ns.strictSpreadsheetDrawing : ns.spreadsheetDrawing;
  const pic=one(record,xdr,'pic');
  const info=one(one(pic,xdr,'nvPicPr'),xdr,'cNvPr');
  const blip=one(one(pic,xdr,'blipFill'),profile.drawingml,'blip');
  return {info,blip,name:getOoxmlAttribute(info,'','name') as string|undefined};
}

export function readWpsImages(entries:Pick<ReadonlyMap<string,Uint8Array>,'has'>, graph:Graph,
    relationships:readonly Link[],profile:Profile,read:(part:string)=>Tree):Catalog|undefined{
  const owners=relationships.filter(r=>r.type===wpsImageLink);
  if(!owners.length)return;
  const byName=new Map<string,Picture|Problem>();
  const owner=owners[0]!;
  const path=owner.resolvedTarget;
  if(owners.length!==1||owner.targetMode!=='Internal'||!path||!entries.has(path)
    ||ooxmlContentTypeForPart(graph.contentTypes,path)!==wpsImagesMime)return {byName};
  const root=one(read(path),wpsImagesNamespace,'cellImages');
  if(!root)return {byName};
  const links=graph.relationshipSets.find(group=>group.sourcePart===path)?.relationships??[];
  const images=new Map(links.map(link=>[link.id,link]));
  for(const record of nodes(root,wpsImagesNamespace,'cellImage')){
    const {info,blip,name}=wpsPictureNodes(record,profile);
    if(!name)continue;
    if(byName.has(name)){byName.set(name,'ambiguous-id');continue;}
    const relationshipId=getOoxmlAttribute(blip,profile.relationshipAttributes,'embed');
    const rel=images.get(relationshipId);
    const partPath=rel?.resolvedTarget;
    const contentType=partPath&&ooxmlContentTypeForPart(graph.contentTypes,partPath);
    if(!partPath||!entries.has(partPath)||rel?.type!==profile.documentRelationships+'/image'
      ||rel.targetMode!=='Internal'||!contentType||!/^image\/(?:png|jpeg|gif|bmp|webp)$/iu.test(contentType)){
      byName.set(name,'media');
      continue;
    }
    const alt=getOoxmlAttribute(info,'','descr')??'';
    byName.set(name,Object.freeze({imageId:name,catalogPart:path,partPath,contentType,relationshipId,alt}));
  }
  return Object.freeze({partPath:path,byName});
}

export function wpsPictureBinding(catalog:Catalog|undefined,formula?:{kind:string;text?:string}):WpsPictureBinding|undefined{
  if(formula?.kind!=='normal'||!formula.text||!/\bDISPIMG\s*\(/iu.test(formula.text))return;
  let call;
  try{call=parseXlsxFormula(formula.text);}catch{return;}
  if(call.kind!=='call'||call.name!=='DISPIMG'||call.namespace&&!/^_xlfn\.$/iu.test(call.namespace))return;
  const [key,mode]=call.arguments;
  if(key?.kind!=='text'||!key.value)return {issue:'expression'};
  const imageId=key.value;
  if(call.arguments.length!==2||mode?.kind!=='number'||(mode.value!==1 && mode.value!==0))return {imageId,issue:'mode'};
  const target=catalog?.partPath ? catalog.byName.get(imageId)??'missing-id' : 'catalog';
  return Object.freeze({imageId,mode:mode.value,...(typeof target==='string'?{issue:target}:{picture:target})});
}


// WPS treats a bound image as text in formula expressions and only draws
// a thumbnail for a resolved formula result. Plain string cells stay text.
export function wpsImageValue(binding:WpsPictureBinding) {
  return `=DISPIMG("${binding.imageId!.replaceAll('"','""')}",${binding.mode})`;
}

export function wpsCalculatedImage(catalog:Catalog|undefined, result?:{kind:string;value?:unknown}):WpsPictureBinding|undefined {
  if(!catalog?.partPath || result?.kind!=='text' || typeof result.value!=='string' || !result.value.startsWith('=DISPIMG('))return;
  const binding=wpsPictureBinding(catalog,{kind:'normal',text:result.value.slice(1)});
  if(binding?.picture && result.value===wpsImageValue(binding))return Object.freeze({...binding,derived:true});
}

export function wpsImagePreview(binding:WpsPictureBinding) {
  const p=binding.picture!;
  return {resourceId:p.partPath,partPath:p.partPath,relationshipId:p.relationshipId,alt:p.alt??'',wpsMode:binding.mode};
}
