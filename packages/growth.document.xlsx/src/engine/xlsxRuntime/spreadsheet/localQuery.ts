import {childOoxmlElements,firstOoxmlElement,getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';

export const localQueryNamespace='urn:mokrew:xlsx:local-query:1';
export type LocalSourceKind='workbook'|'range'|'folder'|'text';
const kinds=new Set(['workbook','range','folder','text']);

function safeName(value:unknown):value is string {
  return typeof value==='string' && !!value.trim() && value.length<=255
    && !/[/\\\u0000-\u001f\ufffe\uffff]/u.test(value);
}

// Store only a local selection recipe. Resolving a source and acquiring access
// to its data are separate, explicit operations performed by the caller.
function safeOptions(value:unknown,depth=0):boolean {
  if(depth>12)return false;
  if(Array.isArray(value))return value.every(v=>safeOptions(v,depth+1));
  if(value && typeof value==='object')return Object.entries(value).every(([k,v])=>
    !/^(?:__proto__|prototype|constructor|path|sourcePath|sourceFile|url|token|credentials|password|connectionString)$/iu.test(k)
    && safeOptions(v,depth+1));
  if(typeof value==='string')return !/[\u0000\ufffe\uffff]|(?:^|\s)(?:file:|[a-z]+:\/\/|[a-z]:[\\/]|[/\\]{2}|\.\.[/\\]|\/[^/])/iu.test(value);
  return typeof value!=='number'||Number.isFinite(value);
}

export function localSourceKind(spec:unknown):LocalSourceKind|undefined {
  if(typeof spec!=='string'||spec.length>65536||new TextEncoder().encode(spec).length>65536)return;
  try{
    const source=JSON.parse(spec);
    if(source?.version===1 && kinds.has(source.kind) && safeName(source.name) && safeOptions(source))return source.kind;
  }catch{
    // Unknown extension contents remain in the package, never as a runnable source.
  }
}

export function validateLocalQuery(input:{name:string;spec:string;onlyConnection?:boolean}) {
  if(!input||!safeName(input.name)||!localSourceKind(input.spec)||
      input.onlyConnection!==undefined&&typeof input.onlyConnection!=='boolean')
    throw new TypeError('本地查询名称或来源参数无效，不能保存文件路径或连接凭据。');
}

export function readLocalQuery(node:{name:{namespaceUri:string}}) {
  const ns=node.name.namespaceUri;
  const list=firstOoxmlElement(node,ns,'extLst');
  if(!list)return {};
  const owned=childOoxmlElements(list,ns,'ext').filter((e:unknown)=>getOoxmlAttribute(e,'','uri')===localQueryNamespace);
  if(owned.length!==1)return {};
  const recipe=firstOoxmlElement(owned[0],localQueryNamespace,'source');
  const spec=recipe && getOoxmlAttribute(recipe,'','spec');
  return localSourceKind(spec)?{localSpec:spec as string}:{};
}
