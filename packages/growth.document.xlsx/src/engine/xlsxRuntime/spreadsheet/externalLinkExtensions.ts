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
import {OOXML_NAMESPACE as ns,SUPPORTED_XLSX_NAMESPACES} from '@mokrew/document/opc/ooxml/namespaces';
import {processMarkupCompatibility} from '@mokrew/document/opc/ooxml/mce';
import {inspectXlsxPartTree} from '../opc/partTrees.js';
import {decodeSpreadsheetText} from './spreadsheetText.js';
import {attr,children,flag,structure,text,type Archive,type Element,type Profile} from './linkedExtension.js';
import {alternateNs,child,one,string,uint,x14,type SourceFeature} from './sourceExtensionHost.js';

// An external editor can preserve the sheet name without a usable location. This is
// metadata only. It must never be resolved relative to the open document.
export const missingWorkbookPath='http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing';

type Path={id:string;type:string;target:string;targetMode:string};
type Choice={selected:number|'fallback'|null;choices:{requires:{namespace:string | undefined}[]}[]};
const supported=new Set([...SUPPORTED_XLSX_NAMESPACES,alternateNs]);

// §2.4.25 and §2.6.46. Cached values are serialized spreadsheet values,
// never a request to activate an OLE server or subscribe to notifications.
function oleItem(item:Element){
  structure(item,['name','icon','advise','preferPic'],['values']);
  const block=child(item,'values');
  const rows=block?uint(block,'rows','',1):0,columns=block?uint(block,'cols','',1):0;
  const values=block?children(block,ns.spreadsheetml,'value').map((node,index)=>{
    const dataType=attr(node,'t')??'n',val=child(node,'val');
    if(!val||children(val).length||children(node).length!==1||!['nil','b','n','e','str'].includes(dataType))
      throw new Error('invalid OLE cached value');
    return {index,dataType,value:decodeSpreadsheetText(text(val))};
  }):[];
  if(block&&(!values.length||rows*columns!==values.length||children(block).length!==values.length))
    throw new Error('invalid OLE cache dimensions');
  return {kind:'ole-item',name:string(item,'name'),icon:flag(item,'icon'),advise:flag(item,'advise'),
    preferPic:flag(item,'preferPic'),rows,columns,values};
}
function alternate(e:Element,paths:readonly Path[],profile:Profile){
  if(children(e).length||text(e).trim())throw new Error('invalid alternate URL content');
  // §5.34 imports the 2006 relationship vocabulary even in a Strict package.
  const extId=attr(e,'id',ns.relationshipAttributes),familyId=attr(e,'id',profile.documentRelationships);
  const id=extId??familyId;
  if(!id||(extId&&familyId&&extId!==familyId))throw new Error('invalid alternate URL relationship id');
  const path=paths.find(p=>p.id===id);
  if(!path||path.type!==profile.documentRelationships+'/externalLinkPath'||path.targetMode!=='External'||!path.target)
    throw new Error('invalid alternate externalLinkPath');
  const absolute=/^[a-z][a-z0-9+.-]*:/iu.test(path.target);
  if(absolute!==(e.name.localName==='absoluteUrl'))throw new Error('alternate URL form does not match its relationship');
  return {kind:e.name.localName,relationshipId:id};
}

// Keep the alternate targets in the same relationship set as the primary
// path. An unrelated path is still an unbound external link.
export function readExternalLinkExtensions(entries:Archive,partPath:string,profile:Profile,paths:readonly Path[],kind:string){
  const items:SourceFeature[]=[],alternateIds=new Set<string>();
  if(kind!=='externalBook'&&kind!=='oleLink')return {items,alternateIds};
  const sml=profile.spreadsheetml,eligible=new Set<Element>(),selected=new Set<Element>();
  const source=inspectXlsxPartTree(entries,partPath);
  const tree=processMarkupCompatibility(source,supported,{
    opaqueSpreadsheetExtensions:true,
    onAlternate({selected:index,choices}:Choice,node:Element){
      if(typeof index!=='number'||!choices[index]?.requires.some(item=>item.namespace===x14))return;
      const branch=children(node,ns.markupCompatibility,'Choice')[index];
      if(!branch)return;
      const item=child(branch,'oleItem',x14);
      if(!item)return;
      const fallback=child(node,'Fallback',ns.markupCompatibility);
      if(!fallback||!child(fallback,'oleItem',sml))throw new Error('missing OLE AlternateContent fallback');
      eligible.add(item);
    },
    onElement(original:Element,copy:Element){if(eligible.has(original))selected.add(copy)},
  });
  const root=tree.children.find((n:{kind:string})=>n.kind==='element') as Element|undefined;
  if(!root)throw new Error('missing external link root');
  const owner=child(root,kind,sml);
  if(!owner)return {items,alternateIds};
  if(kind==='oleLink'){
    const list=child(owner,'oleItems');
    if(list)for(const item of children(list,x14,'oleItem')){
      if(!selected.has(item))throw new Error('extended oleItem requires an x14 AlternateContent choice');
      items.push(oleItem(item));
    }
  }
  const extras=children(owner,alternateNs,'alternateUrls');
  for(const list of children(root,sml,'extLst'))for(const ext of children(list,sml,'ext'))
    extras.push(...children(ext,alternateNs,'alternateUrls'));
  const urls=one(extras,'alternateUrls');
  if(urls){
    if(kind!=='externalBook')throw new Error('alternateUrls requires externalBook');
    structure(urls,['driveId','itemId'],['absoluteUrl','relativeUrl']);
    const references=children(urls).map(e=>alternate(e,paths,profile));
    for(const {relationshipId} of references)alternateIds.add(relationshipId);
    items.push({kind:'alternate-urls',hasDriveId:attr(urls,'driveId')!==undefined,hasItemId:attr(urls,'itemId')!==undefined,references});
  }
  return {items,alternateIds};
}
