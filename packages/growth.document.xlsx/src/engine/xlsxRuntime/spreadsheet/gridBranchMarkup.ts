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
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import type {XmlElement} from './xmlMappedFields.js';

// Only traverse the cell grid. Do not interpret arbitrary data in extLst,
// rich text or drawing payloads as worksheet controls.
export function hasGridBranches(parent:XmlElement,namespace:string):boolean {
  for(const node of parent.children) {
    if(node.kind!=='element')continue;
    const {namespaceUri,localName}=node.name;
    if(namespaceUri===namespace){
      if((localName==='row'||localName==='c')&&hasGridBranches(node,namespace))return true;
    }else if(namespaceUri===ns.markupCompatibility&&localName==='AlternateContent'){
      return true;
    }else if(wrapsGridNode(node,namespace)){
      // An inherited mc:ProcessContent can promote a row, cell or value.
      return true;
    }
  }
  return false;
}

function wrapsGridNode(wrapper:XmlElement,namespace:string):boolean {
  for(const node of wrapper.children){
    if(node.kind!=='element')continue;
    if(node.name.namespaceUri!==namespace){
      if(wrapsGridNode(node,namespace))return true;
    }else if(['row','c','f','is','v'].includes(node.name.localName))return true;
  }
  return false;
}

export function requireDirectGridContents(element:XmlElement,namespace:string) {
  if(hasGridBranches(element,namespace))
    throw Object.assign(new Error('操作涉及嵌套的工作表兼容分支，无法保证其他分支中的数据不变。'),
      {code:'XLSX_NESTED_GRID_BRANCH'});
}
