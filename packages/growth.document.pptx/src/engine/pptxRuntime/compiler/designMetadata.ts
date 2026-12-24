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
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { getOoxmlAttribute, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { drawingDesign, drawingDesignSites } from '../ast/designMetadata.js';
import type { DesignMetadata } from '../ast/designMetadata.js';
import { requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writeDesignMetadata(entries:Map<string,Uint8Array>,slideId:string,shapeId:string,model:DesignMetadata) {
  const context=slideEditContext(entries,slideId);
  const shape=requiredShape(context.slideRoot,shapeId);
  const before=drawingDesign(shape);
  if(!before||before.ambiguous) throw new Error('PPTX design metadata target has changed');
  const {element,properties,items}=drawingDesignSites(shape);
  if(element&&model.designElement!==before.designElement)
    setOoxmlAttribute(element,ooxmlName('','val',''),model.designElement?'true':'false');
  if(properties&&model.editable!==before.editable)
    setOoxmlAttribute(properties,ooxmlName('','edtDesignElem',''),model.editable?'true':'false');
  model.tags?.forEach((tag,index)=>{
    if(before.tags?.[index]?.value===tag.value) return;
    const node=items[index];
    if(!node||getOoxmlAttribute(node,'','name')!==tag.name) throw new Error('PPTX design tag target has changed');
    setOoxmlAttribute(node,ooxmlName('','val',''),tag.value);
  });
  writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
}
