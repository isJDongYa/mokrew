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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { isolatedChart } from '../presentation/editorChart.js';
import { elementChildren, removeNode } from '../presentation/editorXmlSupport.js';
import { scanChartExtensions } from '../presentation/chartExtensions.js';

type Edit = { fieldId:string; action:string; formatCode?:string; slideId:string; shapeId:string };
export function writeChartExtension(entries:Map<string,Uint8Array>, edit:Edit) {
  const {part,document,chartSpace}=isolatedChart(entries,edit);
  const matches=scanChartExtensions(chartSpace as Parameters<typeof scanChartExtensions>[0]).filter(match=>match.field.id===edit.fieldId);
  if(matches.length!==1) throw new Error('Chart extension target has changed');
  const {node,parent,field,ancestors}=itemAt(matches, 0);
  if(field.name==='@formatcode2') {
    setOoxmlAttribute(node,ooxmlName('','formatcode2','http://schemas.microsoft.com/office/drawing/2015/06/chart'),edit.formatCode);
  } else if(edit.action==='setFormat') {
      if (edit.formatCode === undefined) throw new Error('Missing PPTX chart format code');
    if(field.name==='numFmt') setOoxmlAttribute(node,ooxmlName('','formatCode',''),edit.formatCode);
    else node.children.splice(0,node.children.length,{kind:'text',value:edit.formatCode});
  } else {
    removeNode(parent as OoxmlXmlElement,node as Parameters<typeof removeNode>[1]);
    let item=parent;
    for(const ancestor of ancestors) {
      if (!['ext','extLst'].includes(item.name.localName) || elementChildren(item as OoxmlXmlElement,undefined).length) break;
      removeNode(ancestor as OoxmlXmlElement,item as Parameters<typeof removeNode>[1]);
      item=ancestor;
    }
  }
  writeArchiveText(entries,part,serializeOoxmlXml(document));
}
