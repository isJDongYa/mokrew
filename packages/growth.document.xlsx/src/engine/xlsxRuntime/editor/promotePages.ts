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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { documentElement,type ElementNode } from '../spreadsheet/xmlNodes.js';
import { ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeXlsxTypedCellContent } from '../spreadsheet/cellContent.js';
import type { XlsxRowPages } from '../ast/rowPages.js';
import { createXlsxXmlPartDraft } from '../ast/xmlPart.js';

// The flat-page grammar excludes styles, extensions, objects and other
// worksheet children. Lift its current logical rows to source AST nodes.
// No byte generation or reopening is involved, even after insert/sort.
export function promotePagePart(path:string,pages:XlsxRowPages,signal?:AbortSignal) {
  const tree=pages.source.header();
  const root=documentElement(tree as Parameters<typeof documentElement>[0]);
  const ns=root.name.namespaceUri;
  const el=(name:string, attrs:Record<string,string>={}):ElementNode=>({
    kind:'element',name:ooxmlName('',name,ns),children:[],
    attributes:Object.entries(attrs).map(([key,value])=>({name:ooxmlName('',key,''),value})),
  });
  const data=el('sheetData');
  root.children=[data];
  for(let i=0;i<pages.rowCount;i++){
    if((i&127)===0)signal?.throwIfAborted();
    const index=pages.number(i);
    const row=el('row',{r:String(index),...(pages.hidden(index)?{hidden:'1'}:{})});
    for(const cell of pages.read(index)){
      const node=el('c',{r:cell.reference});
      writeXlsxTypedCellContent(node as OoxmlXmlElement,ns,(cell.content??{kind:'blank'}),cell.formula,'1900',cell.reference);
      row.children.push(node);
    }
    data.children.push(row);
  }
  if(pages.filter){
    const filter=el('autoFilter',{ref:pages.filter.reference});
    const column=el('filterColumn',{colId:String(pages.filter.columnId)});
    const values=el('filters');
    for(const val of pages.filter.values)values.children.push(el('filter',{val}));
    column.children.push(values);
    filter.children.push(column);
    root.children.push(filter);
  }
  return createXlsxXmlPartDraft({path,tree,modified:true}).commit();
}
