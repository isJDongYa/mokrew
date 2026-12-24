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
import { type PdfValue } from './syntax/valueTypes.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { pdfBoxCoordinates, pdfPageAt } from './document/pdfPageTree.js';
import { parsePrintedPages, compilePrintedPages } from './document/printLayout.js';
import { pdfPageLabelNumberTree } from './document/pdfPageLabelNumberTree.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef } from './syntax/pdfObjectValues.js';
import { isPdfRef } from './syntax/pdfValues.js';

import type { PrintedPage } from '@mokrew/contracts/document-engine';

export function labelPrintedPdf(bytes: Uint8Array, plan: readonly PrintedPage[]): Uint8Array {
  const pdf = parsePrintedPages(bytes);
  const pages = pdf.pages;
  if (pages.length !== plan.length) throw new Error('The PDF does not match the print preview page count.');
  for (const [index, { label, width, height }] of plan.entries()) {
    const [left, bottom, right, top] = pdfBoxCoordinates(pdfPageAt(pages,index+1).mediaBox);
    // Chromium rounds a requested CSS paper size when converting it to PDF points.
    if (Math.abs(right - left - width * .75) > 1 || Math.abs(top - bottom - height * .75) > 1) {
      throw new Error('The PDF does not match the print preview paper size for page ' + (label || index + 1) + '.');
    }
  }
  const root = pdf.trailer.entries.Root;
  if (!isPdfRef(root)) throw new Error('The printed PDF has no editable catalog.');
  const objects:{ref:ReturnType<typeof pdfRef>;value:ReturnType<typeof pdfDict>}[]=[];
  const catalog={...pdf.catalog.entries};
  const customLabels=plan.some((page,index)=>page.label!==String(index+1));
  if(customLabels){
    const ranges = plan.map(({ label }, pageIndex) => ({ pageIndex, prefix: label, style: null, start: 1 }));
    catalog.PageLabels=pdfPageLabelNumberTree(ranges, { dict: pdfDict, name: pdfName });
  }

  let next=maxPdfObjectNumber(pdf)+1;
  const metadata=plan[0]?.wordProperties;
  const trailerEntries:Record<string,PdfValue>={};
  if(metadata){
    // The print surface uses a neutral title. Add only the explicitly selected
    // DOCX core fields. Never copy custom properties, edit history or paths.
    const info:Record<string,string>={};
    if(metadata.title)info.Title=metadata.title;
    if(metadata.author)info.Author=metadata.author;
    if(metadata.subject)info.Subject=metadata.subject;
    if(metadata.keywords)info.Keywords=metadata.keywords;
    const ref=pdfRef(next++);
    objects.push({ref,value:pdfDict(info)});
    trailerEntries.Info=ref;
  }

  const withOutline=plan.some(page=>page.wordOutline?.length);
  if(withOutline){
    type Node={ref:ReturnType<typeof pdfRef>;level:number;entries:Record<string,PdfValue>;children:Node[]};
    const tree:Node={ref:pdfRef(next++),level:0,entries:{Type:pdfName('Outlines')},children:[]};
    const stack:Node[]=[tree];
    for(const [i,page] of plan.entries()){
      const target=pdfPageAt(pages,i+1);
      const [,bottom,,top]=pdfBoxCoordinates(target.mediaBox);
      for(const {title,level,top:offset} of page.wordOutline??[]){
        // A skipped heading level attaches to its nearest preceding ancestor.
        while(stack.length>1&&itemAt(stack, stack.length - 1).level>=level)stack.pop();
        const parent=itemAt(stack, stack.length - 1);
        const node:Node={ref:pdfRef(next++),level,children:[],entries:{
          Title:title,Parent:parent.ref,Dest:[target.pageRef,pdfName('XYZ'),null,top-offset*(top-bottom),null],
        }};
        parent.children.push(node);
        stack.push(node);
      }
    }
    function write(node:Node):number{
      const {ref,entries,children}=node;
      let count=0;
      for(const [i,child] of children.entries()){
        if(i>0)child.entries.Prev=itemAt(children, i-1).ref;
        if(i+1<children.length)child.entries.Next=itemAt(children, i+1).ref;
        count+=write(child)+1;
      }
      if(count){
        entries.First=itemAt(children, 0).ref;
        entries.Last=itemAt(children, children.length - 1).ref;
        entries.Count=count;
      }
      objects.push({ref,value:pdfDict(entries)});
      return count;
    }
    write(tree);
    catalog.Outlines=tree.ref;
  }
  if(customLabels||withOutline)objects.push({ref:root,value:pdfDict(catalog)});
  return objects.length ? compilePrintedPages({ ...pdf, objectsToWrite: objects, trailerEntries }) : bytes;
}
