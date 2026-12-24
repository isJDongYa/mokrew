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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import {createHash} from 'node:crypto';
import {parsePdfDocumentAst} from '../document/pdfDocumentAst.js';
import type {parsePdfDocumentModel} from '../document/pdfDocumentModel.js';
import { collectPdfNamedDestinationContexts } from '../document/pdfDestinationStructure.js';
import { pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { extractPdfPageLabels } from '../document/pdfPageLabelStructure.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { describePageReferences, editablePageTreeContext, materializePdfPageTreeLeafEntries, validateCurrentPageNumber, validatePagePosition, validatePdfPageSelection } from './pdfPageSequence.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { pdfPageLabelNumberTree } from '@mokrew/document/pdf/document/pdfPageLabelNumberTree';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';
import { importPageStructures } from './pdfPageStructureProjection.js';
import { prepareImportedAcroForm } from './pdfPageImportForm.js';

type ImportCommand = { dataBase64:string; importBinding?:{documentId:string;revision:number}; pageNumbers?:number[]; position?:number; replacePage?:number; replacementPolicy?:string };
type Dictionary = ReturnType<typeof pdfDict>;
type Ref = ReturnType<typeof pdfRef>;
const maximumBytes = 20 * 1024 * 1024;
const pdfRefKey = (value: Ref) => {
  const { objectNumber, generationNumber } = value;
  return objectKey(objectNumber,generationNumber);
};
const nameOf = (value:unknown) => isPdfName(value) ? value.value : undefined;

export function readPdfPageImportSource(encoded:unknown) {
  if (typeof encoded !== 'string' || !encoded.length || encoded.length > 4 * Math.ceil(maximumBytes / 3)
    || !/^[A-Za-z0-9+/]+={0,2}$/u.test(encoded)) throw new RangeError('请选择不超过 20 MiB 的有效 PDF。');
  const bytes=Buffer.from(encoded,'base64');
  const documentId='import:'+createHash('sha256').update(bytes).digest('hex');
  const source=parsePdfDocumentAst(bytes,{documentId,repairPageTree:false});
  if (source.model.security.encrypted || source.model.trailer.entries.Encrypt !== undefined) throw new Error('请先使用未加密的来源副本。');
  return source;
}

export function pdfReplacementImpact(model:ReturnType<typeof parsePdfDocumentModel>,number:number,policy:unknown) {
  const old=model.getPages()[number-1];
  if (!old)throw new Error('目标页已变化。');
  if (policy!==undefined && policy!=='retain' && policy!=='fields')throw new Error('请选择有效的页面替换策略。');
  const label=extractPdfPageLabels(model).pageLabels[number-1]?.label ?? String(number);
  const anchors=describePageReferences(model,old);
  const raw=model.resolve(old.dict.entries.Annots)??[];
  if (!Array.isArray(raw)) throw new Error('旧页批注列表无法安全迁移。');
  const keep:Ref[]=[],remove:Ref[]=[],widgets:Ref[]=[],linked:Ref[]=[];
  for(const ref of raw) {
    const item=model.resolve(ref);
    if(!isPdfRef(ref)||!isPdfDict(item))throw new Error('旧页批注不是独立对象，无法迁移。');
    if(nameOf(model.resolve(item.entries.Subtype))==='Widget')widgets.push(ref);
    else if(item.entries.StructParent!==undefined){linked.push(ref);keep.push(ref);}
    else if(policy==='fields')remove.push(ref);
    else keep.push(ref);
  }
  if (remove.length) {
    const owners=new Set([pdfRefKey(old.pageRef),...remove.map(pdfRefKey)]);
    if (isPdfRef(old.dict.entries.Annots)) {
      const id=pdfRefKey(old.dict.entries.Annots);
      if ((model.objectReferences.incoming.get(id)??[]).every((e)=>e.fromKey===pdfRefKey(old.pageRef)))owners.add(id);
    }
    for(const ref of remove) {
      const incoming=model.objectReferences.incoming.get(pdfRefKey(ref))??[];
      if (incoming.some((e)=>e.fromKey===null || !owners.has(e.fromKey)))throw new Error('其他对象仍引用旧批注，请保留批注或先解除引用。');
    }
  }
  const fields=extractPdfAcroFormFields(model).filter((f)=>
    f.widgets?.some(w=>w.pageNumber===number)).map((f)=>f.name);
  const retained=raw.filter(r=>!isPdfRef(r) || !remove.includes(r));
  const blocked:string[]=[];
  if(old.dict.entries.StructParents!==undefined)blocked.push('旧页标签仍关联原始 MCID');
  if(old.dict.entries.DPart!==undefined)blocked.push('旧页含印刷分段');
  return {retained,impact:{page:number,label,anchors,fields,widgets:widgets.map(pdfRefKey),linked:linked.map(pdfRefKey),retained:keep.map(pdfRefKey),
    removed:remove.map(pdfRefKey),blocked,policy:policy??'unselected'}};
}

export function planPdfPageImport(model: ReturnType<typeof parsePdfDocumentModel>, command: ImportCommand) {
  const treeSource=readPdfPageImportSource(command.dataBase64);
  const source:ReturnType<typeof parsePdfDocumentModel>=treeSource.model;
  const oldPages = model.getPages();
  const tree = editablePageTreeContext(model,oldPages);
  const sourcePages = source.getPages();
  const numbers = command.pageNumbers ?? sourcePages.map((_,index)=>index+1);
  validatePdfPageSelection(numbers,sourcePages.length);
  if (numbers.length>200) throw new RangeError('每次最多导入 200 页。');
  const selected = numbers.map(number=>itemAt(sourcePages, number-1));
  const replacement = command.replacePage;
  const position = command.position ?? oldPages.length+1;
  const prior=replacement===undefined?undefined:pdfReplacementImpact(model,replacement,command.replacementPolicy);
  if (replacement===undefined) validatePagePosition(position,oldPages.length+1,'insert');
  else {
    validateCurrentPageNumber(replacement,oldPages.length);
    if (selected.length!==1 || command.position!==undefined) throw new RangeError('替换页面时请选择一张来源页。');
    const page=itemAt(oldPages, replacement-1);
    if(!prior)throw new Error('无法确定旧页的保留策略。');
    const {impact}=prior;
    if(impact.blocked.length)throw Object.assign(new Error('当前无法替换，'+impact.blocked.join('，')),{impact});
    if ((page.dict.entries.Annots!==undefined || impact.anchors.length) && !command.replacementPolicy)
      throw Object.assign(new Error('请先确认旧页字段、批注和入站引用的保留策略。'),{impact});
    const incoming=itemAt(selected,0);
    if (prior.retained.length && (page.rotation!==incoming.rotation || (page.userUnit??1)!==(incoming.userUnit??1) ||
        JSON.stringify(page.cropBox)!==JSON.stringify(incoming.cropBox) || JSON.stringify(page.mediaBox)!==JSON.stringify(incoming.mediaBox))) {
      throw Object.assign(new Error('页面尺寸、方向或单位不同，不能原位迁移旧控件和批注。'),{impact});
    }
  }
  if (model.catalog.entries.DPartRoot!==undefined || source.catalog.entries.OCProperties!==undefined) {
    throw new Error('当前导入无法保留来源图层或目标印刷分段。');
  }
  const needsForm=selected.some(page=>{
    const annots=source.resolve(page.dict.entries.Annots);
    return Array.isArray(annots) && annots.some(ref=>{
      const value=source.resolve(ref);
      return isPdfDict(value) && nameOf(value.entries.Subtype)==='Widget';
    });
  });
  const form = replacement === undefined && (needsForm || selected.length===sourcePages.length) ? prepareImportedAcroForm(model,source) : undefined;

  let number=maxPdfObjectNumber(model)+1;
  const next=()=>pdfRef(number++);
  const records:{ref:Ref;value:PdfValue}[]=[];
  const pages=new Map(selected.map(page=>[pdfRefKey(page.pageRef),replacement===undefined ? next() : itemAt(oldPages, replacement-1).pageRef]));
  const copies=new Map(pages);
  const tags=importPageStructures(model,source,replacement??position,pages,copies,next);
  const sourcePageKeys=new Set(sourcePages.map(page=>pdfRefKey(page.pageRef)));
  const names=new Map<string,PdfValue>(collectPdfNamedDestinationContexts(source).flatMap(({name,entryValue})=>name ? [[name,entryValue]] : []));

  function copy(value:PdfValue, depth=0):PdfValue {
    if (depth>128) throw new RangeError('来源 PDF 对象嵌套过深。');
    if (isPdfRef(value)) {
      const key=pdfRefKey(value);
      const existing=copies.get(key);
      if (existing) return existing;
      if (sourcePageKeys.has(key)) throw new Error('所选页引用了未选中的来源页。请同时导入被引用的页。');
      if (copies.size>=100_000) throw new RangeError('来源 PDF 对象过多。');
      if(tags?.dropped.has(key))throw new Error('所选结构依赖其他来源页。');
      const object=tags?.changed.get(key)??source.objects.get(key);
      if (!object) throw new Error('来源 PDF 包含无法定位的对象引用。');
      const ref=next();
      copies.set(key,ref);
      records.push({ref,value:copy(object.value,depth+1)});
      return ref;
    }
    if (Array.isArray(value)) return value.map(item=>copy(item,depth+1));
    if (isPdfStream(value)) {
      const stream=value;
      if (Object.hasOwn(stream.dict.entries,'F')) throw new Error('来源 PDF 使用了外部内容流。');
      const cloned=copyEntries(stream.dict,depth+1);
      delete cloned.Length;
      return pdfStream(stream.data,cloned);
    }
    if (isPdfDict(value)) return pdfDict(copyEntries(value,depth+1));
    return value;
  }

  function copyEntries(dict:Dictionary, depth:number) {
    const type=source.resolve(dict.entries.Type);
    const subtype=source.resolve(dict.entries.Subtype);
    if (['Catalog','Pages','StructTreeRoot','DPartRoot','DPart'].includes(nameOf(type) ?? '')
      || nameOf(subtype)==='Widget' && !form?.tracksWidget(dict) || !tags && (dict.entries.StructParent!==undefined || dict.entries.StructParents!==undefined)) {
      throw new Error('所选页含需一起导入的表单或结构标签。');
    }
    const entries=form?.formEntries(dict) ?? dict.entries;
    return Object.fromEntries(Object.entries(tags?tags.rewrite(entries):entries).map(([key,value])=>{
      if (key==='Dest' || key==='D' && nameOf(source.resolve(dict.entries.S))==='GoTo') {
        const target=source.resolve(value);
        const name = typeof target==='string' ? pdfStructureStringValue(target) : nameOf(target);
        if (name) {
          const named=source.resolve(names.get(name));
          const destination=isPdfDict(named) ? source.resolve(named.entries.D) : named;
          if (!Array.isArray(destination)) throw new Error('来源页的命名目标无法定位。');
          return [key,copy(destination,depth+1)];
        }
      }
      return [key,copy(value,depth+1)];
    }));
  }

  for (const page of selected) {
    const { Parent: _oldParent, ...sourceEntries } = materializePdfPageTreeLeafEntries(source,page,undefined);
    const cloned=copyEntries(pdfDict(sourceEntries),0);
    if (prior?.retained.length && replacement!==undefined) {
      const annots=source.resolve(page.dict.entries.Annots)??[];
      if (!Array.isArray(annots))throw new Error('来源批注列表无效。');
      cloned.Annots=[...prior.retained,...annots.map(v=>copy(v))];
      const old=itemAt(oldPages,replacement-1);
      if(old.dict.entries.Tabs!==undefined)cloned.Tabs=old.dict.entries.Tabs;
    }
    const target=pages.get(pdfRefKey(page.pageRef));
    if(!target)throw new Error('导入页面没有目标引用。');
    records.push({ref:target,value:pdfDict({...cloned,Parent:tree.rootRef})});
  }
  const kids=oldPages.map(page=>page.pageRef);
  if (replacement===undefined) kids.splice(position-1,0,...pages.values());
  for (const page of oldPages) {
    if (replacement!==undefined && oldPages[replacement-1]===page) continue;
    records.push({ref:page.pageRef,value:pdfDict(materializePdfPageTreeLeafEntries(model,page,tree.rootRef))});
  }
  for (const {ref,value} of tree.nodes.values()) {
    if (pdfRefKey(ref)===pdfRefKey(tree.rootRef)) continue;
    const { Parent: _previousParent, ...entries }=value.entries;
    records.push({ref,value:pdfDict({...entries,Kids:[],Count:0})});
  }
  records.push({ref:tree.rootRef,value:pdfDict({...tree.root.entries,Kids:kids,Count:kids.length})});
  const version=(pdf:typeof model) => Math.max(Number(pdf.header.version),Number(nameOf(pdf.resolve(pdf.catalog.entries.Version)))||0);
  const catalog={...model.catalog.entries};
  tags?.merge(catalog,copy,(ref,value)=>records.push({ref,value}));
  const threads=source.resolve(source.catalog.entries.Threads);
  if (Array.isArray(threads)) {
    const reachable=threads.filter(r=>numbers.length===sourcePages.length || isPdfRef(r)&&copies.has(pdfRefKey(r)));
    if (reachable.length){
      const current=model.resolve(catalog.Threads)??[];
      if (!Array.isArray(current))throw new Error('目标文件的文章阅读链结构无效。');
      catalog.Threads=[...current,...reachable.map(v=>copy(v))];
    }
  }
  if (form) {
    const combined = form.combine(copy);
    const current = model.catalog.entries.AcroForm;
    if (isPdfRef(current)) records.push({ref:current,value:combined});
    else catalog.AcroForm = combined;
  }
  const higherVersion=version(source)>version(model);
  if (higherVersion) catalog.Version=pdfName(String(version(source)));
  const oldLabels=extractPdfPageLabels(model).pageLabels;
  const importedLabels=extractPdfPageLabels(source).pageLabels;
  if (replacement===undefined && (oldLabels.length || importedLabels.length)) {
    const labels=oldPages.map((_,index)=>oldLabels[index]);
    labels.splice(position-1,0,...numbers.map(page=>importedLabels[page-1]));
    const ranges=labels.map((label,pageIndex)=>({pageIndex,style:label ? label.style : 'D', start:label?.number ?? pageIndex+1,
      ...(label?.prefix ? {prefix:encodeFormValue(label.prefix)} : {})}));
    catalog.PageLabels=pdfPageLabelNumberTree(ranges,{dict:pdfDict,name:pdfName});
  }
  if (tags || catalog.Threads!==model.catalog.entries.Threads || higherVersion || catalog.PageLabels!==model.catalog.entries.PageLabels || catalog.AcroForm!==model.catalog.entries.AcroForm) {
    const root=model.trailer.entries.Root;
    if (!isPdfRef(root)) throw new Error('Missing PDF catalog reference');
    records.push({ref:root,value:pdfDict(catalog)});
  }
  const pageOrigins: import('../document/pdfChangeImpact.js').PageOrigin[] = selected.map((page,index)=>{
    const number=itemAt(numbers, index);
    const target=pages.get(pdfRefKey(page.pageRef));
    if(!target)throw new Error('导入页面没有目标引用。');
    return {
      source:{documentId:command.importBinding?.documentId??treeSource.documentId,revision:command.importBinding?.revision??treeSource.revision,page:number,nodeId:itemAt(treeSource.pages, number-1).meta.nodeId},
      target:'pdf:page:'+target.objectNumber+':'+target.generationNumber,
      kind:replacement===undefined?'import':'replace',
    };
  });
  return {objects:records,pageOrigins,...(prior?{replacement:prior.impact}:{})};
}
