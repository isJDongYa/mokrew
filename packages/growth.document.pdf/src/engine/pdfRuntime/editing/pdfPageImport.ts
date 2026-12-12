import { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { collectPdfNamedDestinationContexts } from '../document/pdfDestinationStructure.js';
import { pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { extractPdfPageLabels } from '../document/pdfPageLabelStructure.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';
import { editablePageTreeContext, materializePdfPageTreeLeafEntries, validateCurrentPageNumber, validatePagePosition, validatePdfPageSelection } from './pdfPageSequence.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } from './pdfSessionMutationValues.js';
import { pdfPageLabelNumberTree } from './pdfPageLabelEditing.js';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';
import { prepareImportedAcroForm } from './pdfPageImportForm.js';

type ImportCommand = { dataBase64:string; pageNumbers?:number[]; position?:number; replacePage?:number };
type Dictionary = ReturnType<typeof pdfDict>;
type Ref = ReturnType<typeof pdfRef>;
type Page = { pageRef:Ref; dict:Dictionary };
const maximumBytes = 20 * 1024 * 1024;
const pdfRefKey = (value: unknown) => {
  const { objectNumber, generationNumber } = value as Ref;
  return objectKey(objectNumber,generationNumber);
};
const nameOf = (value:unknown) => isPdfName(value) ? (value as {value:string}).value : undefined;

export function readPdfPageImportSource(encoded:unknown) {
  if (typeof encoded !== 'string' || !encoded.length || encoded.length > 4 * Math.ceil(maximumBytes / 3)
    || !/^[A-Za-z0-9+/]+={0,2}$/u.test(encoded)) throw new RangeError('请选择不超过 20 MiB 的有效 PDF。');
  const source = parsePdfDocumentModel(Buffer.from(encoded,'base64'));
  if (source.security.encrypted || source.trailer.entries.Encrypt !== undefined) throw new Error('请先使用未加密的来源副本。');
  return source;
}

export function planPdfPageImport(model: ReturnType<typeof parsePdfDocumentModel>, command: ImportCommand) {
  const source=readPdfPageImportSource(command.dataBase64);
  const oldPages = model.getPages() as Page[];
  const tree = editablePageTreeContext(model,oldPages);
  const sourcePages = source.getPages() as Page[];
  const numbers = command.pageNumbers ?? sourcePages.map((_,index)=>index+1);
  validatePdfPageSelection(numbers,sourcePages.length);
  if (numbers.length>200) throw new RangeError('每次最多导入 200 页。');
  const selected = numbers.map(number=>sourcePages[number-1]!);
  const replacement = command.replacePage;
  const position = command.position ?? oldPages.length+1;
  if (replacement===undefined) validatePagePosition(position,oldPages.length+1,'insert');
  else {
    validateCurrentPageNumber(replacement,oldPages.length);
    if (selected.length!==1 || command.position!==undefined) throw new RangeError('替换页面时请选择一张来源页。');
    const page=oldPages[replacement-1]!;
    if (page.dict.entries.Annots!==undefined || page.dict.entries.StructParents!==undefined || page.dict.entries.DPart!==undefined) {
      throw new Error('这一页含批注、标签或印刷资料，需先保留这些关联再替换。');
    }
  }
  if (model.catalog.entries.DPartRoot!==undefined || source.catalog.entries.OCProperties!==undefined) {
    throw new Error('当前导入无法保留来源图层或目标印刷分段。');
  }
  const form = replacement === undefined && selected.length === sourcePages.length ? prepareImportedAcroForm(model,source) : undefined;

  let number=maxPdfObjectNumber(model)+1;
  const next=()=>pdfRef(number++);
  const records:{ref:Ref;value:unknown}[]=[];
  const pages=new Map(selected.map(page=>[pdfRefKey(page.pageRef),replacement===undefined ? next() : oldPages[replacement-1]!.pageRef]));
  const copies=new Map(pages);
  const sourcePageKeys=new Set(sourcePages.map(page=>pdfRefKey(page.pageRef)));
  const names=new Map<string,unknown>(collectPdfNamedDestinationContexts(source).flatMap(({name,entryValue})=>name ? [[name,entryValue]] : []));

  function copy(value:unknown, depth=0):unknown {
    if (depth>128) throw new RangeError('来源 PDF 对象嵌套过深。');
    if (isPdfRef(value)) {
      const key=pdfRefKey(value);
      if (copies.has(key)) return copies.get(key);
      if (sourcePageKeys.has(key)) throw new Error('所选页引用了未选中的来源页。请同时导入被引用的页。');
      if (copies.size>=100_000) throw new RangeError('来源 PDF 对象过多。');
      const object=source.objects.get(key);
      if (!object) throw new Error('来源 PDF 包含无法定位的对象引用。');
      const ref=next();
      copies.set(key,ref);
      records.push({ref,value:copy(object.value,depth+1)});
      return ref;
    }
    if (Array.isArray(value)) return value.map(item=>copy(item,depth+1));
    if (isPdfStream(value)) {
      const stream=value as ReturnType<typeof pdfStream>;
      if (Object.hasOwn(stream.dict.entries,'F')) throw new Error('来源 PDF 使用了外部内容流。');
      const cloned=copyEntries(stream.dict,depth+1);
      delete cloned.Length;
      return pdfStream(stream.data,cloned);
    }
    if (isPdfDict(value)) return pdfDict(copyEntries(value as Dictionary,depth+1));
    return value;
  }

  function copyEntries(dict:Dictionary, depth:number) {
    const type=source.resolve(dict.entries.Type);
    const subtype=source.resolve(dict.entries.Subtype);
    if (['Catalog','Pages','StructTreeRoot','DPartRoot','DPart'].includes(nameOf(type) ?? '')
      || nameOf(subtype)==='Widget' && !form?.tracksWidget(dict) || dict.entries.StructParent!==undefined || dict.entries.StructParents!==undefined) {
      throw new Error('所选页含需一起导入的表单或结构标签。');
    }
    return Object.fromEntries(Object.entries(form?.formEntries(dict) ?? dict.entries).map(([key,value])=>{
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
    records.push({ref:pages.get(pdfRefKey(page.pageRef))!,value:pdfDict({...cloned,Parent:tree.rootRef})});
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
  const version=(pdf:typeof model) => Math.max(Number(pdf.header.version),Number((pdf.resolve(pdf.catalog.entries.Version) as {value?:string})?.value)||0);
  const catalog={...model.catalog.entries};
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
  if (higherVersion || catalog.PageLabels!==model.catalog.entries.PageLabels || catalog.AcroForm!==model.catalog.entries.AcroForm) {
    records.push({ref:model.trailer.entries.Root as Ref,value:pdfDict(catalog)});
  }
  return {objects:records};
}
