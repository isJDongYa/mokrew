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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { parsePdfContentStreamAst, serializePdfContentStreamAst } from '../content/pdfContentStream.js';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { pdfStructureRefKey, pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';

type Entries = Record<string, PdfValue>;
type Dictionary = ReturnType<typeof pdfDict>;
type Copy = (value: PdfValue) => PdfValue;
const resolveDict = (model: PdfDocumentModel, value: unknown): Dictionary | undefined => {
  const entry = model.resolve(value);
  return isPdfDict(entry) ? entry : undefined;
};
const resolveList = (model: PdfDocumentModel, value: PdfValue | undefined): PdfValue[] => {
  const entry = model.resolve(value);
  if (value !== undefined && !Array.isArray(entry)) throw new Error('PDF 表单列表结构无效。');
  return Array.isArray(entry) ? entry : [];
};
const under = (field: string, parent: string) => field === parent || field.startsWith(parent + '.');

export function prepareImportedAcroForm(destination: PdfDocumentModel, source: PdfDocumentModel) {
  const imported = resolveDict(source, source.catalog.entries.AcroForm);
  if (!imported) return;
  const defaults = imported.entries;
  const roots = resolveList(source, imported.entries.Fields);
  if (!roots.length) return;
  const target = resolveDict(destination, destination.catalog.entries.AcroForm);
  if (imported.entries.XFA !== undefined || target?.entries.XFA !== undefined) throw new Error('合并 PDF 前请先转换 XFA 表单。');
  const targetFields = resolveList(destination, target?.entries.Fields);
  const sourceFields = extractPdfAcroFormFields(source);
  if (sourceFields.some(field => field.type === 'Sig' && field.value != null))
    throw new Error('带有已签名表单字段的 PDF 无法合并。');
  const sourceFormNames = sourceFields.flatMap(field => field.name ? [field.name] : []);
  const destinationNames = (extractPdfAcroFormFields(destination)).flatMap(field => field.name ? [field.name] : []);
  const reserved = new Set([...sourceFormNames, ...destinationNames]);
  const collision = (name: string, names: Iterable<string, void, void>) => [...names].some(item => under(item,name) || under(name,item));
  const renamed = new Map<string, string>();
  const rootEntries = new Set<Dictionary>();
  const rootNames = new Set<string>();
  const widgets = new Set<Dictionary>();
  const fields = new Set<Dictionary>();
  const useFormAlignment = new Set<Dictionary>();
  function collect(values: unknown[], parent?: unknown, depth = 0, inheritedAlignment = false) {
    if (depth > 100) throw new Error('PDF 表单层级超过支持上限。');
    for (const value of values) {
      const field = resolveDict(source, value);
      if (!field || fields.has(field) || fields.size > 100_000) throw new Error('PDF 表单字段图无效。');
      if (parent === undefined ? field.entries.Parent !== undefined : source.resolve(field.entries.Parent) !== source.resolve(parent))
        throw new Error('PDF 表单字段父节点无效。');
      fields.add(field);
      // Preserve the source form default at the first variable text field.
      // A root may also be an untyped group, a push button or a signature.
      const type = pdfNameValue(source.resolve(field.entries.FT));
      const aligned = inheritedAlignment || field.entries.Q !== undefined;
      if (!aligned && (type === 'Tx' || type === 'Ch')) useFormAlignment.add(field);
      if (pdfNameValue(source.resolve(field.entries.Subtype)) === 'Widget') widgets.add(field);
      collect(resolveList(source, field.entries.Kids), value, depth + 1, aligned || useFormAlignment.has(field));
    }
  }
  collect(roots);
  for (const raw of roots) {
    const root = resolveDict(source, raw);
    if(!root)throw new Error('来源 PDF 的表单根字段无效。');
    rootEntries.add(root);
    const rootName = pdfStructureStringValue(source.resolve(root.entries.T));
    if (!rootName || rootName.includes('.') || rootNames.has(rootName)) throw new Error('来源 PDF 的表单根字段名称无效或重复。');
    rootNames.add(rootName);
    if (!collision(rootName, destinationNames)) continue;
    let candidate = rootName;
    for (let suffix=2; collision(candidate,reserved); suffix++) candidate = rootName+' ('+suffix+')';
    reserved.add(candidate);
    renamed.set(rootName, candidate);
  }

  const sourceResources = resolveDict(source, imported.entries.DR);
  const targetResources = resolveDict(destination, target?.entries.DR);
  const fontRenames = new Map<string,string>();
  const resourceGroups = new Map<string,{ existing:Entries; added:Entries }>();
  for (const [category, raw] of Object.entries(sourceResources?.entries ?? {})) {
    if (category === 'ProcSet') continue;
    const resource = resolveDict(source,raw);
    if (!resource) throw new Error('PDF 表单的默认资源结构无效。');
    const existing = resolveDict(destination,targetResources?.entries[category])?.entries ?? {};
    const added: Entries = {};
    const occupied = new Set([...Object.keys(existing), ...Object.keys(resource.entries)]);
    for (const [key, item] of Object.entries(resource.entries)) {
      let alias = key;
      if (Object.hasOwn(existing,key)) {
        for (let suffix=2;occupied.has(alias);suffix++) alias = key+'_'+suffix;
        occupied.add(alias);
        if (category === 'Font') fontRenames.set(key,alias);
      }
      added[alias] = item;
    }
    resourceGroups.set(category,{existing,added});
  }

  function defaultAppearance(value: PdfValue) {
    const resolved = source.resolve(value);
    if (typeof resolved !== 'string' || !fontRenames.size) return resolved;
    const ast = parsePdfContentStreamAst(resolved);
    for (const node of ast.nodes) {
      if (node.kind !== 'operator' || node.operator !== 'Tf') continue;
      const oldFont = pdfNameValue(node.operands[0]);
      const replacement = oldFont && fontRenames.get(oldFont);
      if (replacement) node.operands = [pdfName(replacement), ...node.operands.slice(1)];
    }
    return serializePdfContentStreamAst(ast);
  }

  function qualifiedName(name: string) {
    const [rootName=''] = name.split('.');
    const replacement = renamed.get(rootName);
    return replacement ? replacement + name.slice(rootName.length) : name;
  }
  function remapName(value:PdfValue) {
    const name = pdfStructureStringValue(source.resolve(value));
    if (name === undefined) return value;
    const replacement = qualifiedName(name);
    return replacement === name ? value : encodeFormValue(replacement);
  }
  const fieldNamesByRef = new Map(sourceFields.flatMap(field => field.ref && field.name ? [[field.ref,field.name] as const] : []));
  const terminalNames = sourceFields.flatMap(field => field.terminal && field.name ? [field.name] : []);
  const resetNames = sourceFields.flatMap(({ name, terminal, type, flags=0 }) => terminal && name
    && (type === 'Tx' || type === 'Ch' || type === 'Btn' && !(flags & 65536)) && !(flags & 1) ? [name] : []);

  function formEntries(original: Dictionary): Entries {
    const entries = { ...original.entries };
    if (rootEntries.has(original)) {
      const name = pdfStructureStringValue(source.resolve(entries.T));
      const replacement = name && renamed.get(name);
      if (replacement) entries.T = encodeFormValue(replacement);
      if (entries.DA === undefined && defaults.DA !== undefined) entries.DA = defaults.DA;
    }
    if (useFormAlignment.has(original)) entries.Q = source.resolve(defaults.Q) ?? 0;
    if (fields.has(original) && entries.DA !== undefined) entries.DA = defaultAppearance(entries.DA);
    const action = pdfNameValue(source.resolve(entries.S));
    const type = pdfNameValue(source.resolve(entries.Type));
    if (action === 'ResetForm' || action === 'SubmitForm') {
      const scopes = resolveList(source,entries.Fields);
      const flags = source.resolve(entries.Flags);
      const exclude = typeof flags === 'number' && Boolean(flags & 1);
      if (entries.Fields === undefined || exclude) {
        const exceptions = scopes.flatMap(value => {
          const ref = isPdfRef(value) ? pdfStructureRefKey(value) : null;
          const label = ref ? fieldNamesByRef.get(ref) : pdfStructureStringValue(source.resolve(value));
          return label ? [label] : [];
        });
        const names = action === 'ResetForm' ? resetNames : terminalNames;
        entries.Fields = names.filter(name => !exceptions.some(skip => under(name,skip))).map(name => encodeFormValue(qualifiedName(name)));
        if (exclude) entries.Flags = flags & ~1;
      } else entries.Fields = scopes.map(remapName);
    } else if (action === 'Hide') {
      const targets = source.resolve(entries.T);
      if (targets !== undefined && entries.T !== undefined) entries.T = Array.isArray(targets) ? targets.map(remapName) : remapName(entries.T);
    } else if (type === 'SigFieldLock') {
      if (entries.Fields !== undefined) entries.Fields = resolveList(source,entries.Fields).map(remapName);
    }
    return entries;
  }

  return {
    renamedNames:[...renamed],
    tracksWidget: (dict:Dictionary) => widgets.has(dict),
    formEntries,
    combine(copy:Copy) {
      const entries:Entries = { ...target?.entries, Fields:[...targetFields, ...roots.map(value => copy(value))] };
      const resources:Entries = { ...targetResources?.entries };
      for (const [category,{existing,added}] of resourceGroups) {
        resources[category] = pdfDict({ ...existing, ...Object.fromEntries(Object.entries(added).map(([name,value])=>[name,copy(value)])) });
      }
      if (Object.keys(resources).length) entries.DR = pdfDict(resources);
      const order = [...resolveList(destination, target?.entries.CO), ...resolveList(source, imported.entries.CO).map(value => copy(value))];
      if (order.length) entries.CO = order;
      if (source.resolve(imported.entries.NeedAppearances) === true) entries.NeedAppearances = true;
      const sourceFlags = source.resolve(imported.entries.SigFlags);
      const targetFlags = destination.resolve(target?.entries.SigFlags);
      if (typeof sourceFlags==='number' && Number.isInteger(sourceFlags)) entries.SigFlags = (typeof targetFlags==='number' && Number.isInteger(targetFlags) ? targetFlags : 0) | sourceFlags;
      return pdfDict(entries);
    },
  };
}
