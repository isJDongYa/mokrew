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
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { withPptxCustomXml, type CustomXmlEdit, type CustomXmlItem } from '../ast/customXml.js';

function invalid(): never {
  throw new TypeError('自定义 XML 元数据的目标、属性或取值无效。');
}

// The command accepts one schema-defined field. Neither arbitrary XML, file
// paths inside a schema library, nor executable behavior can be injected.
export function editCustomXmlMetadata(ast: import('../presentationTypes.js').PresentationSnapshot, command: import('../presentationTypes.js').PresentationEdit) {
  const { partPath, role, index, field, value } = command;
  if (typeof partPath !== 'string' || typeof index !== 'number' || !Number.isSafeInteger(index) || index < 0
      || typeof field !== 'string' || typeof value !== 'string' || value.length > 32767
      || /[^\u0009\u000a\u000d\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]/u.test(value)) invalid();
  const pkg = ast.presentation.package;
  const item = pkg.customXml?.find(node => node.partPath === partPath);
  if (!item || item.invalidProperties) invalid();
  const next: CustomXmlItem = { ...item };
  let target = partPath;
  if (role === 'schemaReference') {
    if (field !== 'uri' || !item.propertiesPart || !item.schemas || index >= item.schemas.length || item.retained) invalid();
    if (item.schemas[index] === value) return {ast,changed:false};
    target = item.propertiesPart;
    next.schemas = item.schemas.map((entry,i) => i===index ? value : entry);
  } else if (role === 'schemaLibrary') {
    if ((field !== 'uri' && field !== 'schemaLanguage') || !item.library || !item.library[index]) invalid();
    if (field === 'schemaLanguage' && value.trim().replace(/[ \r\n\t]+/gu,' ') !== value) invalid();
    if (item.library[index][field] === value) return {ast,changed:false};
    next.library = item.library.map((entry,i) => i===index ? { ...entry, [field]: value } : entry);
  } else if (role === 'characteristic') {
    if ((field !== 'val' && field !== 'relation') || !item.characteristics || !item.characteristics[index]) invalid();
    if (field === 'relation' && !['ge','le','gt','lt','eq'].includes(value)) invalid();
    if (item.characteristics[index][field] === value) return {ast,changed:false};
    next.characteristics = item.characteristics.map((entry,i) => i===index ? { ...entry, [field]: value } : entry);
  } else invalid();
  const edit: CustomXmlEdit = {partPath:target,role,index,field,value};
  const meta = createNodeMeta({ ...ast.meta, dirtyState:'modified' });
  const nodeId = 'pptx:presentation:custom-xml:' + target;
  const updated = withPptxCustomXml(pkg,pkg.customXml.map(node => node===item ? next : node));
  return {
    ast: { ...ast,meta,dirtyNodeIds:[...new Set([...ast.dirtyNodeIds,nodeId])],
      customXmlEdits:[...ast.customXmlEdits ?? [],edit],
      presentation:{ ...ast.presentation,meta,package:updated } },
    changed:true,changedNodeIds:[nodeId],structuralChanges:[{kind:'custom-xml-metadata',nodeId,role,index,field}],
    inverse:{kind:'pptx.internal.restore', commandKind:command.kind},
  };
}
