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
import { optionalField } from '@mokrew/contracts/field-values';
import { changedDocxXmlPart, createDocxXmlPartDraft, type DocxXmlPart } from '../ast/xmlPart.js';
import { docxStage } from '../diagnostics.js';
import { docxXmlPartBytes } from '../opc/xmlPartBytes.js';
import { refreshStoreChecksums, type BindingControl } from '../wordBindingChecksum.js';

type Document = {
  xmlParts: readonly DocxXmlPart[];
  word: { contentControls?: readonly BindingControl[] };
};

// A binding's check value covers the exact serialization of its data store.
// Compile only referenced, changed stores once, after the last command. The
// owner parts returned here belong to the same undo step as the data edit.
export function compileBindingChanges(before: Document, candidate: Document, changed: readonly string[]) {
  const controls = candidate.word.contentControls;
  if (!controls?.some(({ dataBinding }) => dataBinding?.storeItemChecksum !== undefined &&
    dataBinding.customXmlPartPath && changed.includes(dataBinding.customXmlPartPath))) return;
  const parts = new Map(candidate.xmlParts.map(part => [part.path, part]));
  const owners: string[] = [];
  let compiled = false;
  refreshStoreChecksums(controls, path => {
    if (!changed.includes(path)) return;
    const part = parts.get(path);
    if (!part) return;
    const prior = before.xmlParts.find(item => item.path === path);
    if (part.tree === prior?.tree) return;
    docxStage('compile-binding');
    compiled = true;
    return { bytes: docxXmlPartBytes(part), ...optionalField('before', prior), incremental: part };
  }, {
    readPart(path) {
      const part = parts.get(path);
      if (!part) throw new Error('Missing DOCX binding part ' + path);
      return createDocxXmlPartDraft(part).tree;
    },
    write(path, tree) {
      parts.set(path, changedDocxXmlPart(path, tree));
      owners.push(path);
    },
  });
  if (compiled) return { parts: [...parts.values()], owners };
  return undefined;
}
