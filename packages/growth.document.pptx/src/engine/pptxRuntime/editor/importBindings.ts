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
import { isList } from '@mokrew/contracts/field-values';
import type { OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';

// Rebind path-valued AST fields only. In particular a title, formula or run
// containing a literal source file name must remain byte-for-byte identical.
const pathFields = /(?:PartPath|Part|ResourceId|PartPaths|^resourceId|^partPath|^partPaths|^resolvedTarget|^target|^tableStyleThemeKey)$/u;

type Donor = ReturnType<typeof import('../parser/presentation.js').parsePptxPresentationAst>;
type Import = {
  masters: readonly { id: number; relationshipId: string }[];
  relationships: readonly OoxmlPackageRelationship[];
  parts: readonly {partPath:string}[];
};

export function bindImportedPresentation(donor: Donor, edit: Import, paths: ReadonlyMap<string, string>) {
  const masterIds = new Map<string, { id:string; relationshipId:string }>();
  for (const declaration of edit.masters) {
    const rel = edit.relationships.find(r => r.id === declaration.relationshipId);
    const part = edit.parts.find(p => p.partPath === rel?.resolvedTarget);
    if (part) masterIds.set(part.partPath, { id: String(declaration.id), relationshipId: declaration.relationshipId });
  }
  function remap(value: string, field: string) {
    if (field === 'locator') {
      const [part = '', ...suffix] = value.split('#');
      return [paths.get(part) ?? part, ...suffix].join('#');
    }
    return pathFields.test(field) ? paths.get(value) ?? value : value;
  }
  // Rebind only cloned syntax. Clone each selection as a unit to preserve
  // shared references between projections and native text/diagram markup.
  function rebind<T extends object>(value: T): T {
    const copy = structuredClone(value);
    const seen = new Set<object>();
    function record(node: unknown): node is Record<string,unknown> {
      return !!node && typeof node === 'object';
    }
    function visit(node:unknown, field = '') {
      if (!record(node) || seen.has(node)) return;
      seen.add(node);
      const list = isList(node);
      for (const [key, item] of Object.entries(node)) {
        const role = list ? field : key;
        if (typeof item === 'string') node[key] = remap(item,role);
        else visit(item,role);
      }
      if (typeof node.partPath === 'string') {
        const identity = masterIds.get(node.partPath);
        if (identity) Object.assign(node,identity);
      }
    }
    visit(copy);
    return copy;
  }
  const moved = <T extends {partPath?:string}>(records: readonly T[]) =>
    records.filter(item => item.partPath !== undefined && paths.has(item.partPath));
  const index = <T>(values?: Readonly<Record<string,T>>) => {
    const output: Record<string,T> = {};
    if (values) for (const [name, data] of Object.entries(values)) {
      const path = paths.get(name);
      if (path) output[path] = data;
    }
    return output;
  };
  const deck = donor.presentation;
  const presentation = {
    slides: Array.from<import('../presentationTypes.js').PresentationSlide>(deck.slides),
    masters: moved(deck.masters), layouts: moved(deck.layouts), themes: moved(deck.themes),
    notesMasters: moved(deck.notesMasters), tableStyles: deck.tableStyles && { ...deck.tableStyles, themes: index(deck.tableStyles.themes) },
    commentAuthors: moved(deck.commentAuthors),
    modernCommentAuthors: moved(deck.modernCommentAuthors),
  };
  return {
    rebind, ...rebind({ presentation, textInheritance: { parts: index(donor.textInheritance?.parts) },
      textBodiesBySlide: donor.textBodiesBySlide, mediaSourcesBySlide: donor.mediaSourcesBySlide }),
    resourcePaths: donor.resourcePaths.flatMap(path => paths.get(path) ?? []),
    resourceMimeTypes: index(donor.resourceMimeTypes),
    drawingWrappers: donor.drawingWrappers, authoredShapeIdsBySlide: donor.authoredShapeIdsBySlide,
    authoredGroupShapeIdsBySlide: donor.authoredGroupShapeIdsBySlide, authoredTypefaces: donor.authoredTypefaces,
  };
}
