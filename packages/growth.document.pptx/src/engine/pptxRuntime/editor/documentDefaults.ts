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
import { omitUndefined, isList } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { tableStylePartPath, type RecentColor } from '../ast/documentDefaults.js';

type Attr = { name:{ localName:string; namespaceUri:string; prefix:string }; value:string };
type Catalog = { source?:{ partPath:string; root:{ attributes:readonly Attr[] } };
  choices:readonly { id:string }[]; defaultId?:string };
type Snapshot = { presentation:{ conformance:string; declaredConformance?:string; partPath:string; recentColors?:readonly RecentColor[]; tableStyles:Catalog };
  source:{ parts:readonly {partPath:string}[] } };

function updateTableDefault(ast:Snapshot, id:string) {
  const { tableStyles, partPath, conformance } = ast.presentation;
  if (!tableStyles.choices.some(choice => choice.id === id)) throw new Error('Unknown PPTX table style ID');
  const old = tableStyles.source;
  const drawing = conformance === 'strict' ? ns.strictDrawingml : ns.drawingml;
  const source = old ?? {
    partPath: tableStylePartPath(partPath,ast.source.parts.map(item=>item.partPath)),
    root: { kind:'element', name:Object.freeze({ prefix:'a',localName:'tblStyleLst',namespaceUri:drawing }),
      attributes:[Object.freeze({ name:Object.freeze({prefix:'xmlns',localName:'a',namespaceUri:ns.xmlns}), value:drawing })],
      children:Object.freeze([]) },
  };
  const attrs: Attr[] = source.root.attributes.filter(item => item.name.namespaceUri || item.name.localName !== 'def');
  attrs.push(Object.freeze({ name:Object.freeze({prefix:'',localName:'def',namespaceUri:''}), value:id }));
  // Theme changes re-project the catalog from its immutable syntax node.
  const root = Object.freeze({ ...source.root, attributes:Object.freeze(attrs) });
  return Object.freeze({ ...tableStyles,defaultId:id,source:Object.freeze({partPath:source.partPath,root}) });
}

export function editDocumentDefaults<T extends Snapshot>(ast:T, command:{recentColors?: readonly string[]; defaultTableStyleId?: string; declaredConformance?: string | null}) {
  const previous: T["presentation"] = ast.presentation;
  let recentColors = previous.recentColors, tableStyles = previous.tableStyles;
  let declaredConformance = previous.declaredConformance;
  const changed: string[] = [];
  if (command.recentColors === undefined && command.defaultTableStyleId === undefined && command.declaredConformance === undefined) {
    throw new TypeError('Choose at least one PPTX document default');
  }
  if (command.declaredConformance !== undefined) {
    // ECMA-376 19.2.1.26 defaults the declaration to Transitional. A
    // declaration is not a namespace conversion or a validation result.
    const claim = command.declaredConformance;
    if (claim !== previous.conformance && !(claim === null && previous.conformance === 'transitional')) {
      throw new TypeError('PPTX conformance declaration must match the package family');
    }
    if ((claim ?? undefined) !== declaredConformance) {
      declaredConformance = claim === null ? undefined : previous.conformance;
      changed.push('declaredConformance');
    }
  }
  if (command.recentColors !== undefined) {
    if (!isList(command.recentColors)) throw new TypeError('PPTX recent colors must be an array');
    const ordered = Array.from(command.recentColors, color => {
      if (typeof color !== 'string' || !/^#[a-f0-9]{6}$/iu.test(color)) throw new TypeError('Expected PPTX recent color #RRGGBB');
      return Object.freeze({ kind:'srgbClr' as const, components:Object.freeze({val:color.slice(1).toUpperCase()}), transforms:Object.freeze([]) });
    });
    if (JSON.stringify(ordered) !== JSON.stringify(recentColors)) {
      recentColors = Object.freeze(ordered);
      changed.push('recentColors');
    }
  }
  if (command.defaultTableStyleId !== undefined) {
    if (typeof command.defaultTableStyleId !== 'string') throw new TypeError('Invalid PPTX table style ID');
    const id = command.defaultTableStyleId.toUpperCase();
    if (id !== tableStyles.defaultId) {
      tableStyles = updateTableDefault(ast,id);
      changed.push('defaultTableStyleId');
    }
  }
  return { changed, presentation: omitUndefined({ ...previous, recentColors, tableStyles, declaredConformance }) };
}
