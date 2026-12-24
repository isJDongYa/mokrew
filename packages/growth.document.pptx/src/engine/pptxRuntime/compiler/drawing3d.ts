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
import { isDeepStrictEqual } from 'node:util';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { findParent, firstChildInNamespace, insertBeforeNamedChildren, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

type Syntax = ReturnType<typeof requiredShape>;
type Markup = Readonly<{ scene?: Syntax; format?: Syntax }>;

export function writePptxDrawing3d(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, markup: Markup): void {
  const { inspection, slide, slideDocument, slideRoot } = slideEditContext(entries, slideId);
  const authoredShape = requiredShape(slideRoot, shapeId);
  const { presentationml, drawingml } = inspection.profile;
  const sources = new WeakMap<Syntax, Syntax>();
  let projectedShape: Syntax | undefined;
  processMarkupCompatibility(slideDocument, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation: true,
    onElement(source: Syntax, projected: Syntax) {
      sources.set(projected, source);
      if (source === authoredShape) projectedShape = projected;
    },
  });
  const properties = firstChildInNamespace(projectedShape, 'spPr', presentationml);
  const authoredProperties = properties && sources.get(properties);
  if (!authoredProperties) throw new Error('PPTX 3D shape properties are missing: ' + shapeId);

  function writeChild(localName: string, staged: Syntax | undefined, following: string[]): void {
    const active = firstChildInNamespace(properties, localName, drawingml);
    const original = active && sources.get(active);
    if (isDeepStrictEqual(original, staged)) return;
    if (original) {
      const parent = findParent(authoredProperties, original);
      if (!parent) throw new Error('PPTX 3D drawing child has no authored parent: ' + localName);
      parent.children.splice(parent.children.indexOf(original), 1, ...(staged ? [cloneOoxmlNode(staged)] : []));
    } else if (staged && authoredProperties) insertBeforeNamedChildren(authoredProperties, cloneOoxmlNode(staged), following);
  }
  writeChild('scene3d', markup.scene, ['sp3d', 'extLst']);
  writeChild('sp3d', markup.format, ['extLst']);
  writeArchiveText(entries, slide.partPath, serializeOoxmlXml(slideDocument));
}
