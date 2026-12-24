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
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writePptxDrawingModificationId } from '../presentation/drawingModificationId.js';
import { requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writePptxDrawingRevisions(entries: Map<string, unknown>, slideId: string, ids: Map<string, number>) {
  const context = slideEditContext(entries as Parameters<typeof slideEditContext>[0], slideId);
  for (const [shapeId, id] of ids) {
    writePptxDrawingModificationId(requiredShape(context.slideRoot, shapeId), id);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
