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
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

// Inspect the emitted ZIP independently of the active presentation session.
export async function timingReader(tree) {
  const load = file => import(pathToFileURL(join(tree, 'node_modules/@mokrew', file + '.js')));
  const [{readArchiveText}, {processMarkupCompatibility}, {SUPPORTED_PPTX_NAMESPACES},
    {childOoxmlElements, parseOoxmlXml}, {describePptxTimingRoots}] = await Promise.all([
    load('document/dist/opc/opc/package'), load('document/dist/opc/ooxml/mce'),
    load('document/dist/opc/ooxml/namespaces'), load('document/dist/opc/ooxml/xmlAst'),
    load('growth.document.pptx/dist/engine/pptxRuntime/ast/timingStructure'),
  ]);
  return (entries, part) => {
    const xml = parseOoxmlXml(readArchiveText(entries, part), part);
    const view = processMarkupCompatibility(xml, SUPPORTED_PPTX_NAMESPACES);
    const slide = childOoxmlElements(view, undefined, 'sld')[0];
    if (!slide) throw new Error('Missing slide root in ' + part);
    return describePptxTimingRoots(slide.name, slide.children, part);
  };
}
