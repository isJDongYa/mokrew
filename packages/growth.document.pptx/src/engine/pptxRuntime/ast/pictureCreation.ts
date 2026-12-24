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
import { isPptxImageMimeType } from '../presentation/editorConstants.js';
import type { PresentationDrawing, PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { pptxCropPercentage } from '../presentation/coordinates.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { drawingNamespaces } from './drawingCreation.js';
import { imageBytes, relationshipAttributeValue, relationshipReferences } from '../presentation/editorSlideLifecycle.js';
import {
  attribute, elementChildren, elementChildrenInNamespace, ensureChild, firstChild, firstChildInNamespace, removeNode, transformElement,
} from '../presentation/editorXmlSupport.js';
import { isPptxSvg, PPTX_SVG_EXTENSION_URI, PPTX_SVG_MIME, pptxPictureMeasurements } from '../presentation/pictureResources.js';

const plain = (name: string) => ooxmlName('', name, '');

export function preparePptxPictureInput(command: Pick<PresentationEdit, 'mimeType' | 'svgBase64' | 'dataBase64'>) {
  const bytes = imageBytes(command);
  if (!isPptxImageMimeType(command.mimeType)) throw new TypeError('PPTX picture MIME type is required');
  const raster = pptxPictureMeasurements(bytes, command.mimeType);
  if (!raster) throw new Error('PPTX picture data does not match a supported image');
  if (command.svgBase64 === undefined) return { bytes, mimeType: command.mimeType, dimensions: raster };
  if (command.mimeType !== 'image/png' || typeof command.svgBase64 !== 'string' || command.svgBase64.length > 16 * 1024 * 1024
    || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(command.svgBase64)) {
    throw new TypeError('A PPTX SVG graphic requires valid SVG bytes and a PNG fallback');
  }
  const svg = Buffer.from(command.svgBase64, 'base64');
  if (!isPptxSvg(svg)) throw new TypeError('PPTX graphic is not a valid SVG');
  return { bytes, svg, mimeType: command.mimeType, dimensions: pptxPictureMeasurements(svg, PPTX_SVG_MIME) ?? raster };
}

export function createPptxPictureMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, shape: Pick<PresentationDrawing, "id" | "bounds"> & {
  name: string; description?: string; crop?: Readonly<Record<string, number>>;
}, blip: OoxmlXmlElement) {
  const { id, name, bounds, description, crop } = shape;
  const p = profile.presentationml;
  const a = profile.drawingml;
  return ooxmlElement(ooxmlName('p', 'pic', p), [
    ...drawingNamespaces(profile), { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
  ], [
    ooxmlElement(ooxmlName('p', 'nvPicPr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: plain('id'), value: id },
        { name: plain('name'), value: name },
        ...(description ? [{ name: plain('descr'), value: description }] : []),
      ]),
      ooxmlElement(ooxmlName('p', 'cNvPicPr', p)),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    ooxmlElement(ooxmlName('p', 'blipFill', p), [], [
      blip,
      ...(crop ? [ooxmlElement(ooxmlName('a', 'srcRect', a), Object.entries(crop).map(([key, value]) =>
        ({ name: plain(key), value: pptxCropPercentage(value / 1000, a) })))] : []),
      ooxmlElement(ooxmlName('a', 'stretch', a), [], [ooxmlElement(ooxmlName('a', 'fillRect', a))]),
    ]),
    ooxmlElement(ooxmlName('p', 'spPr', p), [], [
      transformElement(bounds, profile),
      ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: plain('prst'), value: 'rect' }], [ooxmlElement(ooxmlName('a', 'avLst', a))]),
    ]),
  ]);
}

export function writePptxPictureSourceMarkup(blip: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'relationshipAttributes'>, embeddedId: string, vectorId?: string, existingSvg?: OoxmlXmlElement) {
  setOoxmlAttribute(blip, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
  setOoxmlAttribute(blip, ooxmlName('r', 'embed', profile.relationshipAttributes), embeddedId);
  if (!existingSvg) setOoxmlAttribute(blip, ooxmlName('r', 'link', profile.relationshipAttributes), undefined);
  if (!vectorId) return;
  if (existingSvg) {
    setOoxmlAttribute(existingSvg, ooxmlName('r', 'embed', profile.relationshipAttributes), vectorId);
    return;
  }
  const a = profile.drawingml;
  const extensions = firstChildInNamespace(blip, 'extLst', a) ?? ensureChild(blip, 'extLst', 'a', a);
  extensions.children.push(ooxmlElement(ooxmlName('a', 'ext', a), [
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: a },
    { name: plain('uri'), value: PPTX_SVG_EXTENSION_URI },
  ], [ooxmlElement(ooxmlName('asvg', 'svgBlip', OOXML_NAMESPACE.drawingSvg), [
    { name: ooxmlName('xmlns', 'asvg', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.drawingSvg },
    { name: ooxmlName('r', 'embed', profile.relationshipAttributes), value: vectorId },
  ])]));
}

export function removePptxPictureSources(blip: OoxmlXmlElement) {
  const oldIds = [relationshipAttributeValue(blip, 'embed'), relationshipAttributeValue(blip, 'link')];
  const extensions = firstChild(blip, 'extLst');
  for (const extension of elementChildren(extensions, 'ext')) {
    const staleSources = elementChildren(extension).filter(node =>
      node.name.localName === 'svgBlip' && node.name.namespaceUri === OOXML_NAMESPACE.drawingSvg
      || node.name.localName === 'imgProps' && node.name.namespaceUri === OOXML_NAMESPACE.drawing2010);
    for (const source of staleSources) {
      oldIds.push(...relationshipReferences(source));
      removeNode(extension, source);
    }
    if (staleSources.length && !elementChildren(extension).length) removeNode(extensions, extension);
  }
  return oldIds.filter((id): id is string => !!id);
}

/** Update only the active relationship bindings in a cloned AST or in its
 * materialized counterpart, retaining the original and alternate renditions. */
export function replacePptxPictureBlip(blip: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, edit: { kind?: string; preserveOriginal?: boolean; sources: readonly { relationshipId: string }[] }) {
  const [raster, vector] = edit.sources;
  if (!raster) throw new Error('Missing PPTX picture source');
  const retired: (string | undefined)[] = [];
  if (edit.preserveOriginal) {
    // Only the display rendition was recompressed. Keep the original
    // image relationship and the complete imgProps effect stack intact.
    retired.push(relationshipAttributeValue(blip, 'embed'));
    writePptxPictureSourceMarkup(blip, profile, raster.relationshipId);
  } else if (edit.kind === 'paintPicture') {
    const drawing = profile.drawingml;
    const svgExtension = elementChildrenInNamespace(firstChildInNamespace(blip, 'extLst', drawing), 'ext', drawing)
      .find(item => attribute(item, 'uri')?.replace(/[{}]/gu, '').toUpperCase() === PPTX_SVG_EXTENSION_URI.slice(1, -1));
    const svg = firstChildInNamespace(svgExtension, 'svgBlip', OOXML_NAMESPACE.drawingSvg);
    if (!svg || !vector) throw new Error('PPTX graphic must reference the current embedded SVG');
    retired.push(...[relationshipAttributeValue(blip, 'embed'), relationshipAttributeValue(svg, 'embed')].filter(Boolean));
    writePptxPictureSourceMarkup(blip, profile, raster.relationshipId, vector.relationshipId, svg);
  } else {
    retired.push(...removePptxPictureSources(blip));
    writePptxPictureSourceMarkup(blip, profile, raster.relationshipId, vector?.relationshipId);
  }
  return retired;
}
