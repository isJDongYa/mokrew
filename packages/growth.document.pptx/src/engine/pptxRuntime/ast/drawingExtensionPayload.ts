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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { decorativeExtensionUri } from '../presentation/decorativeObjects.js';
import { drawingModificationMarker } from '../presentation/drawingModificationId.js';
import { pictureExtension } from '../presentation/pictureResources.js';
import { MEDIA_EXTENSION_URI, MEDIA_NARRATION_URI, PPTX_MEDIA_TRACK_EXTENSION } from '../presentation/editorConstants.js';
import { drawingExtensionRule } from './drawingExtensions.js';
import { drawingDesignSites } from './designMetadata.js';
import { drawingPartSites } from './drawingContent.js';

type Element = { name: { namespaceUri: string; localName: string } };
const drawing = new Set<string>([ns.drawingml, ns.strictDrawingml]);
const presentation = new Set<string>([ns.presentationml, ns.strictPresentationml]);

// The captions list uses the media namespace but its extension slot uses
// the presentation namespace. Resolve the exact elements used by the reader.
export function mediaExtensionSites(picture: Element) {
  const p = picture.name.namespaceUri;
  const first = (parent: Element | undefined, namespace: string, name: string) =>
    parent && childOoxmlElements(parent, namespace, name)[0];
  const named = (host: Element | undefined, uri: string, namespace: string, name: string) => {
    const list = host && first(host, host.name.namespaceUri, 'extLst');
    const slot = list && childOoxmlElements(list, p, 'ext').find((item: Element) =>
      getOoxmlAttribute(item, '', 'uri')?.toUpperCase() === uri);
    return first(slot, namespace, name);
  };
  const nonVisual = first(first(picture, p, 'nvPicPr'), p, 'nvPr');
  const media = named(nonVisual, MEDIA_EXTENSION_URI, ns.powerpoint2010, 'media');
  return { nonVisual, media,
    narration: named(nonVisual, MEDIA_NARRATION_URI, ns.powerpoint2012, 'isNarration'),
    tracks: named(media, PPTX_MEDIA_TRACK_EXTENSION, ns.powerpoint2017MediaTracks, 'tracksInfo') };
}

// Namespace support alone gives no ownership of an extension payload.
// The reader must recognize its host, slot and element together.
function registered(shape: Element, host: Element, list: Element, slot: Element, child: Element) {
  const uri = getOoxmlAttribute(slot, '', 'uri')?.toUpperCase();
  const type = list.name.namespaceUri;
  if (!uri) return false;
  const { namespaceUri: nsUri, localName: name } = child.name;
  const leaf = !childOoxmlElements(child).length;
  const target = host.name.localName;
  if (shape.name.localName === 'pic' && (target === 'nvPr' || target === 'media')) {
    const { media, narration, tracks } = mediaExtensionSites(shape);
    if (child === media || child === tracks || child === narration && leaf) return true;
  }
  if (slot.name.namespaceUri !== type) return false;
  if (drawing.has(type)) {
    if (target === 'grpSp' && name === 'isCanvas' && leaf) {
      const graphic = childOoxmlElements(shape, type, 'graphic')[0];
      const data = graphic && childOoxmlElements(graphic, type, 'graphicData')[0];
      return !!data && drawingPartSites(data as Parameters<typeof drawingPartSites>[0]).some(site => site.remove === slot);
    }
    if (host.name.namespaceUri === type && target === 'blip') {
      if (name === 'imgProps') return pictureExtension(host, 'photo') === child;
      if (name === 'svgBlip' || name === 'useLocalDpi') return leaf && pictureExtension(host, name === 'svgBlip' ? 'svg' : 'dpi') === child;
    }
    if (!presentation.has(host.name.namespaceUri) && !drawing.has(host.name.namespaceUri)
      && host.name.namespaceUri !== ns.picture && host.name.namespaceUri !== ns.strictPicture) return false;
    if (target === 'cNvPr') {
      if (name === 'decorative') return leaf && uri === decorativeExtensionUri && nsUri === ns.drawingDecorative;
      if (nsUri === ns.drawingLegacyCompatibility && name === 'legacyDrawing')
        return leaf && !!drawingExtensionRule(target, uri, { localName: 'compatExt', namespaceUri: ns.drawing2010 });
    }
    return !!drawingExtensionRule(target, uri, child.name);
  }
  if (presentation.has(type) && host.name.namespaceUri === type && target === 'nvPr') {
    if (name === 'modId') return leaf && drawingModificationMarker(shape)?.node === child;
    if (name === 'designElem') {
      const sites = drawingDesignSites(shape);
      return leaf && !sites.ambiguous && sites.element === child;
    }
  }
  return false;
}

export function* unregisteredDrawingPayloads<T extends Element>(shape: T, host: T, list: T): Iterable<T, void, void> {
  for (const slot of childOoxmlElements(list)) {
    if (slot.name.localName !== 'ext') { yield slot as T & typeof slot; continue; }
    for (const child of childOoxmlElements(slot))
      if (!registered(shape, host, list, slot, child)) yield child as T & typeof child;
  }
}
