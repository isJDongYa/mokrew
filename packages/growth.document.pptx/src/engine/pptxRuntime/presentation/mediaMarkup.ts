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
import type { PresentationDrawing, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { MEDIA_EXTENSION_URI, PPTX_MEDIA_TRACK_EXTENSION } from './editorConstants.js';
import { attribute, elementChildrenInNamespace, ensureChild, firstChild, firstChildInNamespace, transformElement } from './editorXmlSupport.js';

export function createPptxMediaPicture(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, shape: Pick<PresentationDrawing, 'id' | 'bounds' | 'name' | 'description' | 'type' | 'relationshipId'>) {
  const p = profile.presentationml;
  const a = profile.drawingml;
  if (!shape.relationshipId) throw new Error('PPTX media source relationship is missing');
  return ooxmlElement(ooxmlName('p', 'pic', p), [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: p },
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: a },
    { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
  ], [
    ooxmlElement(ooxmlName('p', 'nvPicPr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: ooxmlName('', 'id', ''), value: shape.id },
        { name: ooxmlName('', 'name', ''), value: shape.name ?? '' },
        ...(shape.description ? [{ name: ooxmlName('', 'descr', ''), value: shape.description }] : []),
      ]),
      ooxmlElement(ooxmlName('p', 'cNvPicPr', p), [], [
        ooxmlElement(ooxmlName('a', 'picLocks', a), [{ name: ooxmlName('', 'noChangeAspect', ''), value: '1' }]),
      ]),
      ooxmlElement(ooxmlName('p', 'nvPr', p), [], [
        ooxmlElement(ooxmlName('a', shape.type === 'audio' ? 'audioFile' : 'videoFile', a), [
          { name: ooxmlName('r', 'link', profile.relationshipAttributes), value: shape.relationshipId },
        ]),
      ]),
    ]),
    ooxmlElement(ooxmlName('p', 'blipFill', p), [], [
      ooxmlElement(ooxmlName('a', 'blip', a)),
      ooxmlElement(ooxmlName('a', 'stretch', a), [], [ooxmlElement(ooxmlName('a', 'fillRect', a))]),
    ]),
    ooxmlElement(ooxmlName('p', 'spPr', p), [], [
      transformElement(shape.bounds, profile),
      ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: ooxmlName('', 'prst', ''), value: 'rect' }], [ooxmlElement(ooxmlName('a', 'avLst', a))]),
    ]),
  ]);
}

export function createPptxMediaExtension(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, picture: OoxmlXmlElement, relationshipId: string, external: boolean) {
  const nonVisual = firstChild(firstChild(picture, 'nvPicPr'), 'nvPr');
  if (!nonVisual) throw new Error('PPTX media shape has no non-visual properties');
  const prefix = picture.name.prefix;
  const extensionList = ensureChild(nonVisual, 'extLst', prefix, profile.presentationml);
  const media = ooxmlElement(ooxmlName('p14', 'media', OOXML_NAMESPACE.powerpoint2010), [
    { name: ooxmlName('xmlns', 'p14', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.powerpoint2010 },
    { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
    { name: ooxmlName('r', external ? 'link' : 'embed', profile.relationshipAttributes), value: relationshipId },
  ]);
  extensionList.children.push(ooxmlElement(ooxmlName(prefix, 'ext', profile.presentationml), [
    { name: ooxmlName('', 'uri', ''), value: MEDIA_EXTENSION_URI },
  ], [media]));
  return media;
}

export function appendPptxCaptionMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, picture: OoxmlXmlElement, media: OoxmlXmlElement, caption: { id: string; label: string; language?: string; relationshipId: string }) {
  const ns = OOXML_NAMESPACE.powerpoint2017MediaTracks;
  const extList = ensureChild(media, 'extLst', media.name.prefix, OOXML_NAMESPACE.powerpoint2010);
  const ext = elementChildrenInNamespace(extList, 'ext', profile.presentationml)
    .find(node => attribute(node, 'uri') === PPTX_MEDIA_TRACK_EXTENSION)
    ?? append(extList, ooxmlElement(ooxmlName(picture.name.prefix, 'ext', profile.presentationml), [
      { name: ooxmlName('', 'uri', ''), value: PPTX_MEDIA_TRACK_EXTENSION },
    ]));
  const tracks = firstChildInNamespace(ext, 'tracksInfo', ns)
    ?? append(ext, ooxmlElement(ooxmlName('p173', 'tracksInfo', ns), [
      { name: ooxmlName('xmlns', 'p173', OOXML_NAMESPACE.xmlns), value: ns },
      { name: ooxmlName('', 'displayLoc', ''), value: 'media' },
    ]));
  const list = firstChildInNamespace(tracks, 'trackLst', ns)
    ?? append(tracks, ooxmlElement(ooxmlName(tracks.name.prefix, 'trackLst', ns)));
  list.children.push(ooxmlElement(ooxmlName(tracks.name.prefix, 'track', ns), [
    { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
    { name: ooxmlName('', 'id', ''), value: caption.id },
    { name: ooxmlName('', 'label', ''), value: caption.label },
    ...(caption.language ? [{ name: ooxmlName('', 'lang', ''), value: caption.language }] : []),
    { name: ooxmlName('r', 'embed', profile.relationshipAttributes), value: caption.relationshipId },
  ]));
}

function append(container: OoxmlXmlElement, child: OoxmlXmlElement) {
  container.children.push(child);
  return child;
}
