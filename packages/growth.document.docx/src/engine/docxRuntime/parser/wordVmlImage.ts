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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE as ns, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { internalDocxTarget } from '../opc/internalTarget.js';

type Link = {type: string; target: string; targetMode?: string};
type Context = {
  pkg: {hasPart(path:string):boolean; partTypes?:ReadonlyMap<string,string>};
  partDiagnostics?: import('./model.js').WordDiagnostic[];
};

type Element = OoxmlXmlElement | undefined;
function imageRelationship(element: Element) {
  return getOoxmlAttribute(element, ns.relationshipAttributes, 'id')
    ?? getOoxmlAttribute(element, ns.strictRelationshipAttributes, 'id')
    ?? getOoxmlAttribute(element, ns.officeVml, 'relid');
}

function alternateImage(element: Element) {
  if (element?.name.namespaceUri !== ns.vml || element.name.localName !== 'imagedata') return;
  return getOoxmlAttribute(element, ns.relationshipAttributes, 'pict')
    ?? getOoxmlAttribute(element, ns.strictRelationshipAttributes, 'pict');
}

// Empty image metadata does not turn a filled vector into a picture.
// Retain actual references, even invalid ones, for the image diagnostics.
export function vmlImageReference(element: Element) {
  return imageRelationship(element) !== undefined || alternateImage(element) !== undefined
    || !!getOoxmlAttribute(element, '', 'src');
}

// o:relid is the older spelling of the local image relationship. Never
// resolve an unrelated Office-valued attribute as a relationship, or use
// the document's .rels for a reference authored in a header/footer.
export function wordVmlImage(element: Element, links: ReadonlyMap<string, Link>,
  context: Context, part: string, role: string) {
  if (!element) return;
  const primary = imageRelationship(element);
  const displayed = primary === undefined ? undefined : resolveImage(primary, links, context, part, role);
  if (displayed) return displayed;
  const alternate = alternateImage(element);
  if (alternate !== undefined && alternate !== primary) return resolveImage(alternate, links, context, part, role);
  return undefined;
}

function resolveImage(id: string, links: ReadonlyMap<string, Link>, context: Context, part: string, role: string) {
  const fail = (code: string) => {
    context.partDiagnostics?.push({code, part, id, role});
    return undefined;
  };
  const link = links.get(id);
  if (!link) return fail('vml-image-missing-relationship');
  if (link.type !== ns.relationshipAttributes + '/image' && link.type !== ns.strictRelationshipAttributes + '/image')
    return fail('vml-image-relationship-type');
  const path = internalDocxTarget(link);
  if (!path) return fail('vml-image-external');
  if (!context.pkg.hasPart(path)) return fail('vml-image-missing-part');
  if (context.pkg.partTypes && !context.pkg.partTypes.get(path)?.startsWith('image/'))
    return fail('vml-image-content-type');
  return {id, path};
}
