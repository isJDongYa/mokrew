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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type NativeElement = OoxmlXmlElement | undefined;

const presentationShapeTargets = new Set(['spTgt', 'subSp', 'inkTgt', 'bldP', 'bldDgm', 'bldGraphic', 'bldOleChart']);

/** Resolve slide-local IDs independently of prefix spelling or integer lexical forms. */
export function pptxLocalReferenceId(value: string | undefined): string | undefined {
  return value && /^\d+$/u.test(value) ? value.replace(/^0+(?=\d)/u, '') : value;
}

export function pptxTimingTargetReference(element: NativeElement, presentationNamespace: string): string | undefined {
  if (!element) return;
  const { namespaceUri, localName } = element.name;
  if (namespaceUri === presentationNamespace && presentationShapeTargets.has(localName)
    || namespaceUri === OOXML_NAMESPACE.powerpoint2010 && localName === 'bmkTgt') {
    return pptxLocalReferenceId(getOoxmlAttribute(element, undefined, 'spid'));
  }
  return undefined;
}

export function pptxTimingNodeReference(element: NativeElement, presentationNamespace: string): string | undefined {
  if (element?.name.namespaceUri === presentationNamespace && element.name.localName === 'tn') {
    return pptxLocalReferenceId(getOoxmlAttribute(element, undefined, 'val'));
  }
  return undefined;
}

function buildKey(shape: string, group: string) {
  return pptxLocalReferenceId(shape) + ':' + pptxLocalReferenceId(group);
}

export function paragraphBuilds(timing: NativeElement) {
  const builds = new Map<string, NativeElement>();
  const list = timing && firstOoxmlElement(timing, timing.name.namespaceUri, 'bldLst');
  for (const entry of list && timing ? childOoxmlElements(list, timing.name.namespaceUri, 'bldP') : []) {
    const shape = getOoxmlAttribute(entry, '', 'spid');
    const group = getOoxmlAttribute(entry, '', 'grpId');
    if (shape === undefined || group === undefined) continue;
    const key = buildKey(shape, group);
    builds.set(key, builds.has(key) ? undefined : entry);
  }
  return (shape: string, group?: string) => group === undefined ? undefined : builds.get(buildKey(shape, group));
}
