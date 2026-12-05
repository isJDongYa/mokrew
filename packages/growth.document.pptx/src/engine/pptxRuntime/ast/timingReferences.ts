import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type NativeElement = Parameters<typeof getOoxmlAttribute>[0];

const presentationShapeTargets = new Set(['spTgt', 'subSp', 'inkTgt', 'bldP', 'bldDgm', 'bldGraphic', 'bldOleChart']);

/** Resolve slide-local IDs independently of prefix spelling or integer lexical forms. */
export function pptxLocalReferenceId(value: string | undefined): string | undefined {
  return value && /^\d+$/u.test(value) ? value.replace(/^0+(?=\d)/u, '') : value;
}

export function pptxTimingTargetReference(element: NativeElement, presentationNamespace: string): string | undefined {
  const { namespaceUri, localName } = element.name;
  if (namespaceUri === presentationNamespace && presentationShapeTargets.has(localName)
    || namespaceUri === OOXML_NAMESPACE.powerpoint2010 && localName === 'bmkTgt') {
    return pptxLocalReferenceId(getOoxmlAttribute(element, undefined, 'spid'));
  }
}

export function pptxTimingNodeReference(element: NativeElement, presentationNamespace: string): string | undefined {
  if (element.name.namespaceUri === presentationNamespace && element.name.localName === 'tn') {
    return pptxLocalReferenceId(getOoxmlAttribute(element, undefined, 'val'));
  }
}
