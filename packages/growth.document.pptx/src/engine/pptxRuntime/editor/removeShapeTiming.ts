import type { PresentationSlide } from '../presentationTypes.js';
import type { OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, firstOoxmlElement, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { capturePptxTiming, pptxTimingNodeIds } from '../ast/timingModel.js';
import { pptxLocalReferenceId, pptxTimingNodeReference, pptxTimingTargetReference } from '../ast/timingReferences.js';

const timeLists = new Set(['tnLst', 'childTnLst', 'subTnLst']);
const conditionalLists = new Set(['stCondLst', 'endCondLst', 'prevCondLst', 'nextCondLst']);
const behaviorNodes = new Set(['anim', 'animClr', 'animEffect', 'animMotion', 'animRot', 'animScale', 'cmd', 'set']);

export function removePptxShapeTiming(slide: PresentationSlide, deleted: ReadonlySet<string>) {
  const before = slide.timing;
  if (!before) return;
  const namespace = before.name.namespaceUri;
  const removedShapes = new Set([...deleted].map(pptxLocalReferenceId));
  const removedTimeNodes = new Set();
  const timeIds = (node: OoxmlXmlNode | undefined) => new Set(pptxTimingNodeIds(node).map(pptxLocalReferenceId));
  let timing = before;
  for (;;) {
    const previous = timing;
    timing = prune(previous);
    if (previous === timing) break;
    const after = timeIds(timing);
    for (const id of timeIds(previous)) if (!after.has(id)) removedTimeNodes.add(id);
    if (!timing) break;
  }
  if (timing === before) return;
  const root = ooxmlElement(ooxmlName(slide.timingPrefix ?? 'p', 'sld', namespace),
    [...slide.timingAttributes ?? []], timing ? [timing] : []);
  const [effective] = processMarkupCompatibility({ kind:'document', children:[root] }, SUPPORTED_PPTX_NAMESPACES).children;
  const presentationTiming = firstOoxmlElement(effective!, namespace, 'timing');
  return capturePptxTiming(timing, presentationTiming);

  function prune(node: OoxmlXmlNode): any {
    if (node.kind !== 'element') return node;
    const name = node.name.namespaceUri === namespace ? node.name.localName : '';
    if (removedShapes.has(pptxTimingTargetReference(node, namespace))
      || removedTimeNodes.has(pptxTimingNodeReference(node, namespace))) return;

    const edited = node.children.map(prune);
    if (edited.every((child: unknown, i: number) => child === node.children[i])) return node;
    const next = { ...node, children:edited.filter(Boolean) };
    const child = (parent: any, key: string) => firstOoxmlElement(parent, namespace, key);
    const lost = (key: string) => child(node, key) && !child(next, key);
    const oldElements = childOoxmlElements(node);
    const noElements = childOoxmlElements(next).length === 0;

    // Preserve unrelated branches and end handles. A surviving start condition still
    // starts its own timing node. An empty targeted effect must never become a generic click.
    if (['cond', 'endSync'].includes(name) && edited.some((item: unknown) => !item)) return;
    if (name === 'spTgt' && lost('subSp')) return;
    if (name === 'tgtEl' && oldElements.length && noElements) return;
    if (conditionalLists.has(name) || timeLists.has(name) || name === 'bldLst' || name === 'timing') {
      return noElements ? undefined : next;
    }
    if (name === 'cTn' && (lost('stCondLst')
      || ((lost('childTnLst') || lost('subTnLst')) && !child(next, 'childTnLst') && !child(next, 'subTnLst')))) return;
    if (['cBhvr', 'cMediaNode'].includes(name) && (lost('tgtEl') || lost('cTn'))) return;
    if (['par', 'seq', 'excl'].includes(name) && lost('cTn')) return;
    if (behaviorNodes.has(name) && lost('cBhvr')) return;
    if (['audio', 'video'].includes(name) && lost('cMediaNode')) return;

    // An emptied AlternateContent branch inside the live timeline is invalid.
    const { namespaceUri, localName } = node.name;
    if (namespaceUri === OOXML_NAMESPACE.markupCompatibility
      && ['AlternateContent', 'Choice', 'Fallback'].includes(localName) && noElements) return;
    return next;
  }
}
