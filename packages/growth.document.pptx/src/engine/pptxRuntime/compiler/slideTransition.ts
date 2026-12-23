import type { PresentationSlide } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, findOoxmlElements, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { wrappedPptxTransition } from '../ast/transitionSource.js';
import { pptxTransitionSlots, pptxTransitionSoundReferences } from '../ast/transitionMarkup.js';
import { referencedPptxRelationshipIds, relativeTarget, slideEditContext } from '../presentation/editorXmlSupport.js';

const compatibility = OOXML_NAMESPACE.markupCompatibility;

function isAlternate(node: OoxmlXmlElement) {
  return node.kind === 'element' && node.name.namespaceUri === compatibility && node.name.localName === 'AlternateContent';
}

function removeTransitions(parent: OoxmlXmlElement, transitions: Set<unknown>, namespace: string) {
  parent.children = parent.children.filter(node => {
    if (transitions.has(node)) return false;
    if (!isAlternate(node as OoxmlXmlElement)) return true;
    const onlyBranches = (node as OoxmlXmlElement).children.filter(child => child.kind === 'element');
    const hadTransition = onlyBranches.some((branch) => pptxTransitionSlots(branch, namespace).length > 0);
    for (const branch of onlyBranches) removeTransitions(branch, transitions, namespace);
    return !hadTransition || onlyBranches.some((branch) => branch.children.some(child => child.kind === 'element'));
  });
}

function bindScope(node: OoxmlXmlElement, scope: any[], target: OoxmlXmlElement) {
  for (const { name, value } of scope) {
    if (node.attributes.some(attr => attr.name.qualifiedName === name.qualifiedName)) continue;
    if (target.attributes.some(attr => attr.name.qualifiedName === name.qualifiedName && attr.value === value)) continue;
    node.attributes.push({ name: { ...name }, value });
  }
}

function planAudioRelationships(context: Record<string, any>, containers: any[], markup: Record<string, any>) {
  const relationships = new Map(context.slide.relationships.map((item: Record<string, any>) => [item.id, item]));
  const authored = new Map(markup.relationships.map((item: Record<string, any>) => [item.id, item]));
  const assigned = new Map();
  const upsert = [];
  let suffix = 1;
  for (const reference of pptxTransitionSoundReferences({ children: containers } as OoxmlXmlElement)) {
    const originalId = reference.value;
    const source = authored.get(originalId) as Record<string, any>;
    if (!source) continue;
    if (!assigned.has(originalId)) {
      let id = originalId;
      const existing = relationships.get(id) as Record<string, any>;
      const same = existing?.type === source.type && existing?.targetMode === source.targetMode
        && (source.targetMode === 'External' ? existing.target === source.target : existing.resolvedTarget === source.resolvedTarget);
      if (existing && !same) do { id = 'rIdMokrewTransition' + suffix++ } while (relationships.has(id));
      assigned.set(originalId, id);
      if (!same) {
        const relationship = {
          id, type: source.type, targetMode: source.targetMode,
          target: source.targetMode === 'Internal' ? relativeTarget(context.slide.partPath, source.resolvedTarget) : source.target,
        };
        relationships.set(id, relationship);
        upsert.push(relationship);
      }
    }
    reference.value = assigned.get(originalId);
  }
  return upsert;
}

/** Write the current AST's transition syntax and its branch-specific sound relationships. */
export function writePptxSlideTransition(entries: Map<string, Uint8Array>, slide: PresentationSlide, retiredParts: Set<string>) {
  const context = slideEditContext(entries, slide.id);
  const root = context.slideRoot;
  const namespace = root.name.namespaceUri;
  const markup = slide.transitionMarkup;
  const wrapped = wrappedPptxTransition(root as Parameters<typeof wrappedPptxTransition>[0]);
  const slots = wrapped ? [wrapped] : pptxTransitionSlots(root, namespace);
  const originalAudioIds = new Set(pptxTransitionSoundReferences({ children: slots.map(({ node }: Record<string, any>) => node) } as OoxmlXmlElement).map(attr => attr.value));
  const containers = markup.containers.map(cloneOoxmlNode);
  for (const container of containers) bindScope(container, markup.scope, root);
  const upsert = planAudioRelationships(context, containers, markup);
  if (wrapped) {
    // Keep wrappers, their siblings and all unselected branches at their original locations.
    const { parent, node } = wrapped;
    parent.children.splice(parent.children.indexOf(node), 1, ...containers);
  } else {
    const shallowPosition = root.children.findIndex(node => node.kind === 'element' && (
      node.name.namespaceUri === namespace && ['transition', 'timing', 'extLst'].includes(node.name.localName)
      || isAlternate(node) && (pptxTransitionSlots({ children: [node] } as OoxmlXmlElement, namespace).length > 0
        || findOoxmlElements(node, namespace, 'timing').length > 0)));
    const previousChildren = root.children.slice(0, shallowPosition < 0 ? root.children.length : shallowPosition);
    removeTransitions(root, new Set(slots.map(({ node }: Record<string, any>) => node)), namespace);
    const position = previousChildren.filter(node => root.children.includes(node)).length;
    root.children.splice(position, 0, ...containers);
  }
  const referenced = referencedPptxRelationshipIds(root);
  const obsolete = context.slide.relationships.filter((relation: Record<string, any>) => originalAudioIds.has(relation.id)
    && !referenced.has(relation.id) && relation.type.endsWith('/audio'));
  for (const relation of obsolete) if (relation.targetMode === 'Internal' && relation.resolvedTarget) retiredParts.add(relation.resolvedTarget);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (upsert.length || obsolete.length) {
    updateOoxmlRelationships(entries, context.slide.partPath, { upsert, removeIds: obsolete.map(({ id }: { id: string }) => id) });
  }
}
