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
import { omitUndefined, isList } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlPackageRelationship, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { childOoxmlElements, cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { freezePptxTiming } from '../ast/timingModel.js';
import {
  emptyPptxTransitionMarkup, pptxTransitionSlots, pptxTransitionSoundReferences, projectPptxTransitionMarkup,
} from '../ast/transitionMarkup.js';
import { pptxStartTransitionSoundElement, pptxStopTransitionSoundElement } from '../presentation/editorTextTransition.js';
import { audioBytes } from '../presentation/editorSlideLifecycle.js';
import { allocatePart, insertBeforeNamedChildren, nonemptyString, relativeTarget, requiredBoolean } from '../presentation/editorXmlSupport.js';

export function editPptxTransitionSound(ast: PresentationSnapshot, command: PresentationEdit) {
  const { slides } = ast.presentation;
  const slide = slides.find(({ id }: { id: string }) => id === command.slideId);
  if (!slide) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const { action } = command;
  if (action !== null && (!action || typeof action !== 'object' || isList(action))) {
    throw new TypeError('PPTX transition sound action must be an object or null');
  }
  const previous = slide.transitionMarkup ?? emptyPptxTransitionMarkup(ast, slide);
  const containers = previous.containers.map(cloneOoxmlNode);
  const namespace = previous.rootName.namespaceUri;
  const slots: { node: OoxmlXmlElement }[] = pptxTransitionSlots({ children: containers }, namespace);
  const sounds = slots.map(({ node }) => childOoxmlElements(node, namespace, 'sndAc')[0]);
  if (action === null && !sounds.some(Boolean)) return undefined;
  if (action?.kind === 'stop' && sounds.length && sounds.every(sound => sound && childOoxmlElements(sound, namespace, 'endSnd').length)) {
    return undefined;
  }

  let replacement: OoxmlXmlElement | undefined;
  let asset: Readonly<{ partPath: string; dataBase64: string; mimeType: "audio/wav" }> | undefined;
  let relationships: OoxmlPackageRelationship[] = [];
  if (action?.kind === 'start') {
    ({ asset, relationships, replacement } = startSound(ast, slide, previous, action));
  } else if (action?.kind === 'stop') {
    replacement = pptxStopTransitionSoundElement({ presentationml: namespace });
  } else if (action !== null) {
    throw new TypeError(`Unsupported PPTX transition sound action: ${action.kind}`);
  }
  if (!slots.length) {
    const node = ooxmlElement(ooxmlName(previous.rootName.prefix, 'transition', namespace));
    containers.push(node);
    slots.push({ node });
  }
  for (const [index, { node }] of slots.entries()) {
    const sound = sounds[index];
    if (sound) node.children.splice(node.children.indexOf(sound), 1);
    if (replacement) insertBeforeNamedChildren(node, cloneOoxmlNode(replacement), ['extLst']);
  }
  const references = new Set(pptxTransitionSoundReferences({ children: containers }).map(({ value }) => value));
  const preserved = previous.relationships.filter(({ id }: { id: string }) => references.has(id));
  const markup = Object.freeze({
    ...previous,
    containers: Object.freeze(containers.map(freezePptxTiming)),
    relationships: Object.freeze([...preserved, ...relationships]),
    occupiedRelationshipIds: Object.freeze([...new Set([...previous.occupiedRelationshipIds, ...relationships.map(({ id }) => id)])]),
  });
  const projection = projectPptxTransitionMarkup(markup);
  const nodeId = `pptx:slide:${slide.id}`;
  const markDirty = (meta: ReturnType<typeof createNodeMeta>) => createNodeMeta({ ...meta, dirtyState: meta.dirtyState === 'created' ? 'created' : 'modified' });
  const meta = markDirty(ast.meta);
  const changed = Object.freeze(omitUndefined({ ...slide, transitionFallback: undefined, ...projection,
    transitionMarkup: markup, meta: markDirty(slide.meta) }));
  const nextAst = Object.freeze({
    ...ast, meta,
    presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides.map((item: PresentationSlide) => item === slide ? changed : item)) }),
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    dirtyFields: Object.freeze({
      ...ast.dirtyFields,
      [nodeId]: Object.freeze([...new Set([...(ast.dirtyFields[nodeId] ?? []), 'transition'])]),
    }),
    ...(asset ? {
      transitionSoundAssets: Object.freeze({ ...ast.transitionSoundAssets, [asset.partPath]: asset }),
      resourcePaths: Object.freeze([...ast.resourcePaths, asset.partPath].sort()),
      resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, [asset.partPath]: asset.mimeType }),
    } : {}),
  });
  return Object.freeze({
    ast: nextAst,
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property: 'transitionSound',
      before: soundProjection(slide), after: soundProjection(changed) })]),
    reportChangedParts: true,
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

function startSound(ast: PresentationSnapshot, slide: PresentationSlide, markup: import('../ast/transitionMarkup.js').TransitionMarkup, action: NonNullable<PresentationEdit['action']>) {
  if (action.mimeType !== 'audio/wav') throw new TypeError('PPTX transition sounds must be WAV files');
  const name = nonemptyString(action.name, 'transition sound name');
  audioBytes(action);
  if (!action.dataBase64) throw new TypeError("PPTX transition sound payload is missing");
  const loop = action.loop === undefined ? false : requiredBoolean(action.loop, 'transition sound loop');
  const directory = posix.join(posix.dirname(ast.presentation.partPath), 'media');
  const usedParts = new Set<string>([...ast.source.parts.map((part) => part.partPath), ...ast.resourcePaths]);
  const partPath = allocatePart(usedParts, directory, 'mokrewTransitionSound', '.wav');
  const existingIds = new Set([
    ...ast.source.relationshipSets.flatMap((set) => set.relationships.map(({ id }: { id: string }) => id)),
    ...markup.relationships.map(({ id }: { id: string }) => id),
  ]);
  let number = 1;
  while (existingIds.has(`rIdMokrewTransitionSound${number}`)) number += 1;
  const id = `rIdMokrewTransitionSound${number}`;
  const relationshipAttributes = ast.source.conformance === 'strict'
    ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
  return {
    asset: Object.freeze({ partPath, dataBase64: action.dataBase64, mimeType: action.mimeType }),
    relationships: [Object.freeze({ id, type: `${relationshipAttributes}/audio`, targetMode: 'Internal',
      resolvedTarget: partPath, target: relativeTarget(slide.partPath, partPath) })],
    replacement: pptxStartTransitionSoundElement({
      presentationml: markup.rootName.namespaceUri, relationshipAttributes,
    }, id, loop, name),
  };
}

function soundProjection(slide: PresentationSlide) {
  return slide.transition?.sound ?? (slide.transition?.stopSound ? Object.freeze({ kind: 'stop' }) : undefined);
}
