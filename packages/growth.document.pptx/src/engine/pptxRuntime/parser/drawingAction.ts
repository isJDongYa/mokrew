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
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { getMimeTypeByPartPath } from '@mokrew/document/opc/projection/pathUtils';
import { PPTX_DRAWING_ACTION_DEFAULTS, readPptxActionSetting } from '../ast/drawingAction.js';
import type { PptxDrawingAction } from '../ast/drawingAction.js';

type Syntax = OoxmlXmlElement | undefined;
type Relationship = Readonly<{
  type: string;
  target: string;
  targetMode: 'Internal' | 'External';
  resolvedTarget?: string;
  // Bound by the editor for a live page that has no package part yet.
  targetSlideId?: string;
}>;
type ActionContext = {
  relationshipMap?: ReadonlyMap<string, Relationship>;
  entries?: ReadonlyMap<string, Uint8Array>;
  packageModel?: { contentTypes: Parameters<typeof ooxmlContentTypeForPart>[0] };
  addResource?: (partPath: string, mimeType?: string) => string | undefined;
};

export function parsePptxDrawingAction(node: Syntax, context: ActionContext = {}): PptxDrawingAction | undefined {
  const namespace = node?.name?.namespaceUri;
  if (namespace !== OOXML_NAMESPACE.drawingml && namespace !== OOXML_NAMESPACE.strictDrawingml) return undefined;
  const relationships = namespace === OOXML_NAMESPACE.strictDrawingml ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
  const relationshipId: string | undefined = getOoxmlAttribute(node, relationships, 'id');
  const relation = relationshipId ? context.relationshipMap?.get(relationshipId) : undefined;
  const rawAction: string | undefined = getOoxmlAttribute(node, '', 'action');
  const actionSetting = readPptxActionSetting(rawAction);
  const external = !actionSetting && relation?.type === relationships + '/hyperlink' && relation.targetMode === 'External';
  const slide = actionSetting?.kind === 'slide' && relation?.type === relationships + '/slide' && relation.targetMode === 'Internal'
    && relation.resolvedTarget && (relation.targetSlideId !== undefined || !context.entries || context.entries.has(relation.resolvedTarget));
  const relative = actionSetting?.kind === 'relative';
  const kind = external ? 'external' : slide ? 'slide' : relative ? 'relative'
    : actionSetting && !['slide', 'unknown'].includes(actionSetting.kind) ? 'native' : 'unresolved';
  const sound = node && childOoxmlElements(node, namespace, 'snd')[0];
  return Object.freeze({
    kind,
    ...(external ? { target: relation.target } : slide ? { target: relation.resolvedTarget } : {}),
    ...(slide && relation.targetSlideId ? { targetSlideId: relation.targetSlideId } : {}),
    ...(kind === 'unresolved' && actionSetting?.kind === 'slide' ? { requiresRebind: true as const } : {}),
    ...(relative ? { jump: actionSetting.jump } : {}),
    ...(rawAction !== undefined ? { rawAction } : {}),
    ...(actionSetting ? { actionSetting } : {}),
    ...stringAttributes(node),
    history: booleanAttribute(node, 'history', PPTX_DRAWING_ACTION_DEFAULTS.history),
    highlightClick: booleanAttribute(node, 'highlightClick', PPTX_DRAWING_ACTION_DEFAULTS.highlightClick),
    endSound: booleanAttribute(node, 'endSnd', PPTX_DRAWING_ACTION_DEFAULTS.endSound),
    ...(relationshipId !== undefined ? { relationshipId } : {}),
    ...(relation ? { relationshipType: relation.type, relationshipTargetMode: relation.targetMode } : {}),
    ...(relation && !slide && !external ? { relationshipTarget: relation.target } : {}),
    ...(sound ? { sound: readSound(sound, relationships, context) } : {}),
  });
}

function stringAttributes(node: Syntax): { tooltip?: string; targetFrame?: string; invalidUrl?: string } {
  const tooltip: string | undefined = getOoxmlAttribute(node, '', 'tooltip');
  const targetFrame: string | undefined = getOoxmlAttribute(node, '', 'tgtFrame');
  const invalidUrl: string | undefined = getOoxmlAttribute(node, '', 'invalidUrl');
  return {
    ...(tooltip !== undefined ? { tooltip } : {}),
    ...(targetFrame !== undefined ? { targetFrame } : {}),
    ...(invalidUrl !== undefined ? { invalidUrl } : {}),
  };
}

function booleanAttribute(node: Syntax, name: string, fallback: boolean): boolean {
  const value: string | undefined = getOoxmlAttribute(node, '', name)?.trim();
  return value === '1' || value === 'true' ? true : value === '0' || value === 'false' ? false : fallback;
}

function readSound(node: Syntax, relationshipNamespace: string, context: ActionContext): NonNullable<PptxDrawingAction['sound']> {
  const relationshipId: string | undefined = getOoxmlAttribute(node, relationshipNamespace, 'embed');
  const name: string | undefined = getOoxmlAttribute(node, '', 'name');
  const relation = relationshipId ? context.relationshipMap?.get(relationshipId) : undefined;
  const partPath = relation?.type === relationshipNamespace + '/audio' && relation.targetMode === 'Internal'
    && relation.resolvedTarget && (!context.entries || context.entries.has(relation.resolvedTarget)) ? relation.resolvedTarget : undefined;
  const mimeType = partPath && ((context.packageModel && ooxmlContentTypeForPart(context.packageModel.contentTypes, partPath))
    ?? getMimeTypeByPartPath(partPath));
  const resourceId = partPath && (mimeType === 'audio/wav' || mimeType === 'audio/x-wav') ? context.addResource?.(partPath, mimeType) : undefined;
  return Object.freeze({
    ...(relationshipId !== undefined ? { relationshipId } : {}),
    ...(name !== undefined ? { name } : {}),
    builtIn: booleanAttribute(node, 'builtIn', false),
    ...(partPath ? { partPath } : {}),
    ...(mimeType ? { mimeType } : {}),
    ...(resourceId ? { resourceId } : {}),
  });
}
