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
import { isList } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlQualifiedName, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

const SHAPE_NAMES = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp']);

export function groupTopLevelPptxShapes({ slideRoot, shapeTree, shapes, profile, command, allocateShapeId }: {
    slideRoot: OoxmlXmlElement; shapeTree: OoxmlXmlElement; shapes: readonly OoxmlXmlElement[];
    profile: Pick<PresentationNamespaces, 'presentationml' | 'drawingml'>;
    command: PresentationEdit; allocateShapeId: (root: OoxmlXmlElement) => string;
}) {
    if (!isList(command.shapeIds) || command.shapeIds.length < 2) {
        throw new TypeError('PPTX grouping requires at least two shape identities');
    }
    const requested = command.shapeIds.map((shapeId: string) => validatedId(shapeId, 'shapeId'));
    if (new Set(requested).size !== requested.length) {
        throw new TypeError('PPTX grouping shape identities must be unique');
    }
    const selected = shapes.filter((shape) => requested.includes(shapeIdentity(shape)));
    if (selected.length !== requested.length) {
        throw new Error('PPTX grouping requires every shape to be a top-level slide object');
    }
    const bounds = selected.map(shapeTransformBounds);
    const x = Math.min(...bounds.map((value) => value.x));
    const y = Math.min(...bounds.map((value) => value.y));
    const right = Math.max(...bounds.map((value) => value.x + value.width));
    const bottom = Math.max(...bounds.map((value) => value.y + value.height));
    const width = Math.max(1, right - x);
    const height = Math.max(1, bottom - y);
    const groupId = allocateShapeId(slideRoot);
    const p = profile.presentationml;
    const a = profile.drawingml;
    const transform = ooxmlElement(ooxmlName('a', 'xfrm', a), [], [
        ooxmlElement(ooxmlName('a', 'off', a), coordinateAttributes(x, y)),
        ooxmlElement(ooxmlName('a', 'ext', a), extentAttributes(width, height)),
        ooxmlElement(ooxmlName('a', 'chOff', a), coordinateAttributes(x, y)),
        ooxmlElement(ooxmlName('a', 'chExt', a), extentAttributes(width, height)),
    ]);
    const group = ooxmlElement(ooxmlName('p', 'grpSp', p), [
        { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: p },
        { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: a },
    ], [
        ooxmlElement(ooxmlName('p', 'nvGrpSpPr', p), [], [
            ooxmlElement(ooxmlName('p', 'cNvPr', p), [
                { name: ooxmlName('', 'id', ''), value: groupId },
                { name: ooxmlName('', 'name', ''), value: command.name === undefined ? `Group ${groupId}` : nonemptyString(command.name, 'name') },
            ]),
            ooxmlElement(ooxmlName('p', 'cNvGrpSpPr', p)),
            ooxmlElement(ooxmlName('p', 'nvPr', p)),
        ]),
        ooxmlElement(ooxmlName('p', 'grpSpPr', p), [], [transform]),
        ...selected,
    ]);
    const highestSelectedIndex = Math.max(...selected.map((shape) => shapes.indexOf(shape)));
    const successor = shapes.slice(highestSelectedIndex + 1).find((shape) => !selected.includes(shape));
    for (const shape of selected) removeNode(shapeTree, shape);
    if (successor) shapeTree.children.splice(shapeTree.children.indexOf(successor), 0, group);
    else {
        const extensionIndex = shapeTree.children.findIndex((child) => isElement(child, 'extLst'));
        shapeTree.children.splice(extensionIndex < 0 ? shapeTree.children.length : extensionIndex, 0, group);
    }
}

export function ungroupTopLevelPptxShape({ slideRoot, shapeTree, group, removeAnimationsForShape }: {
    slideRoot: OoxmlXmlElement; shapeTree: OoxmlXmlElement; group: OoxmlXmlElement;
    removeAnimationsForShape: (root: OoxmlXmlElement, id: string) => void;
}) {
    if (!isElement(group, 'grpSp')) throw new Error(`PPTX object is not a group: ${shapeIdentity(group)}`);
    const groupId = shapeIdentity(group);
    const descendantsOfGroup = new Set(allDescendants(group));
    const danglingConnections = allDescendants(slideRoot).filter((node: OoxmlXmlElement) => (
        ['stCxn', 'endCxn'].includes(node.name.localName)
            && attribute(node, 'id') === groupId
            && !descendantsOfGroup.has(node)
    ));
    if (danglingConnections.length > 0) {
        throw new Error('PPTX group cannot be ungrouped while external connectors target the group');
    }
    const children = elementChildren(group).filter(({ name }) => SHAPE_NAMES.has(name.localName));
    if (children.length === 0) throw new Error('PPTX group does not contain any ungroupable drawing objects');
    const declarations = group.attributes.filter(({ name }: { name: OoxmlQualifiedName }) => name.namespaceUri === OOXML_NAMESPACE.xmlns);
    for (const child of children) {
        applyGroupTransformToChild(group, child);
        // The group's lexical namespace scope disappears when its children become siblings.
        for (const { name, value } of declarations) {
            if (!child.attributes.some(attribute => attribute.name.namespaceUri === name.namespaceUri
                && attribute.name.localName === name.localName)) setOoxmlAttribute(child, name, value);
        }
    }
    shapeTree.children.splice(shapeTree.children.indexOf(group), 1, ...children);
    removeAnimationsForShape(slideRoot, groupId);
}

function shapeTransformBounds(shape: OoxmlXmlElement) {
    const transform = firstDescendant(shape, 'xfrm');
    const offset = firstChild(transform, 'off');
    const extent = firstChild(transform, 'ext');
    if (!transform || !offset || !extent) {
        throw new Error(`PPTX shape requires an explicit transform for grouping: ${shapeIdentity(shape)}`);
    }
    return {
        x: safeInteger(Number(attribute(offset, 'x')), 'shape x'),
        y: safeInteger(Number(attribute(offset, 'y')), 'shape y'),
        width: nonnegativeSafeInteger(Number(attribute(extent, 'cx')), 'shape width'),
        height: nonnegativeSafeInteger(Number(attribute(extent, 'cy')), 'shape height'),
    };
}

export function applyGroupTransformToChild(group: OoxmlXmlElement, child: OoxmlXmlElement) {
    const groupTransform = firstDescendant(firstChild(group, 'grpSpPr'), 'xfrm');
    const childTransform = firstDescendant(child, 'xfrm');
    const groupOffset = firstChild(groupTransform, 'off');
    const groupExtent = firstChild(groupTransform, 'ext');
    const childOffsetOrigin = firstChild(groupTransform, 'chOff');
    const childExtentOrigin = firstChild(groupTransform, 'chExt');
    const childOffset = firstChild(childTransform, 'off');
    const childExtent = firstChild(childTransform, 'ext');
    if (!groupTransform || !childTransform || !groupOffset || !groupExtent || !childOffsetOrigin || !childExtentOrigin || !childOffset || !childExtent) {
        throw new Error('PPTX group and child transforms must contain off/ext/chOff/chExt for ungrouping');
    }
    const gx = Number(attribute(groupOffset, 'x')); const gy = Number(attribute(groupOffset, 'y'));
    const gw = Number(attribute(groupExtent, 'cx')); const gh = Number(attribute(groupExtent, 'cy'));
    const cx = Number(attribute(childOffsetOrigin, 'x')); const cy = Number(attribute(childOffsetOrigin, 'y'));
    const cw = Number(attribute(childExtentOrigin, 'cx')); const ch = Number(attribute(childExtentOrigin, 'cy'));
    if (![gx, gy, gw, gh, cx, cy, cw, ch].every(Number.isFinite) || gw <= 0 || gh <= 0 || cw <= 0 || ch <= 0) {
        throw new Error('PPTX group transform contains invalid coordinate extents');
    }
    const width = Number(attribute(childExtent, 'cx')) * gw / cw;
    const height = Number(attribute(childExtent, 'cy')) * gh / ch;
    let centerX = gx + (Number(attribute(childOffset, 'x')) - cx) * gw / cw + width / 2;
    let centerY = gy + (Number(attribute(childOffset, 'y')) - cy) * gh / ch + height / 2;
    const groupCenterX = gx + gw / 2;
    const groupCenterY = gy + gh / 2;
    const flipHorizontal = booleanAttribute(groupTransform, 'flipH');
    const flipVertical = booleanAttribute(groupTransform, 'flipV');
    if (flipHorizontal) centerX = groupCenterX * 2 - centerX;
    if (flipVertical) centerY = groupCenterY * 2 - centerY;
    const rotationUnits = Number(attribute(groupTransform, 'rot') ?? 0);
    const radians = rotationUnits / 60_000 * Math.PI / 180;
    if (radians !== 0) {
        const dx = centerX - groupCenterX;
        const dy = centerY - groupCenterY;
        centerX = groupCenterX + dx * Math.cos(radians) - dy * Math.sin(radians);
        centerY = groupCenterY + dx * Math.sin(radians) + dy * Math.cos(radians);
    }
    setOoxmlAttribute(childOffset, ooxmlName('', 'x', ''), String(Math.round(centerX - width / 2)));
    setOoxmlAttribute(childOffset, ooxmlName('', 'y', ''), String(Math.round(centerY - height / 2)));
    setOoxmlAttribute(childExtent, ooxmlName('', 'cx', ''), String(Math.max(0, Math.round(width))));
    setOoxmlAttribute(childExtent, ooxmlName('', 'cy', ''), String(Math.max(0, Math.round(height))));
    const childRotation = Number(attribute(childTransform, 'rot') ?? 0);
    if (rotationUnits || childRotation) {
        const sameHandedness = flipHorizontal === flipVertical;
        setOoxmlAttribute(childTransform, ooxmlName('', 'rot', ''), String(rotationUnits + (sameHandedness ? childRotation : -childRotation)));
    }
    if (flipHorizontal) setOoxmlAttribute(childTransform, ooxmlName('', 'flipH', ''), booleanAttribute(childTransform, 'flipH') ? '0' : '1');
    if (flipVertical) setOoxmlAttribute(childTransform, ooxmlName('', 'flipV', ''), booleanAttribute(childTransform, 'flipV') ? '0' : '1');
}

function coordinateAttributes(x: number, y: number) {
    return [
        { name: ooxmlName('', 'x', ''), value: String(x) },
        { name: ooxmlName('', 'y', ''), value: String(y) },
    ];
}

function extentAttributes(width: number, height: number) {
    return [
        { name: ooxmlName('', 'cx', ''), value: String(width) },
        { name: ooxmlName('', 'cy', ''), value: String(height) },
    ];
}

function elementChildren(node: OoxmlXmlElement | undefined) {
    return node?.children?.filter((child) => child.kind === 'element') ?? [];
}

function allDescendants(node: OoxmlXmlElement | undefined): OoxmlXmlElement[] {
    return elementChildren(node).flatMap((child) => [child, ...allDescendants(child)]);
}

function firstChild(node: OoxmlXmlElement | undefined, localName: string | undefined) {
    return elementChildren(node).find((child: OoxmlXmlElement) => child.name.localName === localName);
}

function firstDescendant(node: OoxmlXmlElement | undefined, localName: string): OoxmlXmlElement | undefined {
    return allDescendants(node).find((child: OoxmlXmlElement) => child.name.localName === localName);
}

function attribute(node: OoxmlXmlElement | undefined, localName: string | undefined) {
    return node?.attributes?.find((item) => item.name.localName === localName)?.value;
}

function shapeIdentity(shape: OoxmlXmlElement) {
    return attribute(firstDescendant(shape, 'cNvPr'), 'id') ?? '';
}

function removeNode(parent: OoxmlXmlElement, child: OoxmlXmlElement) {
    const index = parent.children.indexOf(child);
    if (index >= 0) parent.children.splice(index, 1);
}

function isElement(node: OoxmlXmlNode, localName: string) {
    return node?.kind === 'element' && node.name.localName === localName;
}

function booleanAttribute(node: OoxmlXmlElement | undefined, name: string): boolean | undefined {
    return ['1', 'true'].includes(attribute(node, name) ?? '');
}

function validatedId(value: unknown, name: string) {
    const normalized = String(value ?? '').trim();
    if (!normalized) throw new TypeError(`PPTX ${name} must not be empty`);
    return normalized;
}

function nonemptyString(value: string, name: string) {
    if (typeof value !== 'string' || value.trim().length === 0) throw new TypeError(`PPTX ${name} must not be empty`);
    return value.trim();
}

function safeInteger(value: number, name: string) {
    if (!Number.isSafeInteger(value)) throw new TypeError(`PPTX ${name} must be a safe integer`);
    return value;
}

function nonnegativeSafeInteger(value: number, name: string) {
    const normalized = safeInteger(value, name);
    if (normalized < 0) throw new RangeError(`PPTX ${name} must be nonnegative`);
    return normalized;
}
