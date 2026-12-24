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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement } from '../opc/ooxml/types.js';
import { randomUUID } from 'node:crypto';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '../opc/ooxml/xmlAst.js';

export const processDiagramLayout = 'urn:microsoft.com/office/officeart/2005/8/layout/hProcess9';
const get = (node: OoxmlXmlElement | undefined, attr: string) => node && getOoxmlAttribute(node, undefined, attr);
const children = (node: OoxmlXmlElement | undefined) => node ? childOoxmlElements(node, undefined, undefined) : [];
const find = (node: OoxmlXmlElement | undefined, name: string) => children(node).find(item => item.name.localName === name);
const q = (node: OoxmlXmlElement | undefined, attr: string, value: string | number | undefined) => {
    if (!node || value === undefined) throw new Error('Missing process diagram field ' + attr);
    setOoxmlAttribute(node, ooxmlName('', attr, ''), String(value));
};
const modelId = (node: OoxmlXmlElement | undefined) => get(node, 'modelId');
const defaultId = () => '{' + randomUUID().toUpperCase() + '}';
const integer = (node: OoxmlXmlElement | undefined, attr: string) => Number(get(node, attr));
const revise = (source: OoxmlXmlElement | undefined, attributes: Record<string, string | number | undefined>) => {
    if (!source) throw new Error('Missing process diagram template');
    const clone = structuredClone(source);
    for (const [name, value] of Object.entries(attributes)) q(clone, name, value);
    return clone;
};

function processModel(root: OoxmlXmlElement | undefined) {
    const points = find(root, 'ptLst');
    const connections = find(root, 'cxnLst');
    if (!points || !connections) return;
    const byId = new Map(children(points).map(point => [modelId(point), point]));
    const roots = children(points).filter(point => get(point, 'type') === 'doc');
    const document = roots[0];
    if (roots.length !== 1 || byId.size !== children(points).length
        || get(find(document, 'prSet'), 'loTypeId') !== processDiagramLayout) return;
    const edges = children(connections);
    const hierarchy = edges.filter(edge => !get(edge, 'type') || get(edge, 'type') === 'parOf')
        .sort((a, b) => integer(a, 'srcOrd') - integer(b, 'srcOrd'));
    const at = (point: OoxmlXmlElement | undefined, type: string) => point && get(point, 'type') === type;
    if (hierarchy.length < 2 || hierarchy.length >= 24 || hierarchy.some((edge, idx) => {
        const node = byId.get(get(edge, 'destId'));
        const type = get(node, 'type');
        return get(edge, 'srcId') !== modelId(document) || integer(edge, 'srcOrd') !== idx || !node || (type && type !== 'node')
            || !at(byId.get(get(edge, 'parTransId')), 'parTrans') || !at(byId.get(get(edge, 'sibTransId')), 'sibTrans');
    })) return;
    const bySource = new Map(hierarchy.map(edge => [get(edge, 'destId'), edge]));
    const labels = edges.filter(edge => get(edge, 'type') === 'presOf' && bySource.has(get(edge, 'srcId')));
    if (labels.length !== hierarchy.length || new Set(labels.map(edge => get(edge, 'srcId'))).size !== hierarchy.length) return;
    const orderedLabels = hierarchy.map(edge => labels.find(label => get(label, 'srcId') === get(edge, 'destId')));
    const leaf = byId.get(get(orderedLabels.at(-1), 'destId'));
    const supervisors = edges.filter(edge => get(edge, 'type') === 'presParOf' && get(edge, 'destId') === modelId(leaf));
    if (!at(leaf, 'pres') || supervisors.length !== 1) return;
    const branch = supervisors[0];
    const presentationParent = get(branch, 'srcId');
    const entries = edges.filter(edge => get(edge, 'type') === 'presParOf' && get(edge, 'srcId') === presentationParent);
    const last = integer(branch, 'srcOrd');
    const previous = entries.find(edge => integer(edge, 'srcOrd') === last - 1);
    const separator = byId.get(get(previous, 'destId'));
    if (!at(separator, 'pres') || get(find(separator, 'prSet'), 'presName') !== 'sibTrans'
        || entries.length !== hierarchy.length * 2 - 1 || entries.some(edge => integer(edge, 'srcOrd') > last)) return;
    return { points, connections, byId, hierarchy, orderedLabels, branch, separator, leaf, previous };
}

function processCache(cache: OoxmlXmlElement | undefined, labelIds: (string | undefined)[]) {
    const tree = find(cache, 'spTree');
    const siblings = children(tree).filter(node => node.name.localName === 'sp');
    const items = labelIds.map(id => siblings.find(item => modelId(item) === id));
    if (!tree || !items.every(item => item !== undefined) || items.some(item => get(find(find(item, 'spPr'), 'prstGeom'), 'prst') !== 'roundRect')) return;
    const geometry = items.map(shape => {
        const transform = find(find(shape, 'spPr'), 'xfrm');
        return { shape, offset: find(transform, 'off'), extent: find(transform, 'ext') };
    });
    const first = itemAt(geometry, 0);
    const width = integer(first.extent, 'cx');
    const x = integer(first.offset, 'x');
    const stride = integer(itemAt(geometry, 1).offset, 'x') - x;
    if (!Number.isFinite(x) || !Number.isFinite(stride) || !Number.isFinite(width) || width < 1 || stride < width
        || geometry.some(({ offset, extent }, index) => !Number.isFinite(integer(offset, 'x')) || !Number.isFinite(integer(extent, 'cx'))
           || Math.abs(integer(extent, 'cx') - width) > 4 || Math.abs(integer(offset, 'x') - x - index * stride) > 8)) return;
    return { tree, geometry, width, x, stride };
}

export function canInsertProcessNode(root: OoxmlXmlElement, cache: OoxmlXmlElement) {
    const model = processModel(root);
    return Boolean(model && processCache(cache, model.orderedLabels.map(label => get(label, 'destId'))));
}

export function canDeleteProcessNode(root: OoxmlXmlElement, cache: OoxmlXmlElement) {
    const model = processModel(root);
    return Boolean(model && model.hierarchy.length > 2
        && processCache(cache, model.orderedLabels.map(label => get(label, 'destId'))));
}

export function deleteProcessNode(root: OoxmlXmlElement | undefined, cache: OoxmlXmlElement | undefined, nodeId: string) {
    const model = processModel(root);
    const drawing = model && processCache(cache, model.orderedLabels.map(label => get(label, 'destId')));
    if (!model || !drawing || model.hierarchy.length <= 2) throw new Error('This process must retain at least two editable nodes');
    const { points, connections, byId, hierarchy, orderedLabels, branch } = model;
    const index = hierarchy.findIndex(edge => get(edge, 'destId') === nodeId);
    if (index < 0) throw new Error('The selected process node is unavailable');
    const edge = hierarchy[index];
    const separatorIndex = Math.min(index, hierarchy.length - 2) * 2 + 1;
    const separator = children(connections).find(item => get(item, 'type') === 'presParOf'
        && get(item, 'srcId') === get(branch, 'srcId') && integer(item, 'srcOrd') === separatorIndex);
    const separatorId = get(separator, 'destId');
    if (!separatorId || get(find(byId.get(separatorId), 'prSet'), 'presName') !== 'sibTrans')
        throw new Error('The selected process node has no compatible presentation separator');
    const removed = new Set([nodeId, get(edge, 'parTransId'), get(edge, 'sibTransId'), get(orderedLabels[index], 'destId'), separatorId]);
    points.children = points.children.filter(point => point.kind !== 'element' || !removed.has(modelId(point)));
    connections.children = connections.children.filter(link => link.kind !== 'element'
        || !removed.has(get(link, 'srcId')) && !removed.has(get(link, 'destId')));
    const remaining = hierarchy.filter((_, position) => position !== index);
    orderProcessNodes(points, connections, branch, remaining);
    const drawingNode = itemAt(drawing.geometry, index).shape;
    drawing.tree.children = drawing.tree.children.filter(item => item !== drawingNode);
    sizeProcessCache(drawing, drawing.geometry.filter(item => item.shape !== drawingNode).map(item => item.shape));
}

export function insertProcessNode(root: OoxmlXmlElement | undefined, cache: OoxmlXmlElement | undefined, text: string, placement: { id: string; before?: boolean } | undefined, newId = defaultId) {
    const model = processModel(root);
    const drawing = model && processCache(cache, model.orderedLabels.map(label => get(label, 'destId')));
    if (!model || !drawing) throw new Error('Additional nodes are available for the standard horizontal process with simple cached shapes');
    if (typeof text !== 'string' || !text.trim() || text.length > 512 || /[\u0000-\u001f]/u.test(text)) {
        throw new TypeError('Enter a single paragraph with up to 512 characters for the new process node');
    }
    const { points, connections, byId, hierarchy, orderedLabels, branch, separator, leaf, previous } = model;
    const selected = placement ? hierarchy.findIndex(edge => get(edge, 'destId') === placement.id) : hierarchy.length - 1;
    if (selected < 0) throw new Error('The selected process node is unavailable');
    const at = selected + (placement?.before ? 0 : 1);
    const old = hierarchy.at(-1);
    const oldNode = byId.get(get(old, 'destId'));
    const newPoint = newId(), newParentTransition = newId(), newSiblingTransition = newId(), newRelationship = newId();
    const newPresentation = newId(), newSeparator = newId();
    const logical = revise(oldNode, { modelId: newPoint });
    writeSingleText(logical, text);
    const transitions = [revise(byId.get(get(old, 'parTransId')), { modelId: newParentTransition, cxnId: newRelationship }),
        revise(byId.get(get(old, 'sibTransId')), { modelId: newSiblingTransition, cxnId: newRelationship })];
    const firstPresentation = points.children.findIndex(node => node.kind === 'element' && get(node, 'type') === 'pres');
    points.children.splice(firstPresentation, 0, logical, ...transitions);
    const renderedSeparator = revise(separator, { modelId: newSeparator });
    q(find(renderedSeparator, 'prSet'), 'presAssocID', get(old, 'sibTransId'));
    const rendered = revise(leaf, { modelId: newPresentation });
    q(find(rendered, 'prSet'), 'presAssocID', newPoint);
    q(find(rendered, 'prSet'), 'presStyleIdx', orderedLabels.length);
    for (const properties of [...orderedLabels.map(label => find(byId.get(get(label, 'destId')), 'prSet')), find(rendered, 'prSet')]) {
        q(properties, 'presStyleCnt', orderedLabels.length + 1);
    }
    points.children.push(renderedSeparator, rendered);
    const previousOrder = integer(branch, 'srcOrd');
    connections.children.push(
        revise(old, { modelId: newRelationship, destId: newPoint, srcOrd: hierarchy.length, parTransId: newParentTransition, sibTransId: newSiblingTransition }),
        revise(orderedLabels.at(-1), { modelId: newId(), srcId: newPoint, destId: newPresentation }),
        revise(previous, { modelId: newId(), destId: newSeparator, srcOrd: previousOrder + 1 }),
        revise(branch, { modelId: newId(), destId: newPresentation, srcOrd: previousOrder + 2 }),
    );
    const lastShape = itemAt(drawing.geometry, drawing.geometry.length - 1).shape;
    const clone = revise(lastShape, { modelId: newPresentation });
    writeSingleText(clone, text);
    const all = drawing.geometry.map(item => item.shape);
    all.splice(at, 0, clone);
    if (at < hierarchy.length) orderInsertedNode(points, connections, branch, newPoint, at);
    sizeProcessCache(drawing, all);
    const before = at < drawing.geometry.length ? drawing.tree.children.indexOf(itemAt(drawing.geometry, at).shape)
        : drawing.tree.children.indexOf(lastShape) + 1;
    drawing.tree.children.splice(before, 0, clone);
}

function sizeProcessCache(drawing: NonNullable<ReturnType<typeof processCache>>, all: OoxmlXmlElement[]) {
    const scale = (drawing.stride * (drawing.geometry.length - 1) + drawing.width)
        / (drawing.stride * (all.length - 1) + drawing.width);
    for (const [index, shape] of all.entries()) {
        const transform = find(find(shape, 'spPr'), 'xfrm');
        const offset = find(transform, 'off');
        const extent = find(transform, 'ext');
        const oldX = integer(offset, 'x');
        const newX = Math.round(drawing.x + index * drawing.stride * scale);
        q(offset, 'x', newX);
        q(extent, 'cx', Math.round(drawing.width * scale));
        const label = find(shape, 'txXfrm');
        const labelOffset = find(label, 'off');
        const labelExtent = find(label, 'ext');
        if (labelOffset && labelExtent) {
            q(labelOffset, 'x', Math.round(newX + (integer(labelOffset, 'x') - oldX) * scale));
            q(labelExtent, 'cx', Math.round(integer(labelExtent, 'cx') * scale));
        }
    }
}

function orderInsertedNode(points: OoxmlXmlElement | undefined, connections: OoxmlXmlElement | undefined, branch: OoxmlXmlElement | undefined, newPoint: string, at: number) {
    const hierarchy = children(connections).filter(edge => !get(edge, 'type') || get(edge, 'type') === 'parOf')
        .sort((a, b) => integer(a, 'srcOrd') - integer(b, 'srcOrd'));
    const inserted = hierarchy.pop();
    if (!inserted || get(inserted, 'destId') !== newPoint) throw new Error('Native process insertion could not connect the new node');
    hierarchy.splice(at, 0, inserted);
    orderProcessNodes(points, connections, branch, hierarchy);
}

function orderProcessNodes(points: OoxmlXmlElement | undefined, connections: OoxmlXmlElement | undefined, branch: OoxmlXmlElement | undefined, hierarchy: OoxmlXmlElement[]) {
    const presentation = get(branch, 'srcId');
    const display = children(connections).filter(edge => get(edge, 'type') === 'presParOf' && get(edge, 'srcId') === presentation)
        .sort((a, b) => integer(a, 'srcOrd') - integer(b, 'srcOrd'));
    const byId = new Map(children(points).map(point => [modelId(point), point]));
    const separators = display.filter(edge => get(find(byId.get(get(edge, 'destId')), 'prSet'), 'presName') === 'sibTrans');
    const byDestination = new Map(display.map(edge => [get(edge, 'destId'), edge]));
    const displayIds = new Map(children(connections).filter(edge => get(edge, 'type') === 'presOf')
        .map(edge => [get(edge, 'srcId'), get(edge, 'destId')]));
    for (const [index, edge] of hierarchy.entries()) {
        q(edge, 'srcOrd', index);
        const label = displayIds.get(get(edge, 'destId'));
        q(byDestination.get(label), 'srcOrd', index * 2);
        const properties = find(byId.get(label), 'prSet');
        q(properties, 'presStyleIdx', index);
        q(properties, 'presStyleCnt', hierarchy.length);
        const separator = separators[index];
        if (separator) {
            q(separator, 'srcOrd', index * 2 + 1);
            q(find(byId.get(get(separator, 'destId')), 'prSet'), 'presAssocID', get(edge, 'sibTransId'));
        }
    }
}

function writeSingleText(point: OoxmlXmlElement | undefined, value: string) {
    const body = find(point, 'txBody') ?? find(point, 't');
    const paragraphs = children(body).filter(node => node.name.localName === 'p');
    const runs = paragraphs.length === 1 ? children(paragraphs[0]).filter(item => item.name.localName === 'r') : [];
    const contents = runs.map(run => find(run, 't'));
    if (!contents.length || !contents.every(item => item !== undefined)) throw new Error('The template node needs an editable single-paragraph label');
    contents.forEach((item, index) => { item.children = [{ kind: 'text' as const, value: index ? '' : value }]; });
}

// PPTX node order follows parOf, independent of the left/right display direction.
// The caller presents the cache in its logical coordinate space for this edit.
export function movePptxProcessNode(root: OoxmlXmlElement | undefined, cache: OoxmlXmlElement | undefined, nodeId: string, delta: number) {
    const model = processModel(root);
    const drawing = model && processCache(cache, model.orderedLabels.map(label => get(label, 'destId')));
    const current = model?.hierarchy.findIndex(edge => get(edge,'destId') === nodeId) ?? -1;
    const next = current + delta;
    if (!drawing || ![-1,1].includes(delta) || current < 0 || next < 0 || next >= model.hierarchy.length)
        throw new Error('The selected process node cannot move in that direction');
    const cards = drawing.geometry.map(item => item.shape);
    const slots = new Set(cards);
    cards.splice(next,0,...cards.splice(current,1));
    model.hierarchy.splice(next,0,...model.hierarchy.splice(current,1));
    orderProcessNodes(model.points,model.connections,model.branch,model.hierarchy);
    sizeProcessCache(drawing,cards);
    let index = 0;
    drawing.tree.children = drawing.tree.children.map(item => item.kind === 'element' && slots.has(item) ? itemAt(cards, index++) : item);
}
