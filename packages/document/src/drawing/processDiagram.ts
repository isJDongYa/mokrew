// @ts-nocheck
import { randomUUID } from 'node:crypto';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '../opc/ooxml/xmlAst.js';

export const processDiagramLayout = 'urn:microsoft.com/office/officeart/2005/8/layout/hProcess9';
const get = (node, attr) => getOoxmlAttribute(node, undefined, attr);
const children = node => childOoxmlElements(node, undefined, undefined);
const find = (node, name) => children(node).find(item => item.name.localName === name);
const q = (node, attr, value) => setOoxmlAttribute(node, ooxmlName('', attr, ''), String(value));
const modelId = node => get(node, 'modelId');
const defaultId = () => '{' + randomUUID().toUpperCase() + '}';
const integer = (node, attr) => Number(get(node, attr));
const revise = (source, attributes) => {
    const clone = structuredClone(source);
    for (const [name, value] of Object.entries(attributes)) q(clone, name, value);
    return clone;
};

function processModel(root) {
    const points = find(root, 'ptLst');
    const connections = find(root, 'cxnLst');
    const byId = new Map(children(points).map(point => [modelId(point), point]));
    const roots = children(points).filter(point => get(point, 'type') === 'doc');
    const document = roots[0];
    if (roots.length !== 1 || byId.size !== children(points).length
        || get(find(document, 'prSet'), 'loTypeId') !== processDiagramLayout) return;
    const edges = children(connections);
    const hierarchy = edges.filter(edge => !get(edge, 'type') || get(edge, 'type') === 'parOf')
        .sort((a, b) => integer(a, 'srcOrd') - integer(b, 'srcOrd'));
    const at = (point, type) => point && get(point, 'type') === type;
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

function processCache(cache, labelIds) {
    const tree = find(cache, 'spTree');
    const siblings = children(tree).filter(node => node.name.localName === 'sp');
    const items = labelIds.map(id => siblings.find(item => modelId(item) === id));
    if (!tree || items.some(item => get(find(find(item, 'spPr'), 'prstGeom'), 'prst') !== 'roundRect')) return;
    const geometry = items.map(shape => {
        const transform = find(find(shape, 'spPr'), 'xfrm');
        return { shape, offset: find(transform, 'off'), extent: find(transform, 'ext') };
    });
    const first = geometry[0];
    const width = integer(first.extent, 'cx');
    const x = integer(first.offset, 'x');
    const stride = integer(geometry[1].offset, 'x') - x;
    if (!Number.isFinite(x) || !Number.isFinite(stride) || !Number.isFinite(width) || width < 1 || stride < width
        || geometry.some(({ offset, extent }, index) => !Number.isFinite(integer(offset, 'x')) || !Number.isFinite(integer(extent, 'cx'))
           || Math.abs(integer(extent, 'cx') - width) > 4 || Math.abs(integer(offset, 'x') - x - index * stride) > 8)) return;
    return { tree, geometry, width, x, stride };
}

export function canInsertProcessNode(root, cache) {
    const model = processModel(root);
    return Boolean(model && processCache(cache, model.orderedLabels.map(label => get(label, 'destId'))));
}

export function insertProcessNode(root, cache, text, placement, newId = defaultId) {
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
    const clone = revise(drawing.geometry.at(-1).shape, { modelId: newPresentation });
    writeSingleText(clone, text);
    const size = drawing.geometry.length;
    const scale = (drawing.stride * (size - 1) + drawing.width) / (drawing.stride * size + drawing.width);
    const all = drawing.geometry.map(item => item.shape);
    all.splice(at, 0, clone);
    if (at < hierarchy.length) orderInsertedNode(points, connections, branch, newPoint, newPresentation, at);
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
    const before = at < drawing.geometry.length ? drawing.tree.children.indexOf(drawing.geometry[at].shape)
        : drawing.tree.children.indexOf(drawing.geometry.at(-1).shape) + 1;
    drawing.tree.children.splice(before, 0, clone);
}

function orderInsertedNode(points, connections, branch, newPoint, newPresentation, at) {
    const hierarchy = children(connections).filter(edge => !get(edge, 'type') || get(edge, 'type') === 'parOf')
        .sort((a, b) => integer(a, 'srcOrd') - integer(b, 'srcOrd'));
    const inserted = hierarchy.pop();
    if (get(inserted, 'destId') !== newPoint) throw new Error('Native process insertion could not connect the new node');
    hierarchy.splice(at, 0, inserted);
    const presentation = get(branch, 'srcId');
    const display = children(connections).filter(edge => get(edge, 'type') === 'presParOf' && get(edge, 'srcId') === presentation)
        .sort((a, b) => integer(a, 'srcOrd') - integer(b, 'srcOrd'));
    const byId = new Map(children(points).map(point => [modelId(point), point]));
    const separators = display.filter(edge => get(find(byId.get(get(edge, 'destId')), 'prSet'), 'presName') === 'sibTrans');
    const byDestination = new Map(display.map(edge => [get(edge, 'destId'), edge]));
    const displayIds = new Map(children(connections).filter(edge => get(edge, 'type') === 'presOf')
        .map(edge => [get(edge, 'srcId'), get(edge, 'destId')]));
    displayIds.set(newPoint, newPresentation);
    for (const [index, edge] of hierarchy.entries()) {
        q(edge, 'srcOrd', index);
        const label = displayIds.get(get(edge, 'destId'));
        q(byDestination.get(label), 'srcOrd', index * 2);
        q(find(byId.get(label), 'prSet'), 'presStyleIdx', index);
        const separator = separators[index];
        if (separator) {
            q(separator, 'srcOrd', index * 2 + 1);
            q(find(byId.get(get(separator, 'destId')), 'prSet'), 'presAssocID', get(edge, 'sibTransId'));
        }
    }
}

function writeSingleText(point, value) {
    const body = find(point, 'txBody') ?? find(point, 't');
    const paragraphs = children(body).filter(node => node.name.localName === 'p');
    const runs = paragraphs.length === 1 ? children(paragraphs[0]).filter(item => item.name.localName === 'r') : [];
    const contents = runs.map(run => find(run, 't'));
    if (!contents.length || contents.some(item => !item)) throw new Error('The template node needs an editable single-paragraph label');
    contents.forEach((item, index) => { item.children = [{ kind: 'text', value: index ? '' : value }]; });
}
