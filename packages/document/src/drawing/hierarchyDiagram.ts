import { randomUUID } from 'node:crypto';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '../opc/ooxml/index.js';

const layoutId = 'urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1';
const maxDepth = 8;
type Name = { prefix: string; localName: string; namespaceUri: string; qualifiedName: string };
type Attribute = { name: Name; value: string };
type XmlNode = Element | { kind: 'text' | 'cdata'; value: string };
type Element = { kind: 'element'; name: Name; children: XmlNode[]; attributes: Attribute[] };
type HierarchyNode = {
    id: string;
    title: string;
    children: HierarchyNode[];
    parent?: HierarchyNode;
    input: Element;
    layers: ViewLayers;
    connectors?: Connector;
    presentation: Element;
    depth: number;
};
type ViewLayers = {
    root: Element; composite: Element; background: Element; text: Element; branch: Element;
    backgroundShape: Element; textShape: Element;
};
type Connector = { point: Element; shape: Element; presentation: Element };
type Hierarchy = { root: HierarchyNode; ordered: HierarchyNode[]; size: Size };
type Direction = 'promote' | 'demote';
type Size = { width: number; height: number };
type Box = Size & { x: number; y: number };

const element = ooxmlElement as unknown as (name: Name, attrs?: Attribute[], children?: Element[]) => Element;
const children = (node?: Element): Element[] => node ? childOoxmlElements(node, undefined, undefined) : [];
const child = (node: Element | undefined, name: string) => children(node).find(item => item.name.localName === name);
const attr = (node: Element | undefined, key: string): string | undefined => getOoxmlAttribute(node, '', key);
const id = (node: Element) => attr(node, 'modelId') ?? '';
const set = (node: Element, key: string, value: string | number) => setOoxmlAttribute(node, ooxmlName('', key, ''), String(value));
const prop = (node: Element) => child(node, 'prSet');
const frameOf = (shape: Element) => child(child(shape, 'spPr'), 'xfrm');
const textFrame = (shape: Element) => child(shape, 'txXfrm');
const text = (item: XmlNode): string => item.kind === 'element' ? item.children.map(text).join('') : item.value ?? '';
const titleOf = (node: Element): string => children(child(node, 't')).filter(item => item.name.localName === 'p').map(text).join(' ').trim();
const indexBy = (items: Element[], key: (item: Element) => string) => new Map(items.map(item => [key(item), item]));
const propertiesMatch = (node: Element | undefined, key: string, pattern: RegExp) => pattern.test(attr(node, key) ?? '');
const role = (nodes: Element[], pattern: RegExp) => nodes.find(node => propertiesMatch(prop(node), 'presName', pattern));

export function readDiagramHierarchy(model: unknown, cache: unknown, size: Size | undefined) {
    const hierarchy = size && inspectHierarchy(model as Element, cache as Element, size);
    if (!hierarchy) return undefined;
    const hasTemplate = hierarchy.ordered.length > 1 && hierarchy.ordered.length < 85;
    return hierarchy.ordered.map(node => ({
        id: node.id, title: node.title, depth: node.depth, parentId: node.parent?.id,
        canPromote: Boolean(moveTarget(node, 'promote')), canDemote: Boolean(moveTarget(node, 'demote')),
        canDelete: Boolean(node.parent), canInsertChild: hasTemplate && node.depth < maxDepth,
        canInsertSibling: hasTemplate && Boolean(node.parent),
    }));
}

export function insertDiagramHierarchyNode(model: unknown, cache: unknown, size: Size,
    command: { nodeId: string; position: 'before' | 'after' | 'child' }): string {
    const data = model as Element;
    const drawing = cache as Element;
    const hierarchy = inspectHierarchy(data, drawing, size);
    const selected = hierarchy?.ordered.find(node => node.id === command.nodeId);
    const template = hierarchy?.ordered.find(node => node.connectors);
    const parent = command.position === 'child' ? selected : selected?.parent;
    if (!hierarchy || !selected || !parent || !template?.connectors || parent.depth >= maxDepth || hierarchy.ordered.length >= 85)
        throw new Error('The selected position cannot accept a SmartArt node');
    const points = child(data, 'ptLst')!;
    const links = child(data, 'cxnLst')!;
    const tree = child(drawing, 'spTree')!;
    const layers = template.layers;
    const connector = template.connectors;
    const logical = [template.id, attr(template.input, 'parTransId'), attr(template.input, 'sibTransId')];
    const visible = [layers.root, layers.composite, layers.background, layers.text, layers.branch, connector.point];
    const known = new Set([...logical, ...visible.map(id)]);
    const newPoints = children(points).filter(node => known.has(id(node)));
    const newLinks = children(links).filter(node => known.has(attr(node, 'destId')));
    const cached = [connector.shape, layers.backgroundShape, layers.textShape];
    const freshId = () => '{' + randomUUID().toUpperCase() + '}';
    const names = new Map([...newPoints, ...newLinks].map(node => [id(node), freshId()]));
    const copies = new Map([...newPoints, ...newLinks, ...cached].map(node => {
        const copy = structuredClone(node);
        const remap = (target: Element, property: string) => {
            const prior = attr(target, property);
            const next = prior && names.get(prior);
            if (next) set(target, property, next);
        };
        for (const property of ['modelId', 'srcId', 'destId', 'parTransId', 'sibTransId', 'cxnId'])
            remap(copy, property);
        const properties = prop(copy);
        if (properties) remap(properties, 'presAssocID');
        return [node, copy];
    }));
    const copy = (value: Element) => copies.get(value)!;
    const inserted: HierarchyNode = {
        id: names.get(template.id)!, title: template.title, children: [], parent, depth: parent.depth + 1,
        input: copy(template.input), presentation: copy(template.presentation),
        layers: { root: copy(layers.root), composite: copy(layers.composite), background: copy(layers.background),
            text: copy(layers.text), branch: copy(layers.branch),
            backgroundShape: copy(layers.backgroundShape), textShape: copy(layers.textShape) },
        connectors: { point: copy(connector.point), shape: copy(connector.shape), presentation: copy(connector.presentation) },
    };
    points.children.push(...newPoints.map(copy));
    links.children.push(...newLinks.map(copy));
    tree.children.push(...cached.map(copy));
    const index = command.position === 'child' ? parent.children.length
        : parent.children.indexOf(selected) + Number(command.position === 'after');
    parent.children.splice(index, 0, inserted);
    const ordered = orderTree(hierarchy.root);
    writeLinks(ordered);
    paintCache(hierarchy, ordered);
    return inserted.id;
}

export function deleteDiagramHierarchyNode(model: unknown, cache: unknown, size: Size, nodeId: string): void {
    const data = model as Element;
    const drawing = cache as Element;
    const hierarchy = inspectHierarchy(data, drawing, size);
    const selected = hierarchy?.ordered.find(node => node.id === nodeId);
    if (!hierarchy || !selected?.parent || !selected.connectors) throw new Error('The root SmartArt node must remain in the hierarchy');
    const { parent, layers, connectors } = selected;
    parent.children.splice(parent.children.indexOf(selected), 1, ...selected.children);
    for (const child of selected.children) child.parent = parent;
    const ordered = orderTree(hierarchy.root);
    writeLinks(ordered);
    const removed = new Set([
        nodeId, attr(selected.input, 'parTransId'), attr(selected.input, 'sibTransId'),
        ...[layers.root, layers.composite, layers.background, layers.text, layers.branch, connectors.point].map(id),
    ]);
    const points = child(data, 'ptLst')!;
    const links = child(data, 'cxnLst')!;
    const tree = child(drawing, 'spTree')!;
    points.children = points.children.filter(item => item.kind !== 'element' || !removed.has(id(item)));
    links.children = links.children.filter(item => item.kind !== 'element'
        || !removed.has(attr(item, 'srcId')) && !removed.has(attr(item, 'destId')));
    tree.children = tree.children.filter(item => item.kind !== 'element' || !removed.has(id(item)));
    paintCache(hierarchy, ordered);
}

export function changeDiagramHierarchy(model: unknown, cache: unknown, size: Size,
    command: { nodeId: string; direction: Direction }): void {
    const hierarchy = inspectHierarchy(model as Element, cache as Element, size);
    if (!hierarchy) throw new Error('This SmartArt layout has no compatible editable hierarchy');
    const node = hierarchy.ordered.find(item => item.id === command.nodeId);
    const direction = command.direction;
    if (!node || !node.parent || !['promote', 'demote'].includes(direction)) throw new Error('Select a valid SmartArt node and level operation');
    const parent = node.parent;
    const destination = moveTarget(node, direction);
    if (!destination) throw new Error('The selected SmartArt node cannot move in that direction');
    parent.children.splice(parent.children.indexOf(node), 1);
    const at = direction === 'promote' ? destination.children.indexOf(parent) + 1 : destination.children.length;
    destination.children.splice(at, 0, node);
    node.parent = destination;
    const ordered = orderTree(hierarchy.root);
    writeLinks(ordered);
    paintCache(hierarchy, ordered);
}

function inspectHierarchy(model: Element, cache: Element, size: Size): Hierarchy | undefined {
    if (!Number.isFinite(size.width) || !Number.isFinite(size.height)
        || size.width < 100_000 || size.height < 100_000 || size.width > 20_000_000 || size.height > 20_000_000) return;
    const points = children(child(model, 'ptLst'));
    const allLinks = children(child(model, 'cxnLst'));
    const document = points.find(point => attr(point, 'type') === 'doc');
    if (!document || attr(prop(document), 'loTypeId') !== layoutId || points.length > 2_000 || allLinks.length > 2_000) return;
    const logical = points.filter(item => (attr(item, 'type') ?? 'node') === 'node');
    const links = allLinks.filter(item => (attr(item, 'type') ?? 'parOf') === 'parOf');
    const present = points.filter(item => attr(item, 'type') === 'pres');
    const parenting = allLinks.filter(item => attr(item, 'type') === 'presParOf');
    if (!logical.length || logical.length > 85 || links.length !== logical.length || parenting.length !== present.length - 1
        || points.some(point => (attr(point, 'type') ?? 'node') === 'asst')) return;
    const displayRoot = present.find(item => attr(prop(item), 'presAssocID') === id(document));
    if (!displayRoot || attr(prop(displayRoot), 'presName') !== 'hierChild1') return;
    const byId = indexBy(points, id);
    const incoming = indexBy(links, item => attr(item, 'destId') ?? '');
    const presentationByDest = indexBy(parenting, item => attr(item, 'destId') ?? '');
    if (byId.size !== points.length || byId.has('') || incoming.size !== links.length || presentationByDest.size !== parenting.length) return;
    const shapes = children(child(cache, 'spTree')).filter(item => item.name.localName === 'sp');
    const shapeById = indexBy(shapes, id);
    if (shapeById.size !== shapes.length) return;
    const presents = new Map<string, Element[]>();
    for (const item of present) {
        const association = attr(prop(item), 'presAssocID') ?? '';
        const previous = presents.get(association) ?? [];
        previous.push(item);
        presents.set(association, previous);
    }
    const models = new Map<string, HierarchyNode>();
    const rootLinks = links.filter(item => attr(item, 'srcId') === id(document));
    if (rootLinks.length !== 1) return;
    for (const point of logical) {
        const pointId = id(point);
        const input = incoming.get(pointId);
        const matching = presents.get(pointId);
        if (!input || !matching || matching.length !== 5) return;
        const root = role(matching, /^hierRoot[1-4]$/u);
        const composite = role(matching, /^composite[2-4]?$/u);
        const background = role(matching, /^background[2-4]?$/u);
        const textPoint = role(matching, /^text[2-4]?$/u);
        const branch = role(matching, /^hierChild[2-5]$/u);
        const presentation = root && presentationByDest.get(id(root));
        if (!root || !composite || !background || !textPoint || !branch || !presentation) return;
        const backgroundShape = shapeById.get(id(background));
        const textShape = shapeById.get(id(textPoint));
        if (!backgroundShape || !textShape || !geometry(frameOf(backgroundShape)) || !geometry(frameOf(textShape))) return;
        if ([composite, branch].some(item => attr(presentationByDest.get(id(item)), 'srcId') !== id(root))
            || [background, textPoint].some(item => attr(presentationByDest.get(id(item)), 'srcId') !== id(composite))) return;
        let connectors: Connector | undefined;
        if (input !== rootLinks[0]) {
            const transition = attr(input, 'parTransId');
            const sibling = attr(input, 'sibTransId');
            if (!transition || !sibling || attr(byId.get(transition), 'type') !== 'parTrans' || attr(byId.get(sibling), 'type') !== 'sibTrans') return;
            const [linkPoint, extraPoint] = presents.get(transition) ?? [];
            const shape = linkPoint && shapeById.get(id(linkPoint));
            const link = linkPoint && presentationByDest.get(id(linkPoint));
            if (!linkPoint || extraPoint || !shape || !link || !geometry(frameOf(shape)) || !connectorPath(shape)) return;
            connectors = { point: linkPoint, shape, presentation: link };
        }
        models.set(pointId, { id: pointId, title: titleOf(point), children: [], input, presentation, connectors, depth: 0,
            layers: { root, composite, background, text: textPoint, branch, backgroundShape, textShape } });
    }
    const root = models.get(attr(rootLinks[0], 'destId') ?? '');
    if (!root || attr(root.presentation, 'srcId') !== id(displayRoot) || shapes.length !== logical.length * 3 - 1) return;
    for (const node of models.values()) {
        if (node === root) continue;
        const parent = models.get(attr(node.input, 'srcId') ?? '');
        if (!parent || parent === node || !node.connectors || attr(node.presentation, 'srcId') !== id(parent.layers.branch)
            || attr(node.connectors.presentation, 'srcId') !== id(parent.layers.branch)) return;
        node.parent = parent;
        parent.children.push(node);
    }
    for (const parent of models.values()) {
        parent.children.sort((a, b) => Number(attr(a.input, 'srcOrd')) - Number(attr(b.input, 'srcOrd')));
    }
    const ordered = orderTree(root);
    if (ordered.length !== models.size || ordered.some(item => item.depth > maxDepth)) return;
    return { root, ordered, size };
}

function orderTree(root: HierarchyNode): HierarchyNode[] {
    const output: HierarchyNode[] = [];
    function visit(node: HierarchyNode, depth: number): void {
        if (depth > maxDepth + 1) return;
        node.depth = depth;
        output.push(node);
        for (const child of node.children) visit(child, depth + 1);
    }
    visit(root, 1);
    return output;
}

function moveTarget(node: HierarchyNode, direction: Direction): HierarchyNode | undefined {
    if (!node.parent) return;
    if (direction === 'promote') return node.parent.parent;
    const sibling = node.parent.children[node.parent.children.indexOf(node) - 1];
    if (!sibling) return;
    const fits = (item: HierarchyNode): boolean => item.depth < maxDepth && item.children.every(fits);
    return fits(node) ? sibling : undefined;
}

function writeLinks(list: HierarchyNode[]): void {
    const styleGroups = new Map<string, Element[]>();
    function register(point: Element, name: string, style?: string): void {
        const properties = prop(point)!;
        set(properties, 'presName', name);
        if (!style) return;
        set(properties, 'presStyleLbl', style);
        const group = styleGroups.get(style) ?? [];
        group.push(properties);
        styleGroups.set(style, group);
    }
    for (const node of list) {
        const { depth, layers, connectors } = node;
        const role = Math.min(4, depth);
        const variant = role > 1 ? String(role) : '';
        const style = role > 1 ? role : 0;
        register(layers.root, 'hierRoot' + role);
        register(layers.composite, 'composite' + variant);
        register(layers.background, 'background' + variant, 'node' + style);
        register(layers.text, 'text' + variant, 'fgAcc' + style);
        register(layers.branch, 'hierChild' + Math.min(5, depth + 1));
        if (!node.parent || !connectors) continue;
        const i = node.parent.children.indexOf(node);
        set(node.input, 'srcId', node.parent.id);
        set(node.input, 'srcOrd', i);
        set(node.presentation, 'srcId', id(node.parent.layers.branch));
        set(node.presentation, 'srcOrd', i * 2 + 1);
        set(connectors.presentation, 'srcId', id(node.parent.layers.branch));
        set(connectors.presentation, 'srcOrd', i * 2);
        register(connectors.point, role === 2 ? 'Name10' : role === 3 ? 'Name17' : 'Name23', 'parChTrans1D' + role);
    }
    for (const group of styleGroups.values()) group.forEach((item, i) => {
        set(item, 'presStyleIdx', i);
        set(item, 'presStyleCnt', group.length);
    });
}

function geometry(frame: Element | undefined): { offset: Element; extent: Element } | undefined {
    const offset = child(frame, 'off'), extent = child(frame, 'ext');
    return offset && extent ? { offset, extent } : undefined;
}

function place(frame: Element | undefined, bounds: Box): void {
    const target = geometry(frame);
    if (!target) return;
    set(target.offset, 'x', Math.round(bounds.x));
    set(target.offset, 'y', Math.round(bounds.y));
    set(target.extent, 'cx', Math.round(bounds.width));
    set(target.extent, 'cy', Math.round(bounds.height));
}

function paintCache(hierarchy: Hierarchy, ordered: HierarchyNode[]): void {
    const { width, height } = hierarchy.size;
    const leaves = ordered.filter(node => !node.children.length).length;
    const depth = Math.max(...ordered.map(node => node.depth));
    const pitch = width * 0.94 / leaves;
    const row = height * 0.9 / depth;
    const boxSize = { width: Math.min(pitch * 0.85, width * 0.29), height: Math.min(row * 0.69, height * 0.23) };
    const frames = new Map<HierarchyNode, Box>();
    let cursor = width * 0.03 + pitch / 2;
    function layout(node: HierarchyNode): number {
        let center: number;
        if (node.children.length) {
            const x = node.children.map(layout);
            center = (x[0]! + x.at(-1)!) / 2;
        } else {
            center = cursor;
            cursor += pitch;
        }
        frames.set(node, { ...boxSize, x: center - boxSize.width / 2, y: height * 0.05 + row * (node.depth - 1) });
        return center;
    }
    layout(hierarchy.root);
    for (const node of ordered) {
        const bounds = frames.get(node)!;
        place(frameOf(node.layers.backgroundShape), bounds);
        place(frameOf(node.layers.textShape), bounds);
        place(textFrame(node.layers.textShape), { x: bounds.x + 0.04 * bounds.width, y: bounds.y + 0.04 * bounds.height,
            width: bounds.width * 0.92, height: bounds.height * 0.92 });
        if (node.parent && node.connectors) paintConnector(node.connectors.shape, frames.get(node.parent)!, bounds);
    }
}

function connectorPath(shape: Element): Element | undefined {
    return child(child(child(child(shape, 'spPr'), 'custGeom'), 'pathLst'), 'path');
}

function paintConnector(shape: Element, parent: Box, child: Box): void {
    const ax = parent.x + parent.width / 2, bx = child.x + child.width / 2;
    const y = parent.y + parent.height;
    const dx = Math.abs(ax - bx), dy = child.y - y;
    const padding = 12_700;
    const x = Math.min(ax, bx) - padding;
    place(frameOf(shape), { x, y, width: dx + padding * 2, height: dy });
    const path = connectorPath(shape)!;
    set(path, 'w', Math.round(dx + padding * 2));
    set(path, 'h', Math.round(dy));
    const q = (name: string) => ooxmlName(path.name.prefix, name, path.name.namespaceUri);
    path.children = [
        [ax - x, 0], [ax - x, dy / 2], [bx - x, dy / 2], [bx - x, dy],
    ].map(([px, py], index) => element(q(index === 0 ? 'moveTo' : 'lnTo'), [], [element(q('pt'), [
        { name: ooxmlName('', 'x', ''), value: String(Math.round(px!)) },
        { name: ooxmlName('', 'y', ''), value: String(Math.round(py!)) },
    ])]));
}
