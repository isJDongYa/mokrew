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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { type OoxmlElementSource, isOoxmlElement, childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '../opc/ooxml/index.js';

const layoutId = 'urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1';
const maxDepth = 8;
import type { OoxmlXmlNode as XmlNode, OoxmlXmlElement as Element } from '../opc/ooxml/types.js';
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
type Hierarchy = { roots: HierarchyNode[]; ordered: HierarchyNode[]; size: Size };
type Direction = 'promote' | 'demote';
type Size = { width: number; height: number; pptxBranchLayout?: boolean };
type Box = Size & { x: number; y: number };

const element = ooxmlElement;
const children = (node?: Element): Element[] => node ? childOoxmlElements(node, undefined, undefined) : [];
const child = (node: Element | undefined, name: string) => children(node).find(item => item.name.localName === name);
const attr = (node: Element | undefined, key: string): string | undefined => getOoxmlAttribute(node, '', key);
const id = (node: Element) => attr(node, 'modelId') ?? '';
const set = (node: Element, key: string, value: string | number) => setOoxmlAttribute(node, ooxmlName('', key, ''), String(value));
const prop = (node: Element) => child(node, 'prSet');
const frameOf = (shape: Element) => child(child(shape, 'spPr'), 'xfrm');
const textFrame = (shape: Element) => child(shape, 'txXfrm');
const text = (item: XmlNode): string => item.kind === 'element' ? item.children.map(text).join('') : 'value' in item ? item.value ?? '' : '';
const titleOf = (node: Element): string => children(child(node, 't')).filter(item => item.name.localName === 'p').map(text).join(' ').trim();
const indexBy = (items: Element[], key: (item: Element) => string) => new Map(items.map(item => [key(item), item]));
const propertiesMatch = (node: Element | undefined, key: string, pattern: RegExp) => pattern.test(attr(node, key) ?? '');
const role = (nodes: Element[], pattern: RegExp) => nodes.find(node => propertiesMatch(prop(node), 'presName', pattern));

export function readDiagramHierarchy(model: OoxmlElementSource, cache: OoxmlElementSource | undefined, size: Size | undefined) {
    if (!isOoxmlElement(model) || !isOoxmlElement(cache)) return;
    const hierarchy = size && inspectHierarchy(model, cache, size);
    if (!hierarchy) return undefined;
    const hasTemplate = hierarchy.ordered.length > 1 && hierarchy.ordered.length < 85;
    return hierarchy.ordered.map(node => ({
        id: node.id, title: node.title, depth: node.depth, parentId: node.parent?.id,
        canPromote: Boolean(moveTarget(node, 'promote')), canDemote: Boolean(moveTarget(node, 'demote')),
        canDelete: Boolean(node.parent), canInsertChild: hasTemplate && node.depth < maxDepth,
        canInsertSibling: hasTemplate && Boolean(node.parent || size?.pptxBranchLayout),
        ...(size?.pptxBranchLayout ? { canInsertParent:hasTemplate && !!node.parent && canNest(node) } : {}),
        ...(size?.pptxBranchLayout && node.children.length ? { branchLayout: branchStyle(node) } : {}),
    }));
}

export function insertDiagramHierarchyNode(model: XmlNode, cache: XmlNode, size: Size,
    command: { nodeId: string; position: 'before' | 'after' | 'child' | 'parent' },
    freshId: () => string = () => '{' + randomUUID().toUpperCase() + '}'): string {
    if (model.kind !== 'element' || cache.kind !== 'element') throw new Error('Missing SmartArt diagram root');
    const data = model;
    const drawing = cache;
    const hierarchy = inspectHierarchy(data, drawing, size);
    const selected = hierarchy?.ordered.find(node => node.id === command.nodeId);
    const parent = command.position === 'child' ? selected : selected?.parent;
    const atRoot = size.pptxBranchLayout && !parent && ['before','after'].includes(command.position);
    const template = atRoot ? selected : hierarchy?.ordered.find(node => node.connectors);
    if (!hierarchy || !selected || !template || (!atRoot && (!parent || !template.connectors || parent.depth >= maxDepth))
        || (command.position === 'parent' && (!size.pptxBranchLayout || !canNest(selected))) || hierarchy.ordered.length >= 85)
        throw new Error('The selected position cannot accept a SmartArt node');
    const points = child(data, 'ptLst');
    const links = child(data, 'cxnLst');
    const tree = child(drawing, 'spTree');
    if (!points || !links || !tree) throw new Error('Incomplete SmartArt diagram');
    const layers = template.layers;
    const connector = template.connectors;
    const logical = [template.id, attr(template.input, 'parTransId'), attr(template.input, 'sibTransId')];
    const visible = [layers.root, layers.composite, layers.background, layers.text, layers.branch, ...(connector ? [connector.point] : [])];
    const known = new Set([...logical, ...visible.map(id)]);
    const newPoints = children(points).filter(node => known.has(id(node)));
    const newLinks = children(links).filter(node => known.has(attr(node, 'destId')));
    const cached = [...(connector ? [connector.shape] : []), layers.backgroundShape, layers.textShape];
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
    const copy = (value: Element) => {
        const result = copies.get(value);
        if (!result) throw new Error('Missing SmartArt template layer');
        return result;
    };
    const insertedId = names.get(template.id);
    if (!insertedId) throw new Error('Missing SmartArt template identifier');
    const inserted: HierarchyNode = {
        id: insertedId, title: template.title, children: [], ...(parent !== undefined && { parent }), depth: (parent?.depth ?? 0) + 1,
        input: copy(template.input), presentation: copy(template.presentation),
        layers: { root: copy(layers.root), composite: copy(layers.composite), background: copy(layers.background),
            text: copy(layers.text), branch: copy(layers.branch),
            backgroundShape: copy(layers.backgroundShape), textShape: copy(layers.textShape) },
        ...optionalField('connectors', connector && { point: copy(connector.point), shape: copy(connector.shape), presentation: copy(connector.presentation) }),
    };
    points.children.push(...newPoints.map(copy));
    links.children.push(...newLinks.map(copy));
    tree.children.push(...cached.map(copy));
    const siblings = parent ? parent.children : hierarchy.roots;
    const index = command.position === 'child' ? siblings.length
        : siblings.indexOf(selected) + Number(command.position === 'after');
    if (command.position === 'parent') {
        selected.parent = inserted;
        inserted.children.push(selected);
        siblings.splice(index,1,inserted);
    } else siblings.splice(index,0,inserted);
    if (atRoot) siblings.forEach((node,i) => {
        set(node.input,'srcOrd',i);
        set(node.presentation,'srcOrd',i);
    });
    const ordered = hierarchy.roots.flatMap(orderTree);
    writeLinks(ordered);
    paintCache(hierarchy, ordered);
    return inserted.id;
}

export function deleteDiagramHierarchyNode(model: XmlNode, cache: XmlNode, size: Size, nodeId: string): void {
    if (model.kind !== 'element' || cache.kind !== 'element') throw new Error('Missing SmartArt diagram root');
    const data = model;
    const drawing = cache;
    const hierarchy = inspectHierarchy(data, drawing, size);
    const selected = hierarchy?.ordered.find(node => node.id === nodeId);
    if (!hierarchy || !selected?.parent || !selected.connectors) throw new Error('The root SmartArt node must remain in the hierarchy');
    const { parent, layers, connectors } = selected;
    parent.children.splice(parent.children.indexOf(selected), 1, ...selected.children);
    for (const child of selected.children) child.parent = parent;
    const ordered = hierarchy.roots.flatMap(orderTree);
    writeLinks(ordered);
    const removed = new Set([
        nodeId, attr(selected.input, 'parTransId'), attr(selected.input, 'sibTransId'),
        ...[layers.root, layers.composite, layers.background, layers.text, layers.branch, connectors.point].map(id),
    ]);
    const points = child(data, 'ptLst');
    const links = child(data, 'cxnLst');
    const tree = child(drawing, 'spTree');
    if (!points || !links || !tree) throw new Error('Incomplete SmartArt diagram');
    points.children = points.children.filter(item => item.kind !== 'element' || !removed.has(id(item)));
    links.children = links.children.filter(item => item.kind !== 'element'
        || !removed.has(attr(item, 'srcId')) && !removed.has(attr(item, 'destId')));
    tree.children = tree.children.filter(item => item.kind !== 'element' || !removed.has(id(item)));
    paintCache(hierarchy, ordered);
}

export function changeDiagramHierarchy(model: XmlNode, cache: XmlNode, size: Size,
    command: { nodeId: string; direction: Direction | 'earlier' | 'later' } |
        { nodeId: string; direction: 'move'; parentId:string; index?:number }): void {
    if (model.kind !== 'element' || cache.kind !== 'element') throw new Error('Missing SmartArt diagram root');
    const hierarchy = inspectHierarchy(model, cache, size);
    if (!hierarchy) throw new Error('This SmartArt layout has no compatible editable hierarchy');
    const node = hierarchy.ordered.find(item => item.id === command.nodeId);
    const direction = command.direction;
    if (direction === 'move') {
        const destination=hierarchy.ordered.find(item=>item.id===command.parentId);
        if (!node?.parent || !destination) throw new Error('Select a movable branch and a destination node');
        for (let parent:HierarchyNode|undefined=destination;parent;parent=parent.parent) {
            if (parent===node) throw new Error('A diagram branch cannot be its own ancestor');
        }
        const fits=(member:HierarchyNode,depth:number):boolean=>depth<=maxDepth&&member.children.every(n=>fits(n,depth+1));
        if (!fits(node,destination.depth+1)) throw new Error('Diagram branch exceeds the maximum depth');
        // An index is relative to the destination after removal, including
        // same-parent reordering. Validate it before touching either graph.
        const count=destination.children.length-Number(destination===node.parent);
        const index=command.index===undefined?count:command.index;
        if (!Number.isSafeInteger(index)||index<0||index>count) throw new Error('Invalid diagram branch index');
        node.parent.children.splice(node.parent.children.indexOf(node),1);
        destination.children.splice(index,0,node);
        node.parent=destination;
        const ordered=hierarchy.roots.flatMap(orderTree);
        writeLinks(ordered);
        paintCache(hierarchy,ordered);
        return;
    }
    if (direction === 'earlier' || direction === 'later') {
        const siblings = node?.parent?.children ?? hierarchy.roots;
        const current = node ? siblings.indexOf(node) : -1;
        const next = current + (direction === 'earlier' ? -1 : 1);
        if (!node || (!node.parent && !size.pptxBranchLayout) || current < 0 || next < 0 || next >= siblings.length)
            throw new Error('The selected hierarchy node cannot move in that direction');
        siblings.splice(current,1);
        siblings.splice(next,0,node);
        if (!node.parent) siblings.forEach((item,i) => {
            set(item.input,'srcOrd',i);
            set(item.presentation,'srcOrd',i);
        });
        const ordered = hierarchy.roots.flatMap(orderTree);
        writeLinks(ordered);
        paintCache(hierarchy,ordered);
        return;
    }
    if (!node || !node.parent || !['promote', 'demote'].includes(direction)) throw new Error('Select a valid SmartArt node and level operation');
    const parent = node.parent;
    const destination = moveTarget(node, direction);
    if (!destination) throw new Error('The selected SmartArt node cannot move in that direction');
    parent.children.splice(parent.children.indexOf(node), 1);
    const at = direction === 'promote' ? destination.children.indexOf(parent) + 1 : destination.children.length;
    destination.children.splice(at, 0, node);
    node.parent = destination;
    const ordered = hierarchy.roots.flatMap(orderTree);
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
    if (!rootLinks.length || (!size.pptxBranchLayout && rootLinks.length !== 1)) return;
    rootLinks.sort((a,b) => Number(attr(a,'srcOrd')) - Number(attr(b,'srcOrd')));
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
        if (!rootLinks.includes(input)) {
            const transition = attr(input, 'parTransId');
            const sibling = attr(input, 'sibTransId');
            if (!transition || !sibling || attr(byId.get(transition), 'type') !== 'parTrans' || attr(byId.get(sibling), 'type') !== 'sibTrans') return;
            const [linkPoint, extraPoint] = presents.get(transition) ?? [];
            const shape = linkPoint && shapeById.get(id(linkPoint));
            const link = linkPoint && presentationByDest.get(id(linkPoint));
            if (!linkPoint || extraPoint || !shape || !link || !geometry(frameOf(shape)) || !connectorPath(shape)) return;
            connectors = { point: linkPoint, shape, presentation: link };
        }
        models.set(pointId, { id: pointId, title: titleOf(point), children: [], input, presentation, ...(connectors !== undefined && { connectors }), depth: 0,
            layers: { root, composite, background, text: textPoint, branch, backgroundShape, textShape } });
    }
    const roots: HierarchyNode[] = [];
    for (const edge of rootLinks) {
        const root = models.get(attr(edge,'destId') ?? '');
        if (!root || attr(root.presentation,'srcId') !== id(displayRoot)) return;
        roots.push(root);
    }
    if (shapes.length !== logical.length * 3 - roots.length) return;
    for (const node of models.values()) {
        if (roots.includes(node)) continue;
        const parent = models.get(attr(node.input, 'srcId') ?? '');
        if (!parent || parent === node || !node.connectors || attr(node.presentation, 'srcId') !== id(parent.layers.branch)
            || attr(node.connectors.presentation, 'srcId') !== id(parent.layers.branch)) return;
        node.parent = parent;
        parent.children.push(node);
    }
    for (const parent of models.values()) {
        parent.children.sort((a, b) => Number(attr(a.input, 'srcOrd')) - Number(attr(b.input, 'srcOrd')));
    }
    const ordered = roots.flatMap(orderTree);
    if (ordered.length !== models.size || ordered.some(item => item.depth > maxDepth)) return;
    return { roots, ordered, size };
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

function canNest(node: HierarchyNode): boolean {
    return node.depth < maxDepth && node.children.every(canNest);
}

function moveTarget(node: HierarchyNode, direction: Direction): HierarchyNode | undefined {
    if (!node.parent) return;
    if (direction === 'promote') return node.parent.parent;
    const sibling = node.parent.children[node.parent.children.indexOf(node) - 1];
    if (!sibling) return;
    return canNest(node) ? sibling : undefined;
}

function writeLinks(list: HierarchyNode[]): void {
    const styleGroups = new Map<string, Element[]>();
    function register(point: Element, name: string, style?: string): void {
        const properties = prop(point);
        if (!properties) throw new Error('Missing SmartArt presentation properties');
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

const branchNames = ['std', 'hang', 'l', 'r'] as const;
type BranchStyle = typeof branchNames[number];
function branchStyle(node: HierarchyNode): BranchStyle {
    const value = attr(child(child(prop(node.layers.branch), 'presLayoutVars'), 'hierBranch'), 'val');
    return branchNames.find(name => name === value) ?? 'std';
}

export function setPptxDiagramBranchLayout(model: Element, cache: Element, size: Size, nodeId: string,
    style: BranchStyle): boolean {
    const hierarchy = inspectHierarchy(model, cache, size);
    const node = hierarchy?.ordered.find(item => item.id === nodeId);
    if (!hierarchy || !node?.children.length || !size.pptxBranchLayout || !branchNames.includes(style))
        throw new Error('Select a SmartArt parent with subordinates and a supported branch layout');
    if (branchStyle(node) === style) return false;
    const root = prop(node.layers.branch);
    if (!root) throw new Error('Missing SmartArt branch properties');
    const d = (name: string) => element(ooxmlName(root.name.prefix, name, root.name.namespaceUri));
    let variables = child(root, 'presLayoutVars');
    if (!variables) {
        variables = d('presLayoutVars');
        root.children.unshift(variables);
    }
    let property = child(variables, 'hierBranch');
    if (!property) {
        property = d('hierBranch');
        const tail = variables.children.findIndex(item => item.kind === 'element'
            && ['animOne','animLvl','resizeHandles'].includes(item.name.localName));
        variables.children.splice(tail < 0 ? variables.children.length : tail, 0, property);
    }
    set(property, 'val', style);
    paintCache(hierarchy, hierarchy.ordered);
    return true;
}

// Measure each subtree in card units before fitting it to the frame. Hanging
// branches reserve a central corridor and each row fits its deepest descendant.
function branchFrames(hierarchy: Hierarchy): Map<HierarchyNode, Box> {
    type Grid = { left: number; right: number; rows: number; cells: Map<HierarchyNode, [number, number]> };
    function arrange(node: HierarchyNode): Grid {
        const cells: Grid['cells'] = new Map([[node, [0,0]]]);
        const style = branchStyle(node);
        const blocks = node.children.map(arrange);
        const shift = (block: Grid, x: number, y: number) => {
            for (const [key,[u,v]] of block.cells) cells.set(key,[u+x,v+y]);
        };
        if (style === 'std') {
            let cursor = 0;
            const centers = blocks.map(block => {
                const x = cursor - block.left;
                cursor = x + block.right;
                return x;
            });
            const middle = blocks.length ? (itemAt(centers, 0) + itemAt(centers, centers.length - 1)) / 2 : 0;
            blocks.forEach((block,i) => shift(block, itemAt(centers, i) - middle, 1));
        } else {
            const lanes = style === 'hang' ? 2 : 1;
            let row = 1;
            for (let i=0; i<blocks.length; i+=lanes) {
                const line = blocks.slice(i,i+lanes);
                line.forEach((block,index) => {
                    const left = style === 'l' || (style === 'hang' && !index);
                    shift(block, left ? -0.18 - block.right : 0.18 - block.left, row);
                });
                row += Math.max(...line.map(item => item.rows));
            }
        }
        const points = [...cells.values()];
        return { cells, left: Math.min(...points.map(([x]) => x)) - 0.5,
            right: Math.max(...points.map(([x]) => x)) + 0.5, rows: Math.max(...points.map(([,y]) => y)) + 1 };
    }
    const { width, height } = hierarchy.size;
    const grids = hierarchy.roots.map(arrange);
    const grid: Grid = {left:0,right:0,rows:0,cells:new Map<HierarchyNode, [number, number]>()};
    for (const block of grids) {
        for (const [node,[x,y]] of block.cells) grid.cells.set(node,[grid.right+x-block.left,y]);
        grid.right += block.right - block.left;
        grid.rows = Math.max(grid.rows,block.rows);
    }
    const pitch = 0.94 * width / (grid.right - grid.left);
    const row = 0.9 * height / grid.rows;
    const card = { width: Math.min(pitch * 0.85, width * 0.29), height: Math.min(row * 0.69, height * 0.23) };
    return new Map([...grid.cells].map(([node,[x,y]]) => [node, { ...card,
        x: 0.03 * width + (x-grid.left) * pitch - card.width / 2,
        y: 0.05 * height + y * row }]));
}

function paintCache(hierarchy: Hierarchy, ordered: HierarchyNode[]): void {
    const { width, height } = hierarchy.size;
    const leaves = ordered.filter(node => !node.children.length).length;
    const depth = Math.max(...ordered.map(node => node.depth));
    const pitch = width * 0.94 / leaves;
    const row = height * 0.9 / depth;
    const boxSize = { width: Math.min(pitch * 0.85, width * 0.29), height: Math.min(row * 0.69, height * 0.23) };
    const custom = hierarchy.size.pptxBranchLayout && ordered.some(item => item.children.length && branchStyle(item) !== 'std');
    const frames = custom ? branchFrames(hierarchy) : new Map<HierarchyNode, Box>();
    let cursor = width * 0.03 + pitch / 2;
    function layout(node: HierarchyNode): number {
        let center: number;
        if (node.children.length) {
            const x = node.children.map(layout);
            center = (itemAt(x, 0) + itemAt(x, x.length - 1)) / 2;
        } else {
            center = cursor;
            cursor += pitch;
        }
        frames.set(node, { ...boxSize, x: center - boxSize.width / 2, y: height * 0.05 + row * (node.depth - 1) });
        return center;
    }
    if (!custom) hierarchy.roots.forEach(layout);
    for (const node of ordered) {
        const bounds = frames.get(node);
        if (!bounds) throw new Error('Missing SmartArt frame');
        place(frameOf(node.layers.backgroundShape), bounds);
        place(frameOf(node.layers.textShape), bounds);
        place(textFrame(node.layers.textShape), { x: bounds.x + 0.04 * bounds.width, y: bounds.y + 0.04 * bounds.height,
            width: bounds.width * 0.92, height: bounds.height * 0.92 });
        if (node.parent && node.connectors) {
            const parent = frames.get(node.parent);
            if (!parent) throw new Error('Missing parent SmartArt frame');
            paintConnector(node.connectors.shape, parent, bounds, custom && branchStyle(node.parent) !== 'std');
        }
    }
}

function connectorPath(shape: Element): Element | undefined {
    return child(child(child(child(shape, 'spPr'), 'custGeom'), 'pathLst'), 'path');
}

function paintConnector(shape: Element, parent: Box, child: Box, hanging = false): void {
    const ax = parent.x + parent.width / 2;
    const bx = hanging ? (child.x < ax ? child.x + child.width : child.x) : child.x + child.width / 2;
    const y = parent.y + parent.height;
    const dx = Math.abs(ax - bx), dy = child.y + (hanging ? child.height / 2 : 0) - y;
    const padding = 12_700;
    const x = Math.min(ax, bx) - padding;
    place(frameOf(shape), { x, y, width: dx + padding * 2, height: dy });
    const path = connectorPath(shape);
    if (!path) throw new Error('Missing SmartArt connector path');
    set(path, 'w', Math.round(dx + padding * 2));
    set(path, 'h', Math.round(dy));
    const q = (name: string) => ooxmlName(path.name.prefix, name, path.name.namespaceUri);
    const vertices: [number, number][] = hanging ? [[ax-x, 0], [ax-x, dy], [bx-x, dy]]
        : [[ax-x, 0], [ax-x, dy/2], [bx-x, dy/2], [bx-x, dy]];
    path.children = vertices.map(([px, py], index) => element(q(index === 0 ? 'moveTo' : 'lnTo'), [], [element(q('pt'), [
        { name: ooxmlName('', 'x', ''), value: String(Math.round(px)) },
        { name: ooxmlName('', 'y', ''), value: String(Math.round(py)) },
    ])]));
}
