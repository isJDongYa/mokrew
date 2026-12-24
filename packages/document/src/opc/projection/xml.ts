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
import type { OfficePackage, Relationship, XmlNode } from '../ooxml/officeTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '../ooxml/types.js';
import * as path from 'node:path';
import { parseOoxmlXml, } from '../ooxml/index.js';
export function parseXmlDocument(xml: string): XmlNode {
    return projectOoxmlXmlDocument(parseOoxmlXml(xml));
}
export function projectOoxmlXmlDocument(document: OoxmlXmlDocument): XmlNode {
    return {
        name: '#document',
        attributes: {},
        children: document.children
            .filter((node) => node.kind === 'element')
            .map(projectXmlElement),
        text: directXmlText(document.children),
    };
}
function projectXmlElement(element: OoxmlXmlElement): XmlNode {
    return {
        name: element.name.qualifiedName,
        attributes: Object.fromEntries(element.attributes.map((attribute) => [
            attribute.name.qualifiedName,
            attribute.value,
        ])),
        children: element.children
            .filter((node) => node.kind === 'element')
            .map(projectXmlElement),
        text: directXmlText(element.children),
    };
}
function directXmlText(nodes: readonly OoxmlXmlNode[]): string {
    return nodes.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('');
}
export function localName(name: string): string {
    const separatorIndex = name.lastIndexOf(':');
    return separatorIndex >= 0 ? name.slice(separatorIndex + 1) : name;
}
export function getAttribute(node: XmlNode | null | undefined, name: string): string | undefined {
    if (!node) {
        return undefined;
    }
    if (node.attributes[name] !== undefined) {
        return node.attributes[name];
    }
    const match = Object.entries(node.attributes).find(([key]) => localName(key) === name);
    return match?.[1];
}
export function getRelationshipId(node: XmlNode | null | undefined): string | undefined {
    return node?.attributes['r:id'] ?? getAttribute(node, 'id');
}
export function getChildren(node: XmlNode | null | undefined, childName?: string): XmlNode[] {
    if (!node) {
        return [];
    }
    return childName
        ? node.children.filter((child) => localName(child.name) === childName)
        : node.children;
}
export function getChild(node: XmlNode | null | undefined, childName: string): XmlNode | null {
    return getChildren(node, childName)[0] ?? null;
}
export function findDescendant(node: XmlNode | null | undefined, descendantName: string): XmlNode | null {
    if (!node) {
        return null;
    }
    for (const child of node.children) {
        if (localName(child.name) === descendantName) {
            return child;
        }
        const nested = findDescendant(child, descendantName);
        if (nested) {
            return nested;
        }
    }
    return null;
}
export function findDescendants(node: XmlNode | null | undefined, descendantName: string): XmlNode[] {
    if (!node) {
        return [];
    }
    const matches: XmlNode[] = [];
    for (const child of node.children) {
        if (localName(child.name) === descendantName) {
            matches.push(child);
        }
        matches.push(...findDescendants(child, descendantName));
    }
    return matches;
}
export function textContent(node: XmlNode | null | undefined): string {
    if (!node) {
        return '';
    }
    return `${node.text}${node.children.map((child) => textContent(child)).join('')}`;
}
type XmlSource = Pick<OfficePackage<OoxmlXmlDocument | { tree: OoxmlXmlDocument }>,
    'peekXmlTree' | 'readXmlPart' | 'hasPart' | 'readText' | 'resolvePartPath'>;
export function parseXmlPart(pkg: XmlSource, partPath: string): XmlNode | null {
    const tree = pkg.peekXmlTree?.(partPath);
    if (tree) return projectOoxmlXmlDocument(tree);
    if (pkg.readXmlPart && pkg.hasPart(partPath)) {
        const tree = pkg.readXmlPart(partPath);
        if (tree) return projectOoxmlXmlDocument('tree' in tree ? tree.tree : tree);
    }
    const xml = pkg.readText(partPath);
    return xml ? parseXmlDocument(xml) : null;
}
export function parseRelationships(pkg: XmlSource & Pick<OfficePackage, 'partTypes'>, sourcePartPath: string): Map<string, Relationship> {
    const normalizedSourcePartPath = normalizePartPath(sourcePartPath);
    const relsPath = normalizedSourcePartPath
        ? normalizePartPath(path.posix.join(path.posix.dirname(normalizedSourcePartPath), '_rels', `${path.posix.basename(normalizedSourcePartPath)}.rels`))
        : '_rels/.rels';
    const relsDocument = parseXmlPart(pkg, relsPath);
    const relationships = new Map<string, Relationship>();
    if (!relsDocument) {
        return relationships;
    }
    for (const relationshipNode of findDescendants(relsDocument, 'Relationship')) {
        const id = getAttribute(relationshipNode, 'Id') ?? '';
        const target = getAttribute(relationshipNode, 'Target') ?? '';
        if (!id || !target) {
            continue;
        }
        const targetMode = getAttribute(relationshipNode, 'TargetMode');
        const resolved = targetMode === 'External' ? target : resolveRelationshipTarget(normalizedSourcePartPath, target);
        relationships.set(id, {
            id,
            type: getAttribute(relationshipNode, 'Type') ?? '',
            target: targetMode === 'External' ? resolved : pkg.resolvePartPath?.(resolved) ?? resolved,
            ...(targetMode !== undefined && { targetMode }),
        });
    }
    return relationships;
}
export function resolveOfficeDocumentPart(pkg: OfficePackage, fallbackPartPath: string): string {
    const rootRelationships = parseRelationships(pkg, '');
    const officeDocumentRelationship = Array.from(rootRelationships.values()).find((relationship) => relationship.type.endsWith('/officeDocument'));
    return officeDocumentRelationship?.target && pkg.hasPart(officeDocumentRelationship.target)
        ? officeDocumentRelationship.target
        : fallbackPartPath;
}
export function resolveRelationshipTarget(sourcePartPath: string, target: string): string {
    const normalizedTarget = target.replace(/\\/g, '/');
    if (/^[a-z]+:/i.test(normalizedTarget)) {
        return normalizedTarget;
    }
    if (normalizedTarget.startsWith('/')) {
        return normalizePartPath(normalizedTarget.slice(1));
    }
    const baseDirectory = sourcePartPath ? path.posix.dirname(sourcePartPath) : '';
    return normalizePartPath(path.posix.join(baseDirectory, normalizedTarget));
}
export function normalizePartPath(partPath: string): string {
    const normalized = path.posix.normalize(partPath.replace(/\\/g, '/').replace(/^\/+/, ''));
    if (!normalized || normalized === '.' || normalized.startsWith('../') || normalized === '..') {
        return '';
    }
    return normalized;
}
