// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/projection/xml.mjs
import * as path from 'node:path';
import { parseOoxmlXml, } from '../ooxml/index.js';
export function parseXmlDocument(xml) {
    return projectOoxmlXmlDocument(parseOoxmlXml(xml));
}
export function decodeXmlEntities(value) {
    return value.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_match, entity) => {
        if (entity === 'amp')
            return '&';
        if (entity === 'lt')
            return '<';
        if (entity === 'gt')
            return '>';
        if (entity === 'quot')
            return '"';
        if (entity === 'apos')
            return "'";
        if (entity.startsWith('#x')) {
            return String.fromCodePoint(Number.parseInt(entity.slice(2), 16));
        }
        if (entity.startsWith('#')) {
            return String.fromCodePoint(Number.parseInt(entity.slice(1), 10));
        }
        return '';
    });
}
export function projectOoxmlXmlDocument(document) {
    return {
        name: '#document',
        attributes: {},
        children: document.children
            .filter((node) => node.kind === 'element')
            .map(projectXmlElement),
        text: directXmlText(document.children),
    };
}
function projectXmlElement(element) {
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
function directXmlText(nodes) {
    return nodes.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('');
}
export function localName(name) {
    const separatorIndex = name.lastIndexOf(':');
    return separatorIndex >= 0 ? name.slice(separatorIndex + 1) : name;
}
export function getAttribute(node, name) {
    if (!node) {
        return undefined;
    }
    if (node.attributes[name] !== undefined) {
        return node.attributes[name];
    }
    const match = Object.entries(node.attributes).find(([key]) => localName(key) === name);
    return match?.[1];
}
export function getRelationshipId(node) {
    return node?.attributes['r:id'] ?? getAttribute(node, 'id');
}
export function getChildren(node, childName) {
    if (!node) {
        return [];
    }
    return childName
        ? node.children.filter((child) => localName(child.name) === childName)
        : node.children;
}
export function getChild(node, childName) {
    return getChildren(node, childName)[0] ?? null;
}
export function findDescendant(node, descendantName) {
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
export function findDescendants(node, descendantName) {
    if (!node) {
        return [];
    }
    const matches = [];
    for (const child of node.children) {
        if (localName(child.name) === descendantName) {
            matches.push(child);
        }
        matches.push(...findDescendants(child, descendantName));
    }
    return matches;
}
export function textContent(node) {
    if (!node) {
        return '';
    }
    return `${node.text}${node.children.map((child) => textContent(child)).join('')}`;
}
export function parseXmlPart(pkg, partPath) {
    const xml = pkg.readText(partPath);
    return xml ? parseXmlDocument(xml) : null;
}
export function parseRelationships(pkg, sourcePartPath) {
    const normalizedSourcePartPath = normalizePartPath(sourcePartPath);
    const relsPath = normalizedSourcePartPath
        ? normalizePartPath(path.posix.join(path.posix.dirname(normalizedSourcePartPath), '_rels', `${path.posix.basename(normalizedSourcePartPath)}.rels`))
        : '_rels/.rels';
    const relsDocument = parseXmlPart(pkg, relsPath);
    const relationships = new Map();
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
            targetMode,
        });
    }
    return relationships;
}
export function resolveOfficeDocumentPart(pkg, fallbackPartPath) {
    const rootRelationships = parseRelationships(pkg, '');
    const officeDocumentRelationship = Array.from(rootRelationships.values()).find((relationship) => relationship.type.endsWith('/officeDocument'));
    return officeDocumentRelationship?.target && pkg.hasPart(officeDocumentRelationship.target)
        ? officeDocumentRelationship.target
        : fallbackPartPath;
}
export function resolveRelationshipTarget(sourcePartPath, target) {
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
export function normalizePartPath(partPath) {
    const normalized = path.posix.normalize(partPath.replace(/\\/g, '/').replace(/^\/+/, ''));
    if (!normalized || normalized === '.' || normalized.startsWith('../') || normalized === '..') {
        return '';
    }
    return normalized;
}
