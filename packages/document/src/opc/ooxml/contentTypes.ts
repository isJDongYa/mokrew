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
import type {
  NormalizedContentTypeUpdate, OoxmlContentTypeUpdate, OoxmlContentTypeUpdateReceipt, OoxmlDraftEntries,
  OoxmlXmlElement,
} from './types.js';
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '../opc/package.js';
import { normalizePartPath } from '../projection/pathUtils.js';
import { OOXML_NAMESPACE } from './namespaces.js';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from './xmlAst.js';
import type { OoxmlPartDrafts } from './xmlAst.js';
export function updateOoxmlContentTypes(entries: OoxmlDraftEntries, update: OoxmlContentTypeUpdate, xmlParts?: OoxmlPartDrafts): OoxmlContentTypeUpdateReceipt {
    const normalized = normalizeUpdate(update);
    const partPath = '[Content_Types].xml';
    const document = xmlParts ? xmlParts.read(partPath) : parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== OOXML_NAMESPACE.contentTypes || root.name.localName !== 'Types') {
        throw new Error('OPC content types root is missing or uses the wrong namespace');
    }
    const defaults = indexDeclarations(root, 'Default', 'Extension');
    const overrides = indexDeclarations(root, 'Override', 'PartName');
    const added = new Set<string>();
    const updated = new Set<string>();
    const removed = new Set<string>();
    for (const [extension, contentType] of normalized.defaults) {
        applyDeclaration(root, defaults, 'Default', 'Extension', extension, contentType, added, updated, removed);
    }
    for (const [normalizedPart, contentType] of normalized.overrides) {
        const partName = `/${normalizedPart}`;
        applyDeclaration(root, overrides, 'Override', 'PartName', partName, contentType, added, updated, removed);
    }
    if (update.cleanupOrphans) {
        for (const [partName, element] of [...overrides]) {
            const normalizedPart = normalizedOverridePath(partName);
            if (!(xmlParts ?? entries).has(normalizedPart)) {
                removeElement(root, element);
                overrides.delete(partName);
                if (added.delete(partName)) {
                    updated.delete(partName);
                }
                else {
                    removed.add(partName);
                }
            }
        }
    }
    if (update.cleanupUnusedDefaults) {
        const usedExtensions = packageExtensions(xmlParts ?? entries);
        for (const [extension, element] of [...defaults]) {
            if (!usedExtensions.has(extension.toLowerCase())) {
                removeElement(root, element);
                defaults.delete(extension);
                if (added.delete(extension)) {
                    updated.delete(extension);
                }
                else {
                    removed.add(extension);
                }
            }
        }
    }
    const receipt = Object.freeze({
        changed: added.size > 0 || updated.size > 0 || removed.size > 0,
        added: Object.freeze([...added].sort()),
        updated: Object.freeze([...updated].sort()),
        removed: Object.freeze([...removed].sort()),
    });
    if (receipt.changed) {
        if (xmlParts) xmlParts.write(partPath, document);
        else writeArchiveText(entries, partPath, serializeOoxmlXml(document));
    }
    return receipt;
}
function normalizeUpdate(update: OoxmlContentTypeUpdate): NormalizedContentTypeUpdate {
    const defaults = new Map<string, string | null>();
    for (const [rawExtension, contentType] of Object.entries(update.defaults ?? {})) {
        const extension = rawExtension.trim().toLowerCase();
        if (!extension || extension.includes('.') || !/^[a-z0-9][a-z0-9_-]*$/u.test(extension)) {
            throw new TypeError(`OPC Default extension is invalid: ${rawExtension}`);
        }
        defaults.set(extension, contentType === null ? null : validatedContentType(contentType));
    }
    const overrides = new Map<string, string | null>();
    for (const [rawPartPath, contentType] of Object.entries(update.overrides ?? {})) {
        const withoutLeadingSlash = rawPartPath.replace(/^\/+/, '');
        const normalizedPartPath = normalizePartPath(rawPartPath);
        if (!normalizedPartPath
            || normalizedPartPath !== withoutLeadingSlash
            || rawPartPath.includes('\\')
            || rawPartPath.includes('?')
            || rawPartPath.includes('#')) {
            throw new TypeError(`OPC Override part path is invalid: ${rawPartPath}`);
        }
        overrides.set(normalizedPartPath, contentType === null ? null : validatedContentType(contentType));
    }
    return { defaults, overrides };
}
function validatedContentType(contentType: string): string {
    const value = contentType.trim();
    if (!/^[A-Za-z0-9!#$&^_.+-]+\/[A-Za-z0-9!#$&^_.+-]+(?:\s*;\s*[A-Za-z0-9!#$&^_.+-]+=(?:"[^"]*"|[^\s;]+))*$/u.test(value)) {
        throw new TypeError(`OPC Content type is invalid: ${contentType}`);
    }
    return value;
}
function indexDeclarations(root: OoxmlXmlElement, localName: 'Default' | 'Override', keyAttribute: 'Extension' | 'PartName'): Map<string, OoxmlXmlElement> {
    const declarations = new Map<string, OoxmlXmlElement>();
    for (const element of childOoxmlElements(root, OOXML_NAMESPACE.contentTypes, localName)) {
        const rawKey = getOoxmlAttribute(element, undefined, keyAttribute) ?? '';
        const key = localName === 'Default' ? rawKey.trim().toLowerCase() : `/${normalizedOverridePath(rawKey)}`;
        if (!key || declarations.has(key))
            throw new Error(`Duplicate or invalid OPC ${localName} declaration: ${rawKey}`);
        declarations.set(key, element);
    }
    return declarations;
}
function normalizedOverridePath(partName: string): string {
    const normalized = normalizePartPath(partName);
    if (!partName.startsWith('/') || !normalized)
        throw new Error(`OPC Override PartName is invalid: ${partName}`);
    return normalized;
}
function applyDeclaration(root: OoxmlXmlElement, declarations: Map<string, OoxmlXmlElement>, localName: 'Default' | 'Override', keyAttribute: 'Extension' | 'PartName', key: string, contentType: string | null, added: Set<string>, updated: Set<string>, removed: Set<string>): void {
    const existing = declarations.get(key);
    if (contentType === null) {
        if (!existing)
            return;
        removeElement(root, existing);
        declarations.delete(key);
        removed.add(key);
        return;
    }
    if (existing) {
        const previous = getOoxmlAttribute(existing, undefined, 'ContentType');
        if (previous !== contentType) {
            setOoxmlAttribute(existing, ooxmlName('', 'ContentType', ''), contentType);
            updated.add(key);
        }
        return;
    }
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, OOXML_NAMESPACE.contentTypes), [
        { name: ooxmlName('', keyAttribute, ''), value: key },
        { name: ooxmlName('', 'ContentType', ''), value: contentType },
    ]);
    const insertionIndex = lastDeclarationIndex(root, localName) + 1;
    root.children.splice(insertionIndex, 0, element);
    declarations.set(key, element);
    added.add(key);
}
function lastDeclarationIndex(root: OoxmlXmlElement, localName: 'Default' | 'Override'): number {
    let index = -1;
    for (let current = 0; current < root.children.length; current += 1) {
        const node = itemAt(root.children, current);
        if (node.kind !== 'element' || node.name.namespaceUri !== OOXML_NAMESPACE.contentTypes)
            continue;
        if (localName === 'Default' && node.name.localName === 'Default')
            index = current;
        if (localName === 'Override' && (node.name.localName === 'Default' || node.name.localName === 'Override'))
            index = current;
    }
    return index;
}
function removeElement(root: OoxmlXmlElement, element: OoxmlXmlElement): void {
    const index = root.children.indexOf(element);
    if (index >= 0)
        root.children.splice(index, 1);
}
function packageExtensions(entries: Pick<OoxmlPartDrafts, 'keys'>): ReadonlySet<string> {
    const extensions = new Set<string>();
    for (const partPath of entries.keys()) {
        if (partPath === '[Content_Types].xml')
            continue;
        const extension = path.posix.extname(partPath).slice(1).toLowerCase();
        if (extension)
            extensions.add(extension);
    }
    return extensions;
}
