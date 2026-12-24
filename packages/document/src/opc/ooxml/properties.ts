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
import type {
  OoxmlCustomPropertyMutation, OoxmlCustomPropertyType, OoxmlDraftEntries, OoxmlPackagePropertyUpdate,
  OoxmlPackagePropertyUpdateReceipt, OoxmlRelationshipMutation, OoxmlSimplePropertyValue,
  OoxmlXmlDocument, OoxmlXmlElement, PropertyKind,
} from './types.js';
import { checkPropertyScalar, validPropertyDate } from './propertyValues.js';
export { validPropertyDate } from './propertyValues.js';
import { readArchiveText, writeArchiveText } from '../opc/package.js';
import { updateOoxmlContentTypes } from './contentTypes.js';
import { parseOoxmlPackageModel } from './packageModel.js';
import { updateOoxmlRelationships } from './relationships.js';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from './xmlAst.js';
import type { OoxmlPartDrafts } from './xmlAst.js';
const CORE_NAMESPACE = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const DC_NAMESPACE = 'http://purl.org/dc/elements/1.1/';
const DCTERMS_NAMESPACE = 'http://purl.org/dc/terms/';
const DCMITYPE_NAMESPACE = 'http://purl.org/dc/dcmitype/';
const XSI_NAMESPACE = 'http://www.w3.org/2001/XMLSchema-instance';
const STRICT_EXTENDED_NAMESPACE = 'http://purl.oclc.org/ooxml/officeDocument/extendedProperties';
const EXTENDED_NAMESPACE = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const CUSTOM_NAMESPACE = 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const CUSTOM_VALUE_NAMESPACE = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const STRICT_CUSTOM_NAMESPACE = 'http://purl.oclc.org/ooxml/officeDocument/customProperties';
const STRICT_CUSTOM_VALUE_NAMESPACE = 'http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes';
const XMLNS_NAMESPACE = 'http://www.w3.org/2000/xmlns/';
export const CUSTOM_PROPERTY_FORMAT_ID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';
function isCustomPropertyMap(value: OoxmlPackagePropertyUpdate['custom']): value is ReadonlyMap<string, OoxmlCustomPropertyMutation | null> {
    return value instanceof Map;
}

type PropertyDraftOptions = { model?: ReturnType<typeof parseOoxmlPackageModel>; xmlParts?: OoxmlPartDrafts;
    preserveUnnamedProperties?: boolean;
    allowUnnamedCustomProperties?: boolean;
    customValue?: (name: string, namespace: string, prefix: string) => OoxmlXmlElement | undefined;
};

export function applyOoxmlCustomPropertyCommand(entries: OoxmlDraftEntries, command: Record<string, unknown>, options?: PropertyDraftOptions) {
    const { name, mutation } = normalizeOoxmlCustomPropertyCommand(command);
    return updateOoxmlPackageProperties(entries, { custom: { [name]: mutation } }, options);
}

export function normalizeOoxmlCustomPropertyCommand(command: Record<string, unknown>) {
    const name = typeof command.name === 'string' ? command.name.trim() : '';
    if (!name || Array.from(name).length > 255) throw new TypeError('请输入 1 至 255 个字符的自定义属性名称');
    const mutation = command.remove === true ? null : editableCustomValue(command.valueType, command.value);
    validateCustomPropertyName(name);
    return { name, mutation };
}

function editableCustomValue(type: unknown, value: unknown): { type: OoxmlCustomPropertyType; value: string | number | boolean } {
    if (typeof type !== 'string') throw new TypeError('请选择有效的自定义属性类型');
    if (type === 'bool' && typeof value === 'boolean') return { type, value };
    if (type === 'i4' && typeof value === 'number' && Number.isInteger(value) && value >= -2147483648 && value <= 2147483647)
        return { type, value };
    if (type === 'r8' && typeof value === 'number' && Number.isFinite(value)) return { type, value };
    if (type === 'filetime' && typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?(?:Z|[+-]\d{2}:\d{2})$/u.test(value)
        && validPropertyDate(value, 'filetime') && Number.isFinite(Date.parse(value))) return { type, value: new Date(value).toISOString() };
    if ((type === 'lpwstr' || type === 'lpstr' || type === 'bstr') && typeof value === 'string' && value.length <= 32767
        && !/[\x00-\x08\x0b\x0c\x0e-\x1f]/u.test(value)) return { type, value };
    throw new TypeError('自定义属性值与选定类型不匹配');
}

export function updateOoxmlPackageProperties(entries: OoxmlDraftEntries, update: OoxmlPackagePropertyUpdate, { model: currentModel, xmlParts, customValue, preserveUnnamedProperties, allowUnnamedCustomProperties }: PropertyDraftOptions = {}): OoxmlPackagePropertyUpdateReceipt {
    const propertyEntries: Parameters<typeof validatePropertyUpdate>[0] = {
        core: Object.entries(update.core ?? {}),
        extended: Object.entries(update.extended ?? {}),
        custom: isCustomPropertyMap(update.custom) ? [...update.custom] : Object.entries(update.custom ?? {}),
    };
    validatePropertyUpdate(propertyEntries);
    const model = currentModel ?? parseOoxmlPackageModel(entries, { allowEquivalentDefaults: true, ...optionalField('allowUnnamedCustomProperties', allowUnnamedCustomProperties) });
    const changedParts = new Set<string>();
    const kinds: PropertyKind[] = ['core', 'extended', 'custom'];
    const requestedKinds = kinds.filter(kind => propertyEntries[kind].length > 0);
    const paths: Partial<Record<PropertyKind, string>> = { ...model.propertyParts };
    const relationshipMutations: OoxmlRelationshipMutation[] = [];
    const contentTypeOverrides: Record<string, string> = {};
    const usedRelationshipIds = new Set(model.relationshipSets.find(({ sourcePart }) => sourcePart === '')?.relationships.map(({ id }) => id) ?? []);
    const relationshipBase = officeDocumentRelationshipBase(model);
    for (const kind of requestedKinds) {
        if (paths[kind] || propertyEntries[kind].every(([, value]) => value === null))
            continue;
        const partPath = uniquePropertyPartPath(xmlParts ?? entries, kind);
        paths[kind] = partPath;
        const empty = emptyPropertyDocument(kind, relationshipBase.startsWith('http://purl.oclc.org/'));
        if (xmlParts) xmlParts.write(partPath, empty);
        else writeArchiveText(entries, partPath, serializeOoxmlXml(empty));
        changedParts.add(partPath);
        contentTypeOverrides[partPath] = propertyContentType(kind);
        relationshipMutations.push(Object.freeze({
            id: uniqueRelationshipId(usedRelationshipIds, kind),
            type: propertyRelationshipType(kind, relationshipBase),
            target: `/${partPath}`,
            targetMode: 'Internal',
        }));
    }
    if (Object.keys(contentTypeOverrides).length > 0) {
        const receipt = updateOoxmlContentTypes(entries, { overrides: contentTypeOverrides }, xmlParts);
        if (receipt.changed)
            changedParts.add('[Content_Types].xml');
    }
    if (relationshipMutations.length > 0) {
        const receipt = updateOoxmlRelationships(entries, '', { upsert: relationshipMutations }, xmlParts);
        for (const partPath of receipt.changedParts)
            changedParts.add(partPath);
    }
    if (update.core && paths.core && editCoreProperties(entries, paths.core, update.core, xmlParts))
        changedParts.add(paths.core);
    if (update.extended && paths.extended && editExtendedProperties(entries, paths.extended, update.extended, xmlParts)) {
        changedParts.add(paths.extended);
    }
    if (propertyEntries.custom.length && paths.custom && editCustomProperties(entries, paths.custom, propertyEntries.custom, xmlParts, customValue, preserveUnnamedProperties || allowUnnamedCustomProperties))
        changedParts.add(paths.custom);
    return Object.freeze({
        changed: changedParts.size > 0,
        changedParts: Object.freeze([...changedParts].sort()),
    });
}
function editCoreProperties(entries: OoxmlDraftEntries, partPath: string, update: Readonly<Record<string, string | null>>, xmlParts: OoxmlPartDrafts | undefined): boolean {
    return editSimpleProperties(entries, partPath, CORE_NAMESPACE, 'coreProperties', update, (name) => {
        if (name === 'created' || name === 'modified') {
            return {
                prefix: 'dcterms',
                namespaceUri: DCTERMS_NAMESPACE,
                attributes: [{ name: ooxmlName('xsi', 'type', XSI_NAMESPACE), value: 'dcterms:W3CDTF' }],
            };
        }
        if (new Set(['creator', 'description', 'identifier', 'language', 'subject', 'title']).has(name)) {
            return { prefix: 'dc', namespaceUri: DC_NAMESPACE, attributes: [] };
        }
        return { prefix: 'cp', namespaceUri: CORE_NAMESPACE, attributes: [] };
    }, xmlParts);
}
function editExtendedProperties(entries: OoxmlDraftEntries, partPath: string, update: Readonly<Record<string, OoxmlSimplePropertyValue>>, xmlParts: OoxmlPartDrafts | undefined): boolean {
    return editSimpleProperties(entries, partPath, EXTENDED_NAMESPACE, 'Properties', update, () => ({
        prefix: '', namespaceUri: EXTENDED_NAMESPACE, attributes: [],
    }), xmlParts);
}
function editSimpleProperties(entries: OoxmlDraftEntries, partPath: string, rootNamespace: string, rootLocalName: string, update: Readonly<Record<string, OoxmlSimplePropertyValue>>, nameProfile: (name: string) => {
    prefix: string;
    namespaceUri: string;
    readonly attributes: OoxmlXmlElement['attributes'];
  }, xmlParts: OoxmlPartDrafts | undefined): boolean {
    const document = xmlParts ? xmlParts.read(partPath) : parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const actual = document.children.find(node => node.kind === 'element')?.name.namespaceUri;
    if (rootNamespace === EXTENDED_NAMESPACE && actual === STRICT_EXTENDED_NAMESPACE)
        rootNamespace = actual;
    const root = propertyRoot(document, rootNamespace, rootLocalName, partPath);
    let changed = false;
    for (const [name, value] of Object.entries(update)) {
        const profile = nameProfile(name);
        if (profile.namespaceUri === EXTENDED_NAMESPACE) {
            profile.namespaceUri = rootNamespace;
            profile.prefix = root.name.prefix;
        }
        const existing = childOoxmlElements(root, profile.namespaceUri, name)[0];
        if (value === null) {
            if (existing) {
                removeElement(root, existing);
                changed = true;
            }
            continue;
        }
        const text = simplePropertyText(value);
        if (existing) {
            const currentText = elementText(existing);
            if (currentText !== text || existing.children.some((node) => node.kind === 'element')) {
                existing.children = [{ kind: 'text', value: text }];
                changed = true;
            }
            continue;
        }
        // A source can declare Dublin Core prefixes only on a sibling.
        // Scope new bindings locally and never overwrite the root namespace.
        const bindings: [string, string][] = [[profile.prefix, profile.namespaceUri], ...profile.attributes.map(({name}): [string, string] => [name.prefix, name.namespaceUri])];
        for (const [prefix, uri] of bindings) {
            if (prefix && getOoxmlAttribute(root, XMLNS_NAMESPACE, prefix) !== uri)
                profile.attributes.push({ name: ooxmlName('xmlns', prefix, XMLNS_NAMESPACE), value: uri });
        }
        root.children.push(ooxmlElement(ooxmlName(profile.prefix, name, profile.namespaceUri), [...profile.attributes], [{ kind: 'text', value: text }]));
        changed = true;
    }
    if (changed) writePropertyPart(entries, partPath, document, xmlParts);
    return changed;
}
function editCustomProperties(entries: OoxmlDraftEntries, partPath: string, update: [string, OoxmlCustomPropertyMutation | null][], xmlParts: OoxmlPartDrafts | undefined, customValue: PropertyDraftOptions['customValue'], preserveUnnamedProperties = false): boolean {
    const document = xmlParts ? xmlParts.read(partPath) : parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find(node => node.kind === 'element');
    const namespace = root?.name.namespaceUri;
    if (root?.name.localName !== 'Properties' || namespace !== CUSTOM_NAMESPACE && namespace !== STRICT_CUSTOM_NAMESPACE) {
        throw new Error('OOXML custom property root is invalid: ' + partPath);
    }
    const valueNamespace = namespace === STRICT_CUSTOM_NAMESPACE ? STRICT_CUSTOM_VALUE_NAMESPACE : CUSTOM_VALUE_NAMESPACE;
    const properties = childOoxmlElements(root, namespace, 'property');
    const byName = new Map<string, OoxmlXmlElement>();
    let maxPropertyId = 1;
    const reservedIds = preserveUnnamedProperties ? new Set<number>() : undefined;
    for (const property of properties) {
        const name = getOoxmlAttribute(property, undefined, 'name') ?? '';
        const propertyId = Number(getOoxmlAttribute(property, undefined, 'pid'));
        if (Number.isSafeInteger(propertyId)) {
            maxPropertyId = Math.max(maxPropertyId, propertyId);
            reservedIds?.add(propertyId);
        }
        // A property can be addressed solely by its numeric pid. Reserve that
        // identifier even when only the named properties can be edited.
        if (!name && preserveUnnamedProperties && Number.isSafeInteger(propertyId)) continue;
        if (name && byName.has(name))
            throw new Error(`Duplicate or invalid OOXML custom property: ${name}`);
        if (name) byName.set(name, property);
    }
    const usedIds = new Set(properties.filter(property =>
        getOoxmlAttribute(property, '', 'fmtid')?.toUpperCase() === CUSTOM_PROPERTY_FORMAT_ID)
        .map(property => Number(getOoxmlAttribute(property, '', 'pid'))));
    const valuePrefix = () => {
        const declaration = root.attributes.find((attribute) => attribute.name.namespaceUri === XMLNS_NAMESPACE
            && attribute.name.prefix === 'xmlns' && attribute.value === valueNamespace);
        if (declaration) return declaration.name.localName;
        const used = new Set(root.attributes.filter((attribute) => attribute.name.namespaceUri === XMLNS_NAMESPACE)
            .map((attribute) => attribute.name.localName));
        let prefix = 'vt';
        for (let index = 1; used.has(prefix); index++) prefix = 'vt' + index;
        setOoxmlAttribute(root, ooxmlName('xmlns', prefix, XMLNS_NAMESPACE), valueNamespace);
        return prefix;
    };
    let changed = false;
    for (const [name, mutation] of update) {
        let existing = byName.get(name);
        if (mutation === null) {
            if (existing) {
                removeElement(root, existing);
                byName.delete(name);
                changed = true;
            }
            continue;
        }
        if (existing && mutation.propertyId !== undefined
            && Number(getOoxmlAttribute(existing, undefined, 'pid')) !== mutation.propertyId) {
            removeElement(root, existing);
            byName.delete(name);
            existing = undefined;
            changed = true;
        }
        const text = customPropertyText(mutation);
        const structured = customValue?.(name, valueNamespace, valuePrefix());
        if (existing) {
            const valueElement = childOoxmlElements(existing)[0];
            if (structured || !valueElement
                || valueElement.name.namespaceUri !== valueNamespace
                || valueElement.name.localName !== mutation.type
                || elementText(valueElement) !== text) {
                existing.children = [structured ?? customValueElement(mutation.type, text, valueNamespace, valuePrefix())];
                changed = true;
            }
            continue;
        }
        let propertyId = mutation.propertyId ?? maxPropertyId + 1;
        // CT_Property.pid is a signed int. Reuse an unoccupied positive id if
        // the last authored property already holds the largest allowed value.
        if (reservedIds && mutation.propertyId === undefined && propertyId > 2147483647) {
            propertyId = 2;
            while (reservedIds.has(propertyId)) propertyId++;
            if (propertyId > 2147483647) throw new RangeError('No free custom property id');
        }
        reservedIds?.add(propertyId);
        if (propertyId > 2_147_483_647 || usedIds.has(propertyId))
            throw new RangeError('Duplicate or out-of-range OOXML custom property ID: ' + propertyId);
        usedIds.add(propertyId);
        maxPropertyId = Math.max(maxPropertyId, propertyId);
        const property = ooxmlElement(ooxmlName(root.name.prefix, 'property', namespace), [
            { name: ooxmlName('', 'fmtid', ''), value: CUSTOM_PROPERTY_FORMAT_ID },
            { name: ooxmlName('', 'pid', ''), value: String(propertyId) },
            { name: ooxmlName('', 'name', ''), value: name },
        ], [structured ?? customValueElement(mutation.type, text, valueNamespace, valuePrefix())]);
        root.children.push(property);
        byName.set(name, property);
        changed = true;
    }
    if (changed) writePropertyPart(entries, partPath, document, xmlParts);
    return changed;
}
function writePropertyPart(entries: OoxmlDraftEntries, partPath: string, document: OoxmlXmlDocument, xmlParts: OoxmlPartDrafts | undefined) {
    if (xmlParts) xmlParts.write(partPath, document);
    else writeArchiveText(entries, partPath, serializeOoxmlXml(document));
}
function customValueElement(type: OoxmlCustomPropertyType, value: string, namespace: string, prefix: string): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(prefix, type, namespace), [], [{ kind: 'text', value }]);
}
function validatePropertyUpdate(update: { core: [string, string | null][]; extended: [string, OoxmlSimplePropertyValue][]; custom: [string, OoxmlCustomPropertyMutation | null][] }): void {
    for (const [name, value] of update.core) {
        validatedPropertyName(name);
        if (value !== null && typeof value === 'string') checkPropertyScalar('core', name, value);
        if (value !== null && typeof value !== 'string')
            throw new TypeError(`OOXML core property must be a string: ${name}`);
    }
    for (const [name, value] of update.extended) {
        validatedPropertyName(name);
        if (value !== null && !['string', 'number', 'boolean'].includes(typeof value)) {
            throw new TypeError(`OOXML extended property has an invalid value: ${name}`);
        }
        if (value !== null) checkPropertyScalar('extended', name, String(value));
        if (typeof value === 'number' && !Number.isFinite(value))
            throw new TypeError(`OOXML extended property number must be finite: ${name}`);
    }
    for (const [name, mutation] of update.custom) {
        validateCustomPropertyName(name);
        if (mutation) {
            if (mutation.propertyId !== undefined && (!Number.isInteger(mutation.propertyId)
                || mutation.propertyId < 2 || mutation.propertyId > 2_147_483_647)) {
                throw new RangeError('OOXML custom property ID must be in the signed 32-bit range starting from 2');
            }
            customPropertyText(mutation);
        }
    }
}
function validateCustomPropertyName(name: string) {
    if (!name.trim() || Array.from(name).length > 255 || /[\x00-\x1f\x7f]/u.test(name)) {
        throw new TypeError('OOXML custom property name is invalid: ' + name);
    }
}
function validatedPropertyName(name: string): string {
    if (!/^[\p{L}_][\p{L}\p{N}_.-]*$/u.test(name))
        throw new TypeError(`OOXML property name is invalid: ${name}`);
    return name;
}
function customPropertyText(mutation: OoxmlCustomPropertyMutation): string {
    if (mutation.type === 'bool') {
        if (typeof mutation.value !== 'boolean')
            throw new TypeError('OOXML bool custom property requires a boolean');
        return mutation.value ? 'true' : 'false';
    }
    if (mutation.type === 'i4') {
        if (typeof mutation.value !== 'number' || !Number.isInteger(mutation.value) || mutation.value < -2_147_483_648 || mutation.value > 2_147_483_647) {
            throw new TypeError('OOXML i4 custom property requires a signed 32-bit integer');
        }
        return String(mutation.value);
    }
    if (mutation.type === 'r8') {
        if (typeof mutation.value !== 'number' || !Number.isFinite(mutation.value)) {
            throw new TypeError('OOXML r8 custom property requires a finite number');
        }
        return String(mutation.value);
    }
    if (typeof mutation.value !== 'string')
        throw new TypeError(`OOXML ${mutation.type} custom property requires a string`);
    if (mutation.type === 'filetime' && !validPropertyDate(mutation.value, 'filetime')) {
        throw new TypeError('OOXML filetime custom property requires an ISO date-time');
    }
    return mutation.value;
}
function simplePropertyText(value: Exclude<OoxmlSimplePropertyValue, null>): string {
    if (typeof value === 'number') {
        if (!Number.isFinite(value))
            throw new TypeError('OOXML property number must be finite');
        return String(value);
    }
    if (typeof value === 'boolean')
        return value ? 'true' : 'false';
    return value;
}
function propertyRoot(document: OoxmlXmlDocument, namespaceUri: string, localName: string, partPath: string): OoxmlXmlElement {
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== localName) {
        throw new Error(`OOXML property root is invalid: ${partPath}`);
    }
    return root;
}
function emptyPropertyDocument(kind: PropertyKind, strict: boolean): OoxmlXmlDocument {
    const namespace = kind === 'extended' ? (strict ? STRICT_EXTENDED_NAMESPACE : EXTENDED_NAMESPACE)
        : (strict ? STRICT_CUSTOM_NAMESPACE : CUSTOM_NAMESPACE);
    const declarations: Record<string, string> = kind === 'core'
        ? { cp:CORE_NAMESPACE, dc:DC_NAMESPACE, dcterms:DCTERMS_NAMESPACE, dcmitype:DCMITYPE_NAMESPACE, xsi:XSI_NAMESPACE }
        : kind === 'extended' ? { '':namespace }
        : { '':namespace, vt:strict ? STRICT_CUSTOM_VALUE_NAMESPACE : CUSTOM_VALUE_NAMESPACE };
    const attributes = Object.entries(declarations).map(([key, value]) => ({
        name: ooxmlName(key ? 'xmlns' : '', key || 'xmlns', XMLNS_NAMESPACE), value,
    }));
    const tag = kind === 'core' ? ooxmlName('cp', 'coreProperties', CORE_NAMESPACE) : ooxmlName('', 'Properties', namespace);
    return {
        kind:'document', declaration:{ version:'1.0', encoding:'UTF-8', standalone:'yes' },
        children:[ooxmlElement(tag, attributes)],
    };
}
function propertyContentType(kind: PropertyKind): string {
    if (kind === 'core')
        return 'application/vnd.openxmlformats-package.core-properties+xml';
    if (kind === 'extended')
        return 'application/vnd.openxmlformats-officedocument.extended-properties+xml';
    return 'application/vnd.openxmlformats-officedocument.custom-properties+xml';
}
function propertyRelationshipType(kind: PropertyKind, officeRelationshipBase: string): string {
    if (kind === 'core')
        return 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
    if (officeRelationshipBase.startsWith('http://purl.oclc.org/'))
        return `${officeRelationshipBase}/${kind === 'extended' ? 'extendedProperties' : 'customProperties'}`;
    return `${officeRelationshipBase}/${kind === 'extended' ? 'extended-properties' : 'custom-properties'}`;
}
function officeDocumentRelationshipBase(model: ReturnType<typeof parseOoxmlPackageModel>): string {
    const relationship = model.relationshipSets.find(({ sourcePart }) => sourcePart === '')?.relationships
        .find(({ type }) => type.endsWith('/officeDocument'));
    if (!relationship)
        throw new Error('OPC officeDocument relationship is missing');
    return relationship.type.slice(0, -'/officeDocument'.length);
}
function uniquePropertyPartPath(entries: { has(path: string): boolean }, kind: string): string {
    const base = kind === 'core' ? 'core' : kind === 'extended' ? 'app' : 'custom';
    const preferred = `docProps/${base}.xml`;
    if (!entries.has(preferred))
        return preferred;
    for (let index = 1; index < 10_000; index += 1) {
        const candidate = `docProps/${base}-mokrew-${index}.xml`;
        if (!entries.has(candidate))
            return candidate;
    }
    throw new Error(`Unable to allocate OOXML ${kind} property part`);
}
function uniqueRelationshipId(ids: Set<string>, kind: PropertyKind): string {
    const base = `rIdMokrew${itemAt(kind, 0).toUpperCase()}${kind.slice(1)}Properties`;
    let candidate = base;
    let suffix = 1;
    while (ids.has(candidate))
        candidate = `${base}${suffix++}`;
    ids.add(candidate);
    return candidate;
}
function removeElement(root: OoxmlXmlElement, element: OoxmlXmlElement): void {
    const index = root.children.indexOf(element);
    if (index >= 0)
        root.children.splice(index, 1);
}
function elementText(element: OoxmlXmlElement): string {
    return element.children.map((node) => {
        if (node.kind === 'text' || node.kind === 'cdata')
            return node.value;
        return node.kind === 'element' ? elementText(node) : '';
    }).join('');
}
