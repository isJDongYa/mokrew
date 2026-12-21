// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/ooxml/relationships.mjs
import * as path from 'node:path';
import { createOoxmlPartLookup, readArchiveText, writeArchiveText } from '../opc/package.js';
import { normalizePartPath } from '../projection/pathUtils.js';
import { updateOoxmlContentTypes } from './contentTypes.js';
import { isOfficeHyperlink } from './packIri.js';
import { OOXML_NAMESPACE } from './namespaces.js';
import { parseOoxmlPackageModel, resolveOoxmlInternalRelationshipTarget, } from './packageModel.js';
import { isXmlNcName, childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from './xmlAst.js';
import type { OoxmlPartDrafts } from './xmlAst.js';
type SourceReference = {
    id: string; type: string; targetMode: string; target: string; resolvedTarget?: string;
};
type ReferenceSet = {
    sourcePart: string; relationshipPart?: string; relationships: readonly SourceReference[];
};

// Only explicitly referenced IDs belong to opaque markup in its host.
// Beyond that boundary we cannot interpret a vendor part, so keep every
// outgoing edge. Follow internal parts once, without opening external links.
export function retainedOoxmlReferences(sets: readonly ReferenceSet[] | ((source: string) => ReferenceSet | undefined), owner: string,
    ids: ReadonlySet<string>, contentType: (part: string) => string | undefined) {
    const bindings: (string | undefined)[][] = [];
    const targets = new Set<string>();
    if (ids.size) {
        const bySource = typeof sets === 'function' ? { get: sets } : new Map(sets.map(set => [set.sourcePart, set]));
        const roots = new Map(bySource.get(owner)?.relationships.map(link => [link.id, link]));
        const add = (source: string, link: SourceReference) => {
            const { id, type, targetMode, target, resolvedTarget } = link;
            const part = targetMode === 'Internal' && resolvedTarget ? relationshipPartPath(resolvedTarget) : undefined;
            bindings.push([source, id, type, targetMode, target, resolvedTarget, part && contentType(part)]);
            if (part) targets.add(part);
        };
        for (const id of ids) {
            const link = roots.get(id);
            if (link) add(owner, link);
            else bindings.push([owner, id]);
        }
        // Set iteration also visits newly discovered targets, without recursion.
        for (const part of targets) {
            if (part === owner) continue;
            const set = bySource.get(part);
            if (!set) continue;
            if (set.relationshipPart) targets.add(set.relationshipPart);
            for (const link of set.relationships) add(part, link);
        }
    }
    return { bindings, targets: Object.freeze([...targets]) };
}

export function inspectOoxmlRelationshipGraph(entries, model = parseOoxmlPackageModel(entries)) {
    const issues = [];
    for (const relationshipSet of model.relationshipSets) {
        if (relationshipSet.sourcePart && !entries.has(relationshipSet.sourcePart)) {
            issues.push(Object.freeze({
                kind: 'orphan-relationship-part',
                sourcePart: relationshipSet.sourcePart,
                relationshipId: '',
                target: relationshipSet.relationshipPart,
            }));
        }
        for (const relationship of relationshipSet.relationships) {
            if (relationship.targetMode === 'External')
                continue;
            const targetPart = relationshipPartPath(relationship.resolvedTarget);
            if (!entries.has(targetPart)) {
                issues.push(Object.freeze({
                    kind: 'dangling',
                    sourcePart: relationshipSet.sourcePart,
                    relationshipId: relationship.id,
                    target: relationship.resolvedTarget,
                }));
            }
        }
    }
    issues.push(...relationshipCycles(model.relationshipSets, entries));
    return Object.freeze({
        relationshipSets: model.relationshipSets,
        issues: Object.freeze(issues.sort(compareRelationshipIssues)),
    });
}
export function updateOoxmlRelationships(entries, sourcePart, update, xmlParts?: OoxmlPartDrafts) {
    const current = xmlParts ?? entries;
    const normalizedSourcePart = normalizedRelationshipSource(current, sourcePart);
    const syntax = update.relationshipIdSyntax;
    const mutations = (update.upsert ?? []).map((mutation) => normalizeMutation(normalizedSourcePart, mutation, syntax));
    const removeIds = (update.removeIds ?? []).map(id => validatedRelationshipId(id, syntax));
    assertUniqueMutationIds(mutations, removeIds);
    const relationshipPart = relationshipPartForSource(normalizedSourcePart);
    const hadRelationshipPart = current.has(relationshipPart);
    const document = hadRelationshipPart && xmlParts
        ? xmlParts.read(relationshipPart)
        : parseOoxmlXml(hadRelationshipPart
            ? readArchiveText(entries, relationshipPart)
            : '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>', relationshipPart);
    const root = relationshipRoot(document, relationshipPart);
    const relationships = indexRelationshipElements(root, relationshipPart);
    const added = new Set();
    const updated = new Set();
    const removed = new Set();
    for (const id of removeIds) {
        const existing = relationships.get(id);
        if (!existing)
            continue;
        removeElement(root, existing);
        relationships.delete(id);
        removed.add(id);
    }
    for (const mutation of mutations) {
        const existing = relationships.get(mutation.id);
        if (!existing) {
            const element = relationshipElement(root, mutation);
            root.children.push(element);
            relationships.set(mutation.id, element);
            added.add(mutation.id);
            continue;
        }
        if (updateRelationshipElement(existing, mutation))
            updated.add(mutation.id);
    }
    if (update.cleanupDangling) {
        const resolve = createOoxmlPartLookup(current);
        for (const [id, element] of [...relationships]) {
            if (getOoxmlAttribute(element, undefined, 'TargetMode') === 'External')
                continue;
            const target = getOoxmlAttribute(element, undefined, 'Target') ?? '';
            const resolvedTarget = resolveOoxmlInternalRelationshipTarget(normalizedSourcePart, target);
            if (resolve(relationshipPartPath(resolvedTarget)))
                continue;
            removeElement(root, element);
            relationships.delete(id);
            added.delete(id);
            updated.delete(id);
            removed.add(id);
        }
    }
    const changed = added.size > 0 || updated.size > 0 || removed.size > 0;
    const changedParts = new Set();
    if (changed || (!hadRelationshipPart && relationships.size > 0)) {
        if (xmlParts) xmlParts.write(relationshipPart, document);
        else writeArchiveText(entries, relationshipPart, serializeOoxmlXml(document));
        changedParts.add(relationshipPart);
        const contentTypeReceipt = updateOoxmlContentTypes(entries, {
            defaults: { rels: 'application/vnd.openxmlformats-package.relationships+xml' },
        }, xmlParts);
        if (contentTypeReceipt.changed)
            changedParts.add('[Content_Types].xml');
    }
    return Object.freeze({
        changed: changedParts.size > 0,
        added: Object.freeze([...added].sort()),
        updated: Object.freeze([...updated].sort()),
        removed: Object.freeze([...removed].sort()),
        changedParts: Object.freeze([...changedParts].sort()),
    });
}
function normalizedRelationshipSource(entries, sourcePart) {
    if (!sourcePart)
        return '';
    const normalized = normalizePartPath(sourcePart);
    if (!normalized || normalized !== sourcePart.replace(/^\/+/, '') || !entries.has(normalized)) {
        throw new TypeError(`OPC relationship source part is invalid or missing: ${sourcePart}`);
    }
    return normalized;
}
function normalizeMutation(sourcePart, mutation, syntax) {
    const id = validatedRelationshipId(mutation.id, syntax);
    const type = mutation.type.trim();
    if (!/^[A-Za-z][A-Za-z0-9+.-]*:[^\s]+$/u.test(type)) {
        throw new TypeError(`OPC relationship type must be an absolute URI: ${mutation.type}`);
    }
    const target = mutation.target.trim();
    if (!target || /[\u0000-\u001F\u007F]/u.test(target)) {
        throw new TypeError(`OPC relationship target is invalid: ${mutation.target}`);
    }
    if (mutation.targetMode === 'Internal') {
        try {
            resolveOoxmlInternalRelationshipTarget(sourcePart, target, type);
        }
        catch (error) {
            const reason = error instanceof Error ? error.message : String(error);
            if (/absolute URI/iu.test(reason))
                throw new TypeError(reason);
            throw new TypeError(`Unsafe internal relationship target: ${target}`);
        }
    }
    return Object.freeze({ id, type, target, targetMode: mutation.targetMode });
}
// Existing relationship IDs may be non-ASCII. Opt in when preserving
// imported XML IDs, leaving the usual generated-ID contract unchanged.
function validatedRelationshipId(id, syntax) {
    const value = id.trim();
    if (syntax === 'ncname' ? !isXmlNcName(value) : !/^[A-Za-z_][A-Za-z0-9_.-]*$/u.test(value)) {
        throw new TypeError(`OPC relationship Id is invalid: ${id}`);
    }
    return value;
}
function assertUniqueMutationIds(mutations, removeIds) {
    const ids = new Set();
    for (const { id } of mutations) {
        if (ids.has(id))
            throw new TypeError(`Duplicate OPC relationship mutation Id: ${id}`);
        ids.add(id);
    }
    for (const id of removeIds) {
        if (ids.has(id))
            throw new TypeError(`OPC relationship Id cannot be updated and removed together: ${id}`);
    }
}
export function relationshipPartForSource(sourcePart: string) {
    if (!sourcePart)
        return '_rels/.rels';
    return path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
}
function relationshipRoot(document, partPath) {
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== OOXML_NAMESPACE.relationships || root.name.localName !== 'Relationships') {
        throw new Error(`OPC relationships root is missing or uses the wrong namespace: ${partPath}`);
    }
    return root;
}
function indexRelationshipElements(root, partPath) {
    const output = new Map();
    for (const element of childOoxmlElements(root, OOXML_NAMESPACE.relationships, 'Relationship')) {
        const id = getOoxmlAttribute(element, undefined, 'Id') ?? '';
        if (!id || output.has(id))
            throw new Error(`Duplicate or invalid OPC relationship Id in ${partPath}: ${id}`);
        output.set(id, element);
    }
    return output;
}
function relationshipElement(root, mutation) {
    return ooxmlElement(ooxmlName(root.name.prefix, 'Relationship', OOXML_NAMESPACE.relationships), [
        { name: ooxmlName('', 'Id', ''), value: mutation.id },
        { name: ooxmlName('', 'Type', ''), value: mutation.type },
        { name: ooxmlName('', 'Target', ''), value: mutation.target },
        ...(mutation.targetMode === 'External'
            ? [{ name: ooxmlName('', 'TargetMode', ''), value: 'External' }]
            : []),
    ]);
}
function updateRelationshipElement(element, mutation) {
    const desired = new Map([
        ['Type', mutation.type],
        ['Target', mutation.target],
        ['TargetMode', mutation.targetMode === 'External' ? 'External' : undefined],
    ]);
    let changed = false;
    for (const [name, value] of desired) {
        if (getOoxmlAttribute(element, undefined, name) !== value) {
            setOoxmlAttribute(element, ooxmlName('', name, ''), value);
            changed = true;
        }
    }
    return changed;
}
function removeElement(root, element) {
    const index = root.children.indexOf(element);
    if (index >= 0)
        root.children.splice(index, 1);
}
function relationshipPartPath(resolvedTarget) {
    const suffixIndex = resolvedTarget.search(/[?#]/u);
    return suffixIndex >= 0 ? resolvedTarget.slice(0, suffixIndex) : resolvedTarget;
}
function relationshipCycles(sets, entries) {
    const adjacency = new Map();
    for (const set of sets) {
        if (set.sourcePart && !entries.has(set.sourcePart))
            continue;
        const edges = set.relationships
            // Hyperlinks are navigation, including same-sheet anchors and links back to the source.
            .filter(({ targetMode, type }) => targetMode === 'Internal' && !isOfficeHyperlink(type))
            .map((relationship) => ({ relationship, target: relationshipPartPath(relationship.resolvedTarget) }))
            .filter(({ target }) => entries.has(target));
        adjacency.set(set.sourcePart, edges);
    }
    const state = new Map();
    const stack = [];
    const issues = [];
    const cycleKeys = new Set();
    const visit = (node) => {
        state.set(node, 'visiting');
        stack.push(node);
        for (const edge of adjacency.get(node) ?? []) {
            if (state.get(edge.target) === 'visiting') {
                const start = stack.indexOf(edge.target);
                const cycle = [...stack.slice(start), edge.target];
                const key = canonicalCycleKey(cycle);
                if (!cycleKeys.has(key)) {
                    cycleKeys.add(key);
                    issues.push(Object.freeze({
                        kind: 'cycle',
                        sourcePart: node,
                        relationshipId: edge.relationship.id,
                        target: edge.target,
                        cycle: Object.freeze(cycle),
                    }));
                }
            }
            else if (state.get(edge.target) !== 'visited') {
                visit(edge.target);
            }
        }
        stack.pop();
        state.set(node, 'visited');
    };
    for (const node of adjacency.keys())
        if (!state.has(node))
            visit(node);
    return issues;
}
function canonicalCycleKey(cycle) {
    const nodes = cycle.slice(0, -1);
    return [...nodes].sort().join('\u0000');
}
function compareRelationshipIssues(left, right) {
    return left.kind.localeCompare(right.kind)
        || left.sourcePart.localeCompare(right.sourcePart)
        || left.relationshipId.localeCompare(right.relationshipId)
        || left.target.localeCompare(right.target);
}
