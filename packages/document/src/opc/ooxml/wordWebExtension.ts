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
import { OOXML_NAMESPACE as ns } from './namespaces.js';
import type { officeEntry } from './packageModel.js';
import type { retainedOoxmlReferences } from './relationships.js';
import type { OoxmlXmlElement } from './types.js';
import {
    childOoxmlElements as children, decodeOoxmlXmlSource, encodeOoxmlXmlSource,
    findOoxmlElements, firstOoxmlElement as child, getOoxmlAttribute as attribute,
    ooxmlXmlEncoding, parseOoxmlXml,
} from './xmlAst.js';

type Entry = ReturnType<typeof officeEntry>;
type Bindings = ReturnType<typeof retainedOoxmlReferences>['bindings'];

const extension = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
const panes = 'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11';
const rel = 'http://schemas.microsoft.com/office/2011/relationships/';
const wordTypes = new Set([
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
    'application/vnd.ms-word.document.macroEnabled.main+xml',
    'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
]);

// Require an unambiguous package -> task pane -> add-in chain. A part also
// retained by an unrelated extension must remain byte-identical.
function incoming(bindings: Bindings, path: string, kind: string) {
    const matches = bindings.filter(([, , , mode, , target]) =>
        mode === 'Internal' && target?.split(/[?#]/u, 1)[0] === path);
    const [link] = matches;
    if (!link || matches.length !== 1) return;
    const [owner, id, type, , , target, mime] = link;
    if (target !== path || type !== rel + kind || mime !== 'application/vnd.ms-office.' + kind + '+xml') return;
    return {owner, id};
}

function isTaskPaneExtension(entry: Entry, bindings: Bindings, path: string) {
    const link = incoming(bindings, path, 'webextension');
    if (!link?.owner || !link.id || incoming(bindings, link.owner, 'webextensiontaskpanes')?.owner !== '') return false;
    const bytes = entry.parts.get(link.owner);
    if (!bytes) return false;
    const pane = child(parseOoxmlXml(decodeOoxmlXmlSource(bytes), link.owner), panes, 'taskpanes');
    return pane !== undefined && children(pane, panes, 'taskpane').some(item =>
        children(item, panes, 'webextensionref').some(ref =>
            attribute(ref, ns.relationshipAttributes, 'id') === link.id ||
            attribute(ref, ns.strictRelationshipAttributes, 'id') === link.id));
}

function removable(properties: OoxmlXmlElement, w: string) {
    const locks = children(properties, w, 'lock');
    const lock = attribute(locks[0], w, 'val');
    if (locks.length && (locks.length > 1 || lock !== 'unlocked' && lock !== 'contentLocked')) return false;
    const created = children(properties, ns.word2012, 'webExtensionCreated');
    const linked = children(properties, ns.word2012, 'webExtensionLinked');
    const flag = created[0] ?? linked[0];
    if (!flag || created.length > 1 || linked.length > 1) return false;
    const value = attribute(flag, w, 'val');
    if (flag.attributes.length !== (value === undefined ? 0 : 1)) return false;
    return value === undefined || value === '1' || value === 'true' || (w === ns.wordprocessingml && value === 'on');
}

function mainPath(entry: Entry) {
    return entry.links('_rels/.rels')?.relationships.find(link =>
        link.type === ns.relationshipAttributes + '/officeDocument' ||
        link.type === ns.strictRelationshipAttributes + '/officeDocument')?.resolvedTarget;
}

function controls(entry: Entry, path: string, w: string) {
    const ids = new Map<string, boolean>();
    const bytes = entry.parts.get(path);
    if (!bytes) return;
    const root = child(parseOoxmlXml(decodeOoxmlXmlSource(bytes), path), w, 'document');
    const body = root && child(root, w, 'body');
    if (!body) return;
    for (const control of findOoxmlElements(body, w, 'sdt')) {
        const properties = children(control, w, 'sdtPr');
        for (const item of properties) {
            const names = children(item, w, 'id');
            for (const name of names) {
                const id = attribute(name, w, 'val');
                if (id) ids.set(id, !ids.has(id) && properties.length === 1 && names.length === 1 &&
                    children(control, w, 'sdtContent').length === 1 && removable(item, w));
            }
        }
    }
    return ids;
}

function removedControls(before: Entry, after: Entry) {
    const path = mainPath(before);
    const w = [ns.wordprocessingml, ns.strictWordprocessingml].find(uri =>
        before.documentName === JSON.stringify([uri, 'document']));
    if (!w || !path || path !== mainPath(after)) return;
    const start = controls(before, path, w), end = controls(after, path, w);
    if (!start || !end) return;
    const removed = new Set<string>();
    for (const [id, allowed] of start) if (allowed && /^-?[0-9]+$/u.test(id) && !end.has(id)) removed.add(id);
    return removed;
}

// Derive the only permissible output from the original XML. Re-serializing
// either tree here could hide changes to vendor markup or lexical details.
function onlyRemovesBindings(path: string, source: Uint8Array, output: Uint8Array, removed: ReadonlySet<string>) {
    const text = decodeOoxmlXmlSource(source);
    const locations = new WeakMap<OoxmlXmlElement, {start: number; end: number}>();
    const root = child(parseOoxmlXml(text, path, {locations}), extension, 'webextension');
    if (!root) return false;
    let cursor = 0, expected = '';
    for (const list of children(root, extension, 'bindings')) {
        for (const binding of children(list, extension, 'binding')) {
            const id = attribute(binding, '', 'appref');
            if (!id || !removed.has(id)) continue;
            const range = locations.get(binding);
            if (!range || binding.children.length || binding.attributes.length !== 3 ||
                !attribute(binding, '', 'id') || !attribute(binding, '', 'type')) return false;
            expected += text.slice(cursor, range.start);
            cursor = range.end;
        }
    }
    return cursor > 0 && encodeOoxmlXmlSource(expected + text.slice(cursor), ooxmlXmlEncoding(source)).equals(output);
}

export function wordBindingRemovalCheck(before: Entry, after: Entry, bindings: Bindings) {
    let removed: ReadonlySet<string> | undefined;
    return (path: string, source: Uint8Array, output: Uint8Array) => {
        if (!wordTypes.has(before.type) || !isTaskPaneExtension(before, bindings, path)) return false;
        removed ??= removedControls(before, after);
        return removed !== undefined && removed.size > 0 && onlyRemovesBindings(path, source, output, removed);
    };
}
