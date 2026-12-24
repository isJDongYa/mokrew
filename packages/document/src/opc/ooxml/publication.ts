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
import { isDeepStrictEqual } from 'node:util';
import { officeEntry } from './packageModel.js';
import { wordBindingRemovalCheck } from './wordWebExtension.js';
import { relationshipPartForSource, retainedOoxmlReferences } from './relationships.js';

type Entry = ReturnType<typeof officeEntry>;

// Follow only unowned root relationships. A nested external link contributes
// its binding, never its remote content. Cycles are visited once.
function snapshot(entry: Entry, ids: ReadonlySet<string>) {
    return retainedOoxmlReferences(owner => entry.links(relationshipPartForSource(owner)),
        '', ids, entry.contentType);
}

function verifyAttachments(before: Entry, after: Entry) {
    if (!before.retained.size) return;
    const original = snapshot(before, before.retained);
    if (!isDeepStrictEqual(original, snapshot(after, before.retained)))
        throw new Error('A retained package relationship or content type changed');
    const removesBindings = wordBindingRemovalCheck(before, after, original.bindings);
    for (const path of original.targets) {
        const a = before.parts.get(path), b = after.parts.get(path);
        if (before.contentType(path) !== after.contentType(path) ||
            a !== b && (!a || !b || Buffer.compare(a, b) !== 0 && !removesBindings(path, a, b)))
            throw new Error('A retained package part changed: ' + path);
    }
}

export function verifyOfficeCompilation(source: Uint8Array, output: Uint8Array, packIri: boolean) {
    const before = officeEntry(source, packIri);
    const after = officeEntry(output, packIri);
    if (after.type !== before.type || after.documentName !== before.documentName)
        throw new Error('The main document content type or XML root changed');

    verifyAttachments(before, after);

    // Deleting a part together with its last relationship can be intentional.
    // Do not accept losing a previously readable target that is still linked.
    // A pre-existing unresolved reference does not invalidate an unrelated edit.
    const lost = new Set<string>();
    for (const path of before.parts.keys()) {
        if (!after.size(after.resolve(path) ?? path) && before.size(path)) lost.add(path);
    }
    if (!lost.size) return;
    for (const path of after.parts.keys()) {
        if (!path.toLowerCase().endsWith('.rels')) continue;
        for (const link of after.links(path)?.relationships ?? []) {
            if (link.targetMode !== 'Internal') continue;
            const target = before.resolve(link.resolvedTarget.split(/[?#]/u,1)[0]);
            if (target && lost.has(target)) throw new Error('Missing referenced document part: ' + target);
        }
    }
}
