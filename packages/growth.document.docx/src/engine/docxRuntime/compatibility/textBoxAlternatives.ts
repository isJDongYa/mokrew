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
import { childOoxmlElements, findOoxmlElements, OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Element } from '../ast/wordNodes.js';
import type { Context, Navigation } from './shapeFallback.js';

import type { TextBoxWarning } from '../wordTypes.js';
export type { TextBoxWarning };

// Branch numbers follow the markup processor's zero-based Choice indexes.
// Never include the inactive story's text in the edit receipt.
export function textBoxAlternatives(context:Context, shape:Element, id:string,
    {findAncestor, activeWordElements}:Navigation): (()=>TextBoxWarning|undefined) | undefined {
    const inside = (node:Element, local:string) =>
        node.name.namespaceUri===ns.markupCompatibility && node.name.localName===local;
    const alternate = findAncestor(context.root, shape, n=>inside(n,'AlternateContent'));
    if (!alternate) return;
    const branches:Element[] = (childOoxmlElements(alternate)).filter((n:Element)=>inside(n,'Choice') || inside(n,'Fallback'));
    const choices = branches.filter(n=>inside(n,'Choice'));
    const fallback = branches.find(n=>inside(n,'Fallback'));
    const owner = findAncestor(alternate, shape, n=>branches.includes(n));
    if (!owner) throw new Error('文本框不属于有效的可选分支。');
    const selected = owner===fallback ? 'fallback' : choices.indexOf(owner);
    let recognized = false;
    const active = activeWordElements(context,(decision,node)=>{
        if (node===alternate) recognized = selected===decision.selected;
    });
    const stories = (node:Element):Element[] => findOoxmlElements(node,context.wordNamespace,'txbxContent');
    const [content, extra] = stories(shape);
    if (!recognized || extra || content && !active.has(content)) {
        throw new Error('只能编辑当前显示的文本框。请重新选择文本框。');
    }
    if (!content) return;
    return () => {
        const preserved:(number|'fallback')[] = [];
        for (const branch of branches) {
            if (branch===owner) continue;
            const [peer, second] = stories(branch);
            if (second || !peer || !isDeepStrictEqual(content,peer)) {
                preserved.push(branch===fallback ? 'fallback' : choices.indexOf(branch));
            }
        }
        if (preserved.length) return Object.freeze({reason:'text-box-alternates-preserved',
            id,selected,preserved:Object.freeze(preserved)});
        return undefined;
    };
}
