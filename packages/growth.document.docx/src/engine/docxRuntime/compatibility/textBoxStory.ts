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
import { OOXML_NAMESPACE as ns, cloneOoxmlNode, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Element } from '../ast/wordNodes.js';
import { updateWordTextVersion } from '../editor/native/wordNativeVersions.js';
import { nativeWordIdentifier } from '../wordIdentifiers.js';
import type { Context, Navigation } from './shapeFallback.js';
import { matchedTextBox } from './textBoxLayout.js';

// Only plain paragraph runs and directly represented text formatting can
// be mirrored. A range marker, field, revision or unknown attribute anywhere
// inside this story makes the two authored representations independent.
const w = ns.wordprocessingml;
const attributes:Record<string,readonly string[]> = {
    p:['rsidR','rsidRDefault','rsidP','rsidRPr','rsidDel'],
    r:['rsidR','rsidRPr','rsidDel'], br:['type','clear'],
    color:['val','themeColor','themeTint','themeShade'],
    u:['val','color','themeColor','themeTint','themeShade'],
    rFonts:['ascii','hAnsi','eastAsia','cs','asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme','hint'],
    lang:['val','bidi','eastAsia'],
    bdr:['val','sz','space','color','themeColor','themeTint','themeShade','shadow','frame'],
    shd:['val','color','themeColor','themeTint','themeShade','fill','themeFill','themeFillTint','themeFillShade'],
    ind:['left','right','start','end','firstLine','hanging'],
    spacing:['before','after','line','lineRule','beforeLines','afterLines','beforeAutospacing','afterAutospacing'],
};
const runValues = new Set(['rStyle','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','vanish','sz','szCs',
    'highlight','vertAlign','position','kern','spacing','w','rtl','cs','snapToGrid','em','noProof']);
const paragraphValues = new Set(['pStyle','jc','bidi','snapToGrid','keepNext','keepLines','widowControl']);
function safe(node:Element, parent:string):boolean {
    const key = node.name.localName;
    if (node.name.namespaceUri!==w) return false;
    const value = parent==='rPr' && runValues.has(key) || parent==='pPr' && paragraphValues.has(key);
    switch (parent) {
        case 'txbx': if (key!=='txbxContent') return false; break;
        case 'txbxContent': if (key!=='p') return false; break;
        case 'p': if (key!=='pPr' && key!=='r') return false; break;
        case 'pPr': if (!value && !['ind','spacing','rPr','shd'].includes(key)) return false; break;
        case 'r': if (!['rPr','t','tab','br','cr'].includes(key)) return false; break;
        case 'rPr': if (!value && !['u','color','rFonts','lang','bdr','shd'].includes(key)) return false; break;
        default: return false;
    }
    const allowed = value ? ['val'] : attributes[key];
    if (!node.attributes.every(({name:n})=>n.namespaceUri===ns.xmlns ||
        n.namespaceUri===w && allowed?.includes(n.localName) ||
        key==='t' && n.namespaceUri===ns.xml && n.localName==='space' ||
        key==='p' && n.namespaceUri===ns.word2010 && ['paraId','textId'].includes(n.localName))) return false;
    const properties = key==='rPr' || key==='pPr' ? new Set<string>() : undefined;
    return node.children.every((child,index)=>{
        if (child.kind!=='element') return child.kind==='text' && key==='t';
        const tag = child.name.localName;
        if (properties?.has(tag) || index && (tag==='rPr' && key==='r' || tag==='pPr')) return false;
        properties?.add(tag);
        return safe(child,key);
    });
}

const id = (p:Element) => getOoxmlAttribute(p,ns.word2010,'paraId')?.toUpperCase();
export function pairedTextBoxStory(context:Context,shape:Element,navigation:Navigation) {
    const match = matchedTextBox(context,shape,navigation);
    if (!match) return;
    const {content,peer} = match.pair;
    if (!safe(peer,'txbx')) return;

    // Only the active branch consumes the command. Apply its validated result
    // by paragraph identity, keeping any untouched peer nodes and both shells.
    // Assign each changed text one stamp before transaction reconciliation.
    return ()=>{
        if (!safe(content,'txbx')) return;
        const originals = new Map(peer.children.filter(p=>p.kind==='element').map(p=>[id(p),p]));
        const paragraphs = content.children.filter(p=>p.kind==='element');
        const ids = new Set(paragraphs.map(id));
        if (!ids.size || ids.size!==paragraphs.length || [...ids].some(key=>!nativeWordIdentifier(key))) return;
        peer.children = paragraphs.map(p=>{
            const prior = originals.get(id(p));
            if (prior) {
                if (isDeepStrictEqual(p,prior)) return prior;
                updateWordTextVersion(prior,p);
            }
            return cloneOoxmlNode(p);
        });
    };
}
