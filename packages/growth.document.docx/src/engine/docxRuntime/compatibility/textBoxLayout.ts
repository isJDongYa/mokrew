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
import { OOXML_NAMESPACE as ns, childOoxmlElements, findOoxmlElements, getOoxmlAttribute,
    ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Element } from '../ast/wordNodes.js';
import { pairedShapeStories, singleShapeParagraph, type Context, type Navigation } from './shapeFallback.js';

const {wordprocessingDrawing:wp, wordprocessingShape:wps, drawingml:a} = ns;
const style = ooxmlName('','style','');
const attr = (e:Element|undefined,key:string):string|undefined => getOoxmlAttribute(e,'',key);
function child(parent:Element|undefined, uri:string, tag:string):Element|undefined {
    if (!parent) return;
    const items = childOoxmlElements(parent,uri,tag);
    return items.length===1 ? items[0] : undefined;
}

// Check the exact decimal against the EMU coordinate. Never round to a
// displayed length, switch units or approximate a recurring decimal.
function matches(value:string, factor:number, emu:number) {
    if (!/^\d{1,10}(?:\.\d{1,12})?$/u.test(value) || !Number.isSafeInteger(emu) || emu<=0) return false;
    const decimals = value.split('.')[1]?.length ?? 0;
    return BigInt(value.replace('.',''))*BigInt(factor)===BigInt(emu)*10n**BigInt(decimals);
}

function linkedSize(raw:string, extent:Element, inner:Element) {
    const fields = raw.split(';');
    const axes = new Set<string>();
    const edits: (()=>boolean)[] = [];
    for (const [i,token] of fields.entries()) {
        if (!token.trim()) continue;
        const size = /^(\s*(width|height)\s*:\s*)([\d.]+)((pt|in)\s*)$/iu.exec(token);
        if (!size) {
            // Preserve unrelated tokens, including repeats, in their original order.
            if (!/^\s*(?:visibility|mso-wrap-style|mso-(?:left|top)-percent|mso-position-(?:horizontal|vertical)(?:-relative)?|v-text-anchor)\s*:\s*[\w-]+\s*$/iu.test(token)) return;
            continue;
        }
        if (!size[2] || !size[3] || !size[5]) return;
        const axis = size[2].toLowerCase()==='width' ? 'cx':'cy';
        const factor = size[5].toLowerCase()==='pt' ? 12700 : 914400;
        const original = Number(attr(extent,axis));
        if (axes.has(axis) || original!==Number(attr(inner,axis)) || !matches(size[3],factor,original)) return;
        axes.add(axis);
        edits.push(()=>{
            const next = Number(attr(extent,axis));
            if (next!==Number(attr(inner,axis))) return false;
            if (next===original) return true;
            const value = String(next/factor);
            if (!matches(value,factor,next)) return false;
            fields[i]=size[1]+value+size[4];
            return true;
        });
    }
    if (axes.size===2) return ()=>edits.every(edit=>edit()) ? fields.join(';') : undefined;
    return undefined;
}

// A prior divergence in either dimension or flow disqualifies the entire pair.
export function matchedTextBox(context:Context,shape:Element,navigation:Navigation) {
    const props = child(shape,wps,'cNvSpPr');
    if (!props || !['1','true'].includes(attr(props,'txBox')??'') || childOoxmlElements(props).length) return;
    const placement = navigation.findAncestor(context.root,shape,node=>node.name.namespaceUri===wp && node.name.localName==='inline');
    if (!placement) return;
    const pair = pairedShapeStories(context,placement,shape,true,navigation);
    if (!pair) return;
    const {box,legacy,definition} = pair;
    const type = getOoxmlAttribute(legacy,ns.officeVml,'spt');
    const ref = attr(legacy,'type');
    if (type!==undefined && type!=='202' ||
        getOoxmlAttribute(definition??legacy,ns.officeVml,'spt')!=='202') return;
    const definitions = ref && (findOoxmlElements(context.root,ns.vml,'shapetype'))
        .filter((t:Element)=>'#'+attr(t,'id')===ref);
    if (definitions && (definition ? definitions.length!==1 : definitions.length!==0)) return;
    const anchor = getOoxmlAttribute(definition,ns.word2010,'anchorId');
    if (anchor!==undefined && getOoxmlAttribute(placement,ns.word2010Drawing,'anchorId')!==anchor) return;
    const frames = childOoxmlElements(placement,wp,'cNvGraphicFramePr');
    const surface = child(shape,wps,'spPr');
    const transform = child(surface,a,'xfrm');
    const offset = child(transform,a,'off');
    const extent = child(placement,wp,'extent'), inner = child(transform,a,'ext');
    const body = child(shape,wps,'bodyPr');
    if (!body || !extent || !inner || !transform || transform.attributes.length ||
        attr(offset,'x')!=='0' || attr(offset,'y')!=='0' || childOoxmlElements(transform).length!==2 ||
        !child(body,a,'noAutofit') || childOoxmlElements(body).length!==1 ||
        attr(child(surface,a,'prstGeom'),'prst')!=='rect' || childOoxmlElements(shape,wps,'linkedTxbx').length ||
        frames.length>1 || frames[0] && childOoxmlElements(frames[0]).length) return;
    const before = attr(body,'vert');
    const oldFlow = attr(box,'style')??'';
    const flow = /^(\s*layout-flow\s*:\s*)(vertical-ideographic|horizontal)(\s*;?\s*)$/iu.exec(oldFlow);
    if (oldFlow && !flow || before!==(flow?.[2]?.toLowerCase()==='vertical-ideographic'?'eaVert':'horz')) return;
    const oldSize = attr(legacy,'style')??'';
    const resize = linkedSize(oldSize,extent,inner);
    if (!resize) return;
    return {pair,resize,body,oldSize,before,flow};
}

// Read the final numbers only after the native operation has validated them.
export function pairedTextBoxLayout(context:Context,shape:Element,navigation:Navigation) {
    const match = matchedTextBox(context,shape,navigation);
    if (!match || !singleShapeParagraph(match.pair)) return;
    const {pair:{box,legacy},resize,body,oldSize,before,flow} = match;
    return ()=>{
        const size = resize();
        const after = attr(body,'vert');
        if (size===undefined || after!=='eaVert' && after!=='horz') return;
        if (size!==oldSize) setOoxmlAttribute(legacy,style,size);
        if (after!==before) {
            const keyword = after==='eaVert' ? 'vertical-ideographic' : 'horizontal';
            setOoxmlAttribute(box,style,(flow?.[1]??'layout-flow:')+keyword+(flow?.[3]??''));
        }
    };
}
