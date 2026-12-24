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
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Element } from '../ast/wordNodes.js';
import { advanceWordTextVersion } from '../editor/native/wordNativeVersions.js';
import { nativeWordIdentifier } from '../wordIdentifiers.js';

export type Context = Pick<import('../wordTypes.js').WordAstView, 'root'|'document'|'wordNamespace'>;
type Selection = {selected:number|'fallback'|null; choices:readonly {requires?:readonly {namespace:string|undefined}[]}[]};
export type Navigation = {
    findAncestor(root:Element, node:Element, predicate:(parent:Element)=>boolean):Element|undefined;
    activeWordElements(context:Context, onAlternate:(selection:Selection, node:Element)=>void):ReadonlySet<Element>;
};
const children:(parent:Element, ns?:string, tag?:string)=>Element[] = childOoxmlElements;

// A VML fallback is independently authored unless the selected shape and
// its peer carry exactly the same story, paragraph identities and styling.
// Never rebuild the VML subtree or guess which one of several choices to edit.
export function pairedShapeStories(context:Context, placement:Element, shape:Element, layout:boolean,
    {findAncestor, activeWordElements}:Navigation) {
    const {markupCompatibility:mc,wordprocessingml:w,wordprocessingDrawing:wp,vml:v,
        officeVml:o,wordVml:w10,word2010:w14,drawingml:a,wordprocessingShape:shapeNamespace,xmlns} = OOXML_NAMESPACE;
    const matches = (node:Pick<Element,'name'>|undefined,uri:string,name:string) => node?.name.namespaceUri===uri && node.name.localName===name;
    const alternate = findAncestor(context.root,placement,n=>matches(n,mc,'AlternateContent'));
    if (!alternate || context.wordNamespace!==w || placement.name.namespaceUri!==wp) return;
    const [choice,fallback,extra] = children(alternate);
    if (!choice || !fallback || extra || !matches(choice,mc,'Choice') || !matches(fallback,mc,'Fallback')) return;
    const only = (node:Element|undefined,uri:string,name:string) => {
        const elements = node && children(node);
        if (elements?.length===1 && matches(elements[0],uri,name)) return elements[0];
        return undefined;
    };
    const drawing = only(choice,w,'drawing'), pict = only(fallback,w,'pict');
    if (!pict || !drawing || only(drawing,wp,placement.name.localName)!==placement) return;
    const [graphic,second] = children(placement,a,'graphic');
    const data = only(graphic,a,'graphicData');
    const [txbx,secondBox] = children(shape,shapeNamespace,'txbx');
    if (second || !txbx || secondBox || only(data,shapeNamespace,'wsp')!==shape ||
        getOoxmlAttribute(data,undefined,'uri')!==shapeNamespace) return;
    const bare = (item:Element)=>item.attributes.every(attr=>attr.name.namespaceUri===xmlns);
    if (![alternate,fallback,pict,txbx].every(bare) || choice.attributes.some(attr=>
        attr.name.namespaceUri!==xmlns && !matches(attr,'','Requires'))) return;
    let selected = false;
    const active = activeWordElements(context,(decision,node)=>{
        if (node!==alternate) return;
        const required = decision.choices[0]?.requires;
        selected = decision.selected===0 && required?.length===1 && required[0]?.namespace===shapeNamespace;
    });
    if (!selected || !active.has(drawing)) return;

    const [props,another] = children(placement,wp,'docPr');
    const name = getOoxmlAttribute(props,'','name');
    const [legacy,duplicate] = children(pict,v,'shape');
    if (!name?.trim() || another || duplicate || !legacy || getOoxmlAttribute(legacy,'','id')!==name
        || children(pict).some(n=>n!==legacy && !matches(n,v,'shapetype'))) return;
    const unique = (uri:string,tag:string,key:string) => (findOoxmlElements(context.root,uri,tag))
        .filter((n:Element)=>getOoxmlAttribute(n,'',key)===name).length===1;
    if (!unique(wp,'docPr','name') || !unique(v,'shape','id')) return;
    const [definition,otherType] = children(pict,v,'shapetype');
    if (otherType || definition && (!getOoxmlAttribute(definition,'','id') ||
        getOoxmlAttribute(legacy,'','type')!=='#'+getOoxmlAttribute(definition,'','id') ||
        children(definition).some(n=>children(n).length ||
            !matches(n,v,'stroke') && !matches(n,v,'path')))) return;
    const [box,linked] = children(legacy,v,'textbox');
    if (!box || linked || box.attributes.some(a=>a.name.namespaceUri!==xmlns && !(layout && matches(a,'','style')))
        || /mso-next-textbox/iu.test(getOoxmlAttribute(legacy,undefined,'style')??'')
        || legacy.attributes.some(({name:n})=>n.namespaceUri!==xmlns && !(
            n.namespaceUri===o && ['spid','spt','gfxdata'].includes(n.localName) ||
            !n.namespaceUri && ['id','type','style','coordsize','fillcolor','filled','stroked',
                'strokecolor','strokeweight'].includes(n.localName)))) return;
    for (const child of children(legacy)) {
        if (child===box) continue;
        if (children(child).length) return;
        if (matches(child,o,'lock')) {
            if (child.attributes.some(a=>a.name.namespaceUri!==xmlns && !matches(a,v,'ext') &&
                !['0','false','f','off'].includes(a.value))) return;
        } else if (matches(child,v,'imagedata')) {
            if (child.attributes.some(a=>a.name.namespaceUri!==xmlns && !(matches(a,o,'title') && a.value===''))) return;
        } else if (!matches(child,v,'fill') && !matches(child,v,'stroke') &&
            !matches(child,w10,'wrap') && !matches(child,w10,'anchorlock')) return;
    }

    const content = only(txbx,w,'txbxContent'), peer = only(box,w,'txbxContent');
    if (!content || !peer || !isDeepStrictEqual(content,peer)) return;
    const paragraphs = children(peer,w,'p');
    if (!paragraphs.length || paragraphs.length!==children(peer).length) return;
    const ids = new Map<string,number>();
    for (const p of paragraphs) {
        const version = getOoxmlAttribute(p,w14,'textId');
        if (version!==undefined && !nativeWordIdentifier(version)) return;
        const id = getOoxmlAttribute(p,w14,'paraId')?.toUpperCase();
        if (!id || !nativeWordIdentifier(id) || ids.has(id)) return;
        ids.set(id,0);
    }
    for (const p of findOoxmlElements(context.root,w,'p')) {
        const id = getOoxmlAttribute(p,w14,'paraId')?.toUpperCase();
        if (id && ids.has(id)) ids.set(id, (ids.get(id) ?? 0) + 1);
    }
    for (const count of ids.values()) if (count!==2) return;
    return {box,legacy,definition,content,peer};
}

// Shape labels and the existing layout operation still require one text slot.
export function singleShapeParagraph({content,peer}: NonNullable<ReturnType<typeof pairedShapeStories>>) {
    const {wordprocessingml:w,word2010:w14,xml,xmlns} = OOXML_NAMESPACE;
    const [owner,second] = children(content,w,'p'), [paragraph] = children(peer,w,'p');
    if (!paragraph || !owner || second) return;
    const plain = (node:Element):boolean => node.name.namespaceUri===w && !/Change$/u.test(node.name.localName) &&
        node.attributes.every(a=>([w,w14,xml,xmlns]).some(uri => uri === a.name.namespaceUri)) &&
        children(node).every(plain);
    const [target,other]: Element[] = findOoxmlElements(peer,w,'t');
    if (target && !other && plain(peer) && target.children.length===1 && target.children[0]?.kind==='text') {
        return { target,owner,paragraph,text:target.children[0].value };
    }
    return undefined;
}

export function pairedShapeLabel(context:Context, placement:Element, shape:Element, value:string, navigation:Navigation) {
    const stories = pairedShapeStories(context,placement,shape,false,navigation);
    const pair = stories && singleShapeParagraph(stories);
    if (pair) {
        const {target,owner,paragraph} = pair;
        // Advance one shared stamp before reconciliation can give the two
        // representations different versions and split the next edit.
        if (pair.text!==value) advanceWordTextVersion(owner,paragraph);
        return target;
    }
    return undefined;
}
