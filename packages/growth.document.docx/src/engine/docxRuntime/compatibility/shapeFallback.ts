import { isDeepStrictEqual } from 'node:util';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Element } from '../ast/wordNodes.js';
import { advanceWordTextVersion } from '../editor/native/wordNativeVersions.js';
import { nativeWordIdentifier } from '../wordIdentifiers.js';

export type Context = {root:Element; wordNamespace:string};
type Selection = {selected:number|'fallback'|null; choices:readonly {requires?:readonly {namespace:string}[]}[]};
export type Navigation = {
    findAncestor(root:Element, node:Element, predicate:(parent:Element)=>boolean):Element|undefined;
    activeWordElements(context:Context, onAlternate:(selection:Selection, node:Element)=>void):ReadonlySet<Element>;
};
const children:(parent:Element, ns?:string, tag?:string)=>Element[] = childOoxmlElements;

// A VML fallback is independently authored unless the selected shape and
// its peer carry exactly the same single paragraph, identity and styling.
// Never rebuild the VML subtree or guess which one of several choices to edit.
export function pairedShapeStory(context:Context, placement:Element, shape:Element, layout:boolean,
    {findAncestor, activeWordElements}:Navigation) {
    const {markupCompatibility:mc,wordprocessingml:w,wordprocessingDrawing:wp,vml:v,
        officeVml:o,wordVml:w10,word2010:w14,drawingml:a,wordprocessingShape:shapeNamespace,xmlns,xml} = OOXML_NAMESPACE;
    const matches = (node:Pick<Element,'name'>|undefined,uri:string,name:string) => node?.name.namespaceUri===uri && node.name.localName===name;
    const alternate = findAncestor(context.root,placement,n=>matches(n,mc,'AlternateContent'));
    if (!alternate || context.wordNamespace!==w || placement.name.namespaceUri!==wp) return;
    const [choice,fallback,extra] = children(alternate);
    if (!choice || !fallback || extra || !matches(choice,mc,'Choice') || !matches(fallback,mc,'Fallback')) return;
    const only = (node:Element|undefined,uri:string,name:string) => {
        const elements = node && children(node);
        if (elements?.length===1 && matches(elements[0],uri,name)) return elements[0];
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
    const unique = (uri:string,tag:string,key:string) => findOoxmlElements(context.root,uri,tag)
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
    const paragraph = only(peer,w,'p'), owner = only(content,w,'p');
    if (!paragraph || !owner) return;
    const version = getOoxmlAttribute(paragraph,w14,'textId');
    if (version!==undefined && !nativeWordIdentifier(version)) return;
    const id = getOoxmlAttribute(paragraph,w14,'paraId');
    if (!nativeWordIdentifier(id) || findOoxmlElements(context.root,w,'p')
        .filter((p:Element)=>getOoxmlAttribute(p,w14,'paraId')?.toUpperCase()===id.toUpperCase()).length!==2) return;
    const plain = (node:Element):boolean => node.name.namespaceUri===w && !/Change$/u.test(node.name.localName) &&
        node.attributes.every(a=>[w,w14,xml,xmlns].includes(a.name.namespaceUri)) &&
        children(node).every(plain);
    const [target,other]: Element[] = findOoxmlElements(peer,w,'t');
    if (target && !other && plain(peer) && target.children.length===1 && target.children[0]?.kind==='text') {
        return { box,legacy,definition,target,owner,paragraph,text:target.children[0].value };
    }
}

export function pairedShapeLabel(context:Context, placement:Element, shape:Element, value:string, navigation:Navigation) {
    const pair = pairedShapeStory(context,placement,shape,false,navigation);
    if (pair) {
        const {target,owner,paragraph} = pair;
        // Advance one shared stamp before reconciliation can give the two
        // representations different versions and split the next edit.
        if (pair.text!==value) advanceWordTextVersion(owner,paragraph);
        return target;
    }
}
