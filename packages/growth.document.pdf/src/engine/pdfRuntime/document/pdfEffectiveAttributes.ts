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
// ISO 32000 clauses 14.7.5 and 14.8.5. Preserve raw attribute objects
// separately. Class membership is local even when a property is inherited.
type Attr={owner?:string;values:Record<string,unknown>;resolvedValues?:Record<string,unknown>;revision?:number;ref?:string};
type Origin={element:string;source:'A'|'C';className?:string;revision?:number;ref?:string};
export type Effective={owner:string;values:Record<string,unknown>;origins:Record<string,Origin>};
type Element={
    id:string;treeParentId?:string;mismatchedParent?:boolean;type?:string;
    effectiveRole?:{role?:string};attributes?:Attr[];classes?:string[];effectiveAttributes?:Effective[];
};
type ClassEntry={className:string;attributes?:Attr[]};
const inherited=new Set(('WritingMode BorderThickness Color StartIndent EndIndent TextIndent TextAlign BlockAlign InlineAlign '+
    'TBorderStyle TPadding LineHeight TextPosition TextDecorationColor TextDecorationThickness GlyphOrientationVertical '+
    'RubyAlign RubyPosition').split(' '));
const inline=new Set('Span Quote Note Reference BibEntry Code Link Annot Ruby RB RT RP Warichu WT WP Em Strong Sub'.split(' '));
const supported=new Set(['Layout','Table','List','PrintField','FENote','Artifact']);
function inherits(owner:string,key:string,parent:Element,child:Element,version:number) {
    if(owner==='List') return key==='ListNumbering';
    if(owner!=='Layout') return false;
    if(key==='BorderColor') return version<2;
    if(key==='BorderStyle') return version>=2;
    if(key==='TextDecorationType') return version>=2 && inline.has(parent.effectiveRole?.role??parent.type??'')
        && inline.has(child.effectiveRole?.role??child.type??'');
    return inherited.has(key);
}

export function resolvePdfStructureAttributes(elements:Element[],classes:ClassEntry[],version:number) {
    const byName=new Map(classes.map(item=>[item.className,item.attributes]));
    const byId=new Map<string,Element>();
    // Preorder traversal means no recursive resolution of untrusted parent links.
    for(const element of elements) {
        const parent=!element.mismatchedParent && element.treeParentId ? byId.get(element.treeParentId) : undefined;
        byId.set(element.id,element);
        const current=new Map<string,Effective>();
        const put=(owner:string,key:string,value:unknown,origin:Origin)=>{
            if (value==null || ['__proto__','prototype','constructor'].includes(key)) return;
            let item=current.get(owner);
            if (!item) {
                item={owner,values:{},origins:{}};
                current.set(owner,item);
            }
            item.values[key]=value;
            item.origins[key]=origin;
        };
        if (parent) for (const item of parent.effectiveAttributes??[]) {
            for (const [key,value] of Object.entries(item.values)) {
                const origin=item.origins[key];
                if(origin && inherits(item.owner,key,parent,element,version)) put(item.owner,key,value,origin);
            }
        }
        function assign(entries:Attr[]|undefined,className?:string) {
            for(const attr of entries??[]) {
                if(!attr.owner || !supported.has(attr.owner)) continue;
                const origin:Origin={element:element.id,source:className===undefined?'A':'C',
                    ...(className===undefined?{}:{className}),...(attr.ref?{ref:attr.ref}:{}),
                    ...(attr.revision===undefined?{}:{revision:attr.revision})};
                for (const [key,value] of Object.entries(attr.resolvedValues??attr.values)) put(attr.owner,key,value,origin);
            }
        }
        for (const name of element.classes??[]) assign(byName.get(name),name);
        assign(element.attributes);
        if(current.size) element.effectiveAttributes=[...current.values()];
    }
}

const defaults:Record<string,Record<string,unknown>>={
    Layout:{WritingMode:'LrTb',BorderThickness:0,BorderStyle:'None',StartIndent:0,EndIndent:0,TextIndent:0,TextAlign:'Start',
        BlockAlign:'Before',InlineAlign:'Start',LineHeight:'Normal',BaselineShift:0,TextDecorationType:'None',TextPosition:'Normal',
        TPadding:0,TBorderStyle:'None',GlyphOrientationVertical:'Auto',RubyAlign:'Distribute',RubyPosition:'Before'},
    Table:{RowSpan:1,ColSpan:1},List:{ListNumbering:'None'},PrintField:{Checked:'off'},
};
export function pdfStructureAttribute(element:Element,owner:string,key:string,wtpdf=false,
    initialStyle?:{fillColor?:number[];horizontal?:number;vertical?:number}) {
    const attr=element.effectiveAttributes?.find(item=>item.owner===owner);
    if(attr && Object.hasOwn(attr.values,key)) {
        const via=attr.origins[key];
        if(via) return {value:attr.values[key],origin:via.element===element.id ? via.source : 'inherited',via};
    }
    if(owner==='FENote' && key==='NoteType' && wtpdf) return {origin:'default',value:'None'};
    const ownerDefaults=defaults[owner];
    if(ownerDefaults && Object.hasOwn(defaults,owner) && Object.hasOwn(ownerDefaults,key))
        return {origin:'default',value:ownerDefaults[key]};
    if(owner==='Layout') {
        if (['BorderColor','Color','TextDecorationColor'].includes(key)) return {origin:'content',
            property:'initialFillColor',value:initialStyle?.fillColor};
        if (key==='TextDecorationThickness') {
            const vertical=String(attr?.values.WritingMode??'').startsWith('Tb');
            return {origin:'content',property:'initialStrokeThickness',value:vertical?initialStyle?.vertical:initialStyle?.horizontal};
        }
    }
    return {origin:'absent'};
}
