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
import { itemAt } from '@mokrew/contracts/field-values';
import {isDeepStrictEqual} from 'node:util';
import {type PdfValue,type PdfRefValue,isPdfDict,isPdfRef} from '@mokrew/document/pdf/syntax/pdfValues';
import {encodePdfTextStringHex} from '@mokrew/document/pdf/syntax/pdfTextString';

type Dictionary = Record<string,PdfValue>;
type Entry = {name:string; value:PdfValue};
type Writer = {
    resolve(value:PdfValue | undefined):PdfValue | undefined;
    replaceEntries(ref:PdfRefValue,entries:Dictionary):void;
    nextRef():PdfRefValue;
};
type Node = {
    ref:PdfValue | undefined;
    entries:Dictionary;
    children:Node[];
    size:number;
};

// Parsed PDF strings hold bytes in Latin-1. Decode for display only. A
// newly authored non-ASCII key needs its final byte sequence before sorting.
export function pdfNameTreeTextKey(text:string):string {
    return /^[\x20-\x7e]*$/u.test(text) ? text
        : Buffer.from(encodePdfTextStringHex(text),'hex').toString('latin1');
}

function readTree(writer:Writer,ref:PdfValue | undefined,visited:Set<PdfValue>,depth:number):Node {
    const value=writer.resolve(ref);
    if (depth>40 || value!==undefined && visited.has(value)) throw new Error('PDF 名称树含重复节点或嵌套过深，不能安全改写。');
    if (value==null && !depth) return {ref,entries:{},children:[],size:0};
    if (!isPdfDict(value)) throw new Error('PDF 名称树节点不是字典。');
    visited.add(value);
    const {entries}=value;
    const kids=writer.resolve(entries.Kids);
    const names=writer.resolve(entries.Names);
    if ((kids!=null && (!Array.isArray(kids) || names!=null))
        || (names!=null && (!Array.isArray(names) || names.length%2))) {
        throw new Error('PDF 名称树分支与键值对不完整，不能安全改写。');
    }
    const children:Node[]=Array.isArray(kids)
        ? kids.map(child=>readTree(writer,child,visited,depth+1)) : [];
    const size=Array.isArray(names) ? names.length/2 : children.reduce((sum,node)=>sum+node.size,0);
    return {ref,entries,children,size};
}

// Keep the existing partition and any private node entries. Move key/value
// pairs across boundaries together. Clone changed paths so an unrelated
// reference to the original leaf still sees the original bytes.
export function editPdfNameTree(writer:Writer,root:PdfValue|undefined,pairs:readonly Entry[]):Dictionary {
    if (!pairs.length) throw new Error('空 PDF 名称树应移除根引用。');
    const sorted=pairs.map(({name,value})=>{
        if (/[^\x00-\xff]/u.test(name)) throw new Error('PDF 名称树键尚未编码。');
        return {name,value,bytes:Buffer.from(name,'latin1')};
    }).sort((a,b)=>a.bytes.compare(b.bytes));
    for (let i=1;i<sorted.length;i++)
        if (itemAt(sorted, i).name===itemAt(sorted, i-1).name) throw new Error('PDF 名称树存在重复的键。');
    const rootNode=readTree(writer,root,new Set<PdfValue>(),0);
    function distribute(node:Node,start:number,end:number):Dictionary {
        const {Kids:_kids,Names:_names,Limits:_limits,...entries}=node.entries;
        if (node!==rootNode) entries.Limits=[itemAt(sorted, start).name,itemAt(sorted, end-1).name];
        if (!node.children.length) {
            entries.Names=sorted.slice(start,end).flatMap(({name,value})=>[name,value]);
            return entries;
        }
        const kids:PdfRefValue[]=[];
        let offset=start;
        for (const child of node.children) {
            if (offset===end) break;
            const stop=child===node.children.at(-1) ? end : Math.min(end,offset+child.size);
            if (stop===offset) continue;
            const next=distribute(child,offset,stop);
            if (isPdfRef(child.ref) && isDeepStrictEqual(child.entries,next)) kids.push(child.ref);
            else {
                const ref=writer.nextRef();
                writer.replaceEntries(ref,next);
                kids.push(ref);
            }
            offset=stop;
        }
        entries.Kids=kids;
        return entries;
    }
    return distribute(rootNode,0,sorted.length);
}
