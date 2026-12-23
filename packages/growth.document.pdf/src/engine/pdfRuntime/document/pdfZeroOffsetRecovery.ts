import type { PdfIndirectObjectSource } from '../pdfTypes.js';
import { createHash } from 'node:crypto';
import { skipPdfTrivia } from '@mokrew/document/pdf/syntax/objectParser/pdfStreamBoundaries';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { countPdfSignatures } from '../editing/pdfSignatureEditingPolicy.js';
import { applyPdfDocumentAstMutation, createPdfDocumentAst } from './pdfDocumentAst.js';
import { parsePdfZeroOffsetRecoveryModel } from './pdfDocumentModel.js';

type Tree = ReturnType<typeof createPdfDocumentAst>;
type Span = { startOffset:number; endOffset:number };
type Ref = { kind:'ref'; objectNumber:number; generationNumber:number };
type Missing = { from:Ref; fromKey:string; toKey:string; path:string[] };
type Value = string | number | boolean | null | Value[] | Ref
    | {kind:'dict';entries:Record<string, Value>}
    | {kind:'stream';data:Uint8Array;dict:{entries:Record<string, Value>}}
    | {kind:'name'|'keyword';value:string};

// Full copies renumber references and replace stream Length with a direct
// length. Number objects by first encounter, including shared or cyclic refs,
// and compare the actual streams and all remaining values after strict reopen.
function graphIdentity(tree:Tree) {
    const model = tree.model;
    const numbers = new Map<string, number>();
    const queue:string[] = [];
    const digest = createHash('sha256');
    function dictionary(entries:Record<string,Value>, stream=false):unknown {
        return Object.keys(entries).sort().filter(key=>!stream || key!=='Length')
            .map(key=>[key, encode(entries[key]!)]);
    }
    function encode(value:Value):unknown {
        if (value === null || typeof value !== 'object') return value;
        if (Array.isArray(value)) return ['array',...value.map(encode)];
        switch (value.kind) {
            case 'ref': {
                const key = objectKey(value.objectNumber,value.generationNumber);
                if (!numbers.has(key)) {
                    numbers.set(key,queue.length);
                    queue.push(key);
                }
                return ['ref',numbers.get(key)];
            }
            case 'stream': return ['stream',dictionary(value.dict.entries,true),
                createHash('sha256').update(value.data).digest('hex')];
            case 'dict': return ['dict',dictionary(value.entries)];
            case 'name': case 'keyword': return [value.kind,value.value];
            default: throw new Error('恢复计划遇到无法核对的 PDF 值。');
        }
    }
    const {Root,Info,ID} = model.trailer.entries;
    digest.update(JSON.stringify([model.header.version,encode(Root),encode(Info??null),
        Array.isArray(ID) && ID.length ? encode(ID[0]) : null]));
    for (let i=0; i<queue.length; ++i) {
        const object = model.objects.get(queue[i]);
        if (!object) throw new Error('恢复计划中存在无法解析的间接引用。');
        digest.update('\n').update(JSON.stringify(encode(object.value)));
    }
    return {digest:digest.digest('hex'),keys:queue};
}

export function preparePdfZeroOffsetRecovery(source:Uint8Array) {
    const buffer = Buffer.from(source);
    const model = parsePdfZeroOffsetRecoveryModel(buffer);
    if (!model.header.span || model.header.span.startOffset!==0 || countPdfSignatures(model)
        || model.security.encrypted || model.trailer.entries.Encrypt !== undefined) {
        throw new Error('文件头异常或含有签名、加密保护，无法生成恢复副本。');
    }
    // No scanning for plausible "obj" tokens inside streams. Every region
    // outside a declared object must consist entirely of PDF trivia.
    const spans:Span[] = [];
    for (const {objectSpan} of model.objectSources.values() as Iterable<Extract<PdfIndirectObjectSource, {kind:'in-use'}>>) spans.push(objectSpan);
    let offset = 0;
    for (const span of spans.sort((a,b)=>a.startOffset-b.startOffset)) {
        if (skipPdfTrivia(buffer,offset)!==span.startOffset)
            throw new Error('存在未登记或重叠的对象，无法确认零偏移对象是否丢失。');
        offset = span.endOffset;
    }
    if (skipPdfTrivia(buffer,offset)!==model.xref.sections[0]?.startOffset)
        throw new Error('交叉引用表前还有未确认的数据，已停止恢复。');
    const isolated = new Set<string>();
    for (const [key,entry] of model.xref.entries) {
        if (entry.kind==='in-use' && entry.offset===0) isolated.add(key);
    }
    const original = createPdfDocumentAst(model,{repairPageTree:false});
    if (original.pageTreeRepairs.length || !original.pages.length || !isPdfRef(model.trailer.entries.Root)
        || model.resolve(model.trailer.entries.Root)!==model.catalog)
        throw new Error('目录或页面树不完整，无法安全生成恢复副本。');
    const detached:{object:string;field:string;target:string}[] = [];
    const objects = [];
    for (const edge of model.objectReferences.unresolved as Missing[]) {
        const parent = model.objects.get(edge.fromKey)?.value;
        // Popup.Parent is optional. Do not invent an owner based on position,
        // date or nearby IDs. Required links and unrelated faults stay blocked.
        if (!isolated.has(edge.toKey) || !isPdfDict(parent) || (parent.entries.Subtype as { value?: string })?.value!=='Popup'
            || (parent.entries.Type as { value?: string })?.value!=='Annot' || edge.path.length!==1 || edge.path[0]!=='Parent') {
            throw new Error('不能安全移除对缺失对象 ' + edge.toKey + ' R 的引用，未生成恢复副本。');
        }
        const {Parent,...entries} = parent.entries;
        objects.push({ref:edge.from,value:{kind:'dict',entries}});
        detached.push({object:edge.fromKey,field:'Parent',target:edge.toKey});
    }
    const ast = applyPdfDocumentAstMutation(original,{objects});
    const expected = graphIdentity(ast as Parameters<typeof graphIdentity>[0]);
    const retained = new Set(expected.keys);
    const unreachable = [...model.objects.keys()].filter(key=>!retained.has(key));
    const recovery = {
        mode:'zero-offset',sourceDigest:original.source.digest,copyOnly:true,
        uncertain:[...isolated].map(object=>({object,offset:0,reason:'missing-object'})),
        detached,reachable:expected.keys,unreachable,graphDigest:expected.digest,
        risk:['零偏移条目没有对应的对象，无法还原其内容。',
            ...(detached.length ? ['弹出批注保留，丢失的父批注引用将被移除。'] : []),
            ...(unreachable.length ? ['未被目录或文件信息引用的对象不写入恢复副本。'] : [])],
    };
    function verify(reopened:Tree) {
        if (reopened.model.xref.repairs.length || reopened.model.xref.revisions.length!==1
            || reopened.pageTreeRepairs.length || reopened.model.objectReferences.unresolved.length
            || reopened.model.objects.size!==expected.keys.length || graphIdentity(reopened).digest!==expected.digest)
            throw new Error('严格重开后，恢复副本与已确认的对象、引用或内容流不符。');
    }
    return {ast,recovery,verify};
}
