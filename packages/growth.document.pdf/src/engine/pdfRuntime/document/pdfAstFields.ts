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
import { isList } from '@mokrew/contracts/field-values';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import type { PdfValue, PdfIndirectObjectSource } from '@mokrew/document/pdf/syntax/pdfValues';
import {isDeepStrictEqual} from 'node:util';
import {pdfWrapperFiles,validPdfCollectionMember,validPdfRelatedStreams,validPdfAssociation} from './pdfFileRelationships.js';
import { usesPdfMember, type PdfMemberFamily } from './pdfFieldUse.js';
import { matchesPdfFieldCondition, pdfFieldContainer, type PdfFieldCondition } from './pdfFieldConditions.js';
import { pdfSignatureMember, validPdfSignatureMember } from './pdfSignatureMembers.js';
import { annotationEntryRequired, type AnnotationCondition } from './pdfAnnotationRequirements.js';
import { describePdfDate } from '../syntax/pdfDate.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfExtensionDeclarations, validPdfIsoDeclaration } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { collectPdfNameTree } from './pdfDocumentStructureHelpers.js';
import { collectPdfNumberTree } from './pdfCatalogResources.js';
import { extractPdfMetadata } from './pdfMetadataStructure.js';

type Reference = {kind: 'ref'; objectNumber: number; generationNumber: number};
type FieldType = 'array' | 'dictionary' | 'stream' | 'name' | 'boolean' | 'integer' | 'number' |
    'string' | 'string-ascii' | 'string-text' | 'date' | 'null' | 'matrix' | 'rectangle';
export type PdfFieldAddress = { owner: Reference | 'trailer'; path: readonly (string | number)[] };
type FieldAlternative = {
    type: FieldType;
    indirect?: 'required' | 'forbidden';
    values?: readonly (string | number | boolean)[];
    minimum?: number;
    maximum?: number;
    multipleOf?: number;
    minItems?: number;
    itemCounts?: readonly number[];
    child?: PdfFieldCondition;
    when?: PdfFieldCondition;
    preserveFrom?: number;
    requiresExtension?: {prefix:string; baseVersion:string; levels:readonly number[]};
    minVersion?: number;
};
export type PdfFieldRule = PdfFieldAddress & {
    required: boolean;
    requiredWhen?: PdfFieldCondition;
    /** Parent values may live on a different indirect owner. */
    requiredUnlessPresent?: PdfFieldAddress;
    /** When supplied the key is only meaningful in this containing dictionary. */
    applicableWhen?: PdfFieldCondition;
    memberFamily?: PdfMemberFamily;
    excludes?: readonly string[];
    simpleFontWidths?: boolean;
    positiveDimensions?: boolean;
    bounds?: {atMost:string} | {atLeast:string};
    indirectBefore?: number;
    indirectSince?: number;
    requiredForAnnotation?: AnnotationCondition;
    /** A fixed tuple cannot silently shift the following slot into a missing position. */
    minimumLength?: number;
    /** Parent length restriction only when this optional position exists. */
    memberLengths?: readonly number[];
    /** Related values are read from the same revision as the constrained member. */
    countLike?: PdfFieldAddress;
    forbiddenWhen?: {address:PdfFieldAddress; name:string};
    /** Validate an encoded stream against its declared byte count before publication. */
    streamLength?: boolean;
    signatureMember?: boolean;
    /** Closed set for interoperable CMS/PKCS entries. Private handlers can be inspected losslessly. */
    standardSignatureFilter?: boolean;
    tree?: 'name-tree' | 'number-tree';
    catalogName?: 'EmbeddedFiles' | 'Dests';
    /** Match a Filespec by object identity in the owning asset tree. */
    assetTree?: PdfFieldAddress;
    fileRole?: 'collection'|'relationship'|'embedded';
    requiredInPrintRun?:boolean;
    members?:'names'|'section-arrays'|'extensions';
    alternatives: readonly FieldAlternative[];
    inheritedFrom?: readonly PdfFieldAddress[];
    /** Follow actual /Parent edges for inheritable form and page-tree attributes. */
    inheritParent?: boolean;
    defaultValue?: unknown;
    defaultFrom?: PdfFieldAddress;
    /** Page boxes fall back to an inheritable box before using the next fallback. */
    inheritedDefaults?: readonly string[];
    minVersion?: number;
    /** Optional preservation policy for a legacy field. Existing values may be
     * retained or removed. Updating an unrelated sibling remains possible. */
    preserveFrom?: number;
    extension?: {prefix:string; baseVersion:string; levels:readonly number[]}
        | {any:readonly {prefix:string; levels:readonly number[]}[]; baseVersion:string}
        | {profile:'PDF/A-3' | 'PDF/X' | 'PDF/VT' | 'WTPDF' | 'EA-PDF'; baseVersion:string};
};
type FieldSource = {
    model: PdfDocumentModel;
    objectNodes: ReadonlyMap<string,{value: PdfValue; source?: PdfIndirectObjectSource}>;
};
const owns = (entries: object, key: string | number) => Object.prototype.hasOwnProperty.call(entries,key);
const refKey = (ref: Reference) => ref.objectNumber+' '+ref.generationNumber;

// The address is relative to the nearest indirect object. Keep keys as tokens,
// since a decoded PDF name may itself contain '/', brackets or a numeric string.
function locate(ast: FieldSource, address: PdfFieldAddress, minimumLength?: number) {
    const {owner,path}=address;
    const anchor=owner==='trailer' ? {value:ast.model.trailer,source:undefined} : ast.objectNodes.get(refKey(owner));
    if (!anchor || !path.length) return {error:'missing-owner'} as const;
    let value=anchor.value;
    for (let i=0;i<path.length;i++) {
        const key=path[i];
        if(key===undefined)return {error:'invalid-path'} as const;
        const array=isList(value);
        const entries=isList(value) ? value : isPdfStream(value) ? value.dict.entries : isPdfDict(value) ? value.entries : undefined;
        if (!entries || (array ? !Number.isSafeInteger(key) || Number(key)<0 : typeof key!=='string'))
            return {error:'invalid-path'} as const;
        const found=owns(entries,key);
        const raw: PdfValue | undefined = found ? (isList(entries) ? typeof key==='number' ? entries[key] : undefined : entries[key]) : undefined;
        if (i===path.length-1) {
            if (minimumLength!==undefined) {
                if (!isList(entries) || !Number.isSafeInteger(minimumLength) || minimumLength<0)
                    return {error:'invalid-path'} as const;
                if (entries.length<minimumLength) return {error:'short-array'} as const;
            }
            if (!found || (!array && raw===null)) return {missing:true,source:anchor.source} as const;
            if (isPdfRef(raw) && !ast.objectNodes.has(refKey(raw))) return {error:'unresolved-reference',raw} as const;
            return {source:anchor.source,raw,value:ast.model.resolve(raw)} as const;
        }
        if (!found || raw===undefined || isPdfRef(raw)) return {error:'invalid-path'} as const;
        value=raw;
    }
    return {error:'invalid-path'} as const;
}

function accepts(type: FieldType, value: PdfValue | undefined) {
    switch(type) {
        case 'array': return isList(value);
        case 'dictionary': return isPdfDict(value);
        case 'stream': return isPdfStream(value);
        case 'name': return isPdfName(value);
        case 'integer': return Number.isSafeInteger(value);
        case 'number': return Number.isFinite(value);
        case 'boolean': return typeof value==='boolean';
        case 'string':
        case 'date':
        case 'string-text': return typeof value==='string';
        case 'string-ascii': return typeof value==='string' && !/[^\x00-\x7f]/u.test(value);
        case 'null': return value===null;
        case 'matrix':
        case 'rectangle': return isList(value) && value.length===(type==='matrix' ? 6 : 4) && value.every(Number.isFinite);
        default: return false;
    }
}

function versionAllows(model: PdfDocumentModel, version: number, rule: Pick<PdfFieldRule, 'minVersion' | 'extension'>) {
    const extension=rule.extension;
    if (rule.minVersion!==undefined && version>=rule.minVersion) return true;
    if (!extension) return rule.minVersion===undefined;
    if (!(version>=Number(extension.baseVersion))) return false;
    if ('profile' in extension) {
        // A profile declaration controls interpretation of private keys.
        // It does not constitute a successful profile conformance check.
        const claims=extractPdfMetadata(model).declarations;
        if (extension.profile==='PDF/X')return claims.some(item=>item.family==='PDF/X');
        if (extension.profile==='EA-PDF') return claims.some(item=>item.family==='EA-PDF' && 'part' in item && item.part===1)
            && claims.some(item=>item.family==='PDF/A' && /^PDF\/A-(?:3[au]|4[fe]?)$/iu.test(item.label??''));
        if (extension.profile==='WTPDF') return claims.some(item=>
            item.family==='WTPDF' || item.family==='PDF/UA' && 'part' in item && item.part===2);
        return claims.some(item=>extension.profile==='PDF/A-3'
            ? item.family==='PDF/A' && /^PDF\/A-3[abu]?$/iu.test(item.label ?? '')
            : item.family==='PDF/VT' && /^PDF\/VT-(?:1|2s?|3)$/iu.test(item.label ?? ''));
    }
    const options='any' in extension ? extension.any : [extension];
    return pdfExtensionDeclarations(model).some(entry=>options.some(option=>entry.prefix===option.prefix
        && entry.baseVersion===extension.baseVersion && typeof entry.level==='number' && option.levels.includes(entry.level)
        && entry.versionMatches && entry.revisionMatches!==false));
}

// Readers can inspect a malformed source without repairing the active AST.
// Editing uses the same rules, rejecting a failing draft before publishing it.
export function readPdfAstField(ast: FieldSource, rule: PdfFieldRule) {
    const {owner,path}=rule;
    const version=Number(effectivePdfVersion(ast.model));
    const base={owner,path,version};
    const problem=(code:string,address:PdfFieldAddress=rule)=>({...base,diagnostic:{
        code:'pdf-field.'+code,owner:address.owner,path:address.path,
    }});
    function inherited(owner:Reference|'trailer',path:PdfFieldAddress['path'],initial:ReturnType<typeof locate>) {
        let hit=initial;
        let address:PdfFieldAddress={owner,path};
        if (owner==='trailer' || path.length!==1 || typeof path[0]!=='string') return problem('invalid-path');
        const visited=new Set([refKey(owner)]);
        let current=owner;
        while (hit.missing) {
            const node=ast.objectNodes.get(refKey(current))?.value;
            if (!isPdfDict(node)) return problem('invalid-path',address);
            const parent=node.entries.Parent;
            if (parent==null) break;
            const edge={owner:current,path:['Parent']};
            if (!isPdfRef(parent)) return problem('reference-form',edge);
            const key=refKey(parent);
            if (visited.has(key)) return problem('inheritance-cycle',edge);
            if (!ast.objectNodes.has(key)) return problem('unresolved-reference',edge);
            visited.add(key);
            current=parent;
            address={owner:current,path};
            hit=locate(ast,address);
        }
        return {hit,address};
    }
    let hit=locate(ast,rule,rule.minimumLength);
    let address:PdfFieldAddress=rule;
    if (hit.missing && rule.inheritParent) {
        const found=inherited(owner,path,hit);
        if ('diagnostic' in found) return found;
        if (found.address.owner!==owner) address=found.address;
        hit=found.hit;
    }
    if (hit.missing) for (const ancestor of rule.inheritedFrom ?? []) {
        hit=locate(ast,ancestor,rule.minimumLength);
        address=ancestor;
        if (!hit.missing) break;
    }
    if (hit.error) return problem(hit.error,address);
    const signature=rule.signatureMember && owner!=='trailer' ? ast.objectNodes.get(refKey(owner))?.value : undefined;
    const member=rule.signatureMember && isPdfDict(signature) && path.length===1 && typeof path[0]==='string'
        ? pdfSignatureMember(signature.entries,path[0]) : undefined;
    if (rule.signatureMember && !member) return problem('invalid-path');
    const conditional=rule.fileRole || rule.memberFamily || rule.applicableWhen || rule.requiredWhen || rule.excludes || rule.simpleFontWidths || rule.bounds || rule.memberLengths || rule.alternatives.some(alt=>alt.when);
    const container=conditional ? pdfFieldContainer(owner==='trailer'? ast.model.trailer : ast.objectNodes.get(refKey(owner))?.value,path) : undefined;
    if (conditional && !container) return problem('invalid-path');
    const parent=container && !isList(container) ? container : {};
    let triggered=rule.requiredWhen && matchesPdfFieldCondition(ast.model,parent,version,rule.requiredWhen);
    const payloads=rule.fileRole==='collection'?pdfWrapperFiles(ast.model):[];
    if(rule.fileRole==='collection')triggered=!!triggered || payloads.length>0;
    if(rule.requiredInPrintRun)triggered=!!triggered||versionAllows(ast.model,version,{extension:{profile:'PDF/VT',baseVersion:'1.6'}});
    if(rule.requiredUnlessPresent){
        const alternate=locate(ast,rule.requiredUnlessPresent);
        if(alternate.error)return problem(alternate.error,rule.requiredUnlessPresent);
        triggered=!!triggered || !!alternate.missing;
    }
    if (hit.missing) {
        if (rule.required || member?.required || triggered) return problem('missing-required');
        if (rule.requiredForAnnotation) {
            const annotation=owner==='trailer' ? undefined : ast.objectNodes.get(refKey(owner))?.value;
            if (!isPdfDict(annotation) || path.length!==1 || path[0]!==rule.requiredForAnnotation) return problem('invalid-path');
            if (annotationEntryRequired(ast.model,annotation.entries,rule.requiredForAnnotation,version))
                return problem('missing-required');
        }
        if (rule.defaultFrom) {
            const fallback=locate(ast,rule.defaultFrom);
            if (fallback.error) return problem(fallback.error,rule.defaultFrom);
            if (!fallback.missing) return {...base,origin:'default',address:rule.defaultFrom,
                value:fallback.value,source:fallback.source};
        }
        for (const key of rule.inheritedDefaults ?? []) {
            if (owner==='trailer' || path.length!==1 || !key) return problem('invalid-path');
            const from={owner,path:[key]};
            const found=inherited(owner,from.path,locate(ast,from));
            if ('diagnostic' in found) return found;
            const fallback=found.hit;
            if (fallback.error) return problem(fallback.error,found.address);
            if (fallback.missing) continue;
            if (!rule.alternatives.some(alt=>accepts(alt.type,fallback.value))) return problem('type',found.address);
            return {...base,origin:'default',address:found.address,value:fallback.value,source:fallback.source};
        }
        if (!owns(rule,'defaultValue')) return {...base,origin:'absent',...(triggered!==undefined?{triggered}:{})};
        return {...base,origin:'default',value:rule.defaultValue};
    }
    if (rule.applicableWhen && !matchesPdfFieldCondition(ast.model,parent,version,rule.applicableWhen))
        return problem('not-applicable',address);
    const {raw,value,source}=hit;
    if (!versionAllows(ast.model,version,rule)) return problem('version',address);
    const types=rule.alternatives.filter(branch=>accepts(branch.type,value));
    if (!types.length) return problem('type',address);
    const dated=types.filter(branch=>branch.type!=='date' || describePdfDate(value).state==='valid');
    if (!dated.length) return problem('date',address);
    const active=dated.filter(branch=>(branch.minVersion===undefined || version>=branch.minVersion)
        && (!branch.requiresExtension || versionAllows(ast.model,version,{extension:branch.requiresExtension}))
        && (branch.type!=='string-text' || version>=2 || typeof value==='string' && !value.startsWith('\xef\xbb\xbf')));
    if (!active.length) return problem('version',address);
    const indirect=isPdfRef(raw);
    if (rule.indirectSince!==undefined && version>=rule.indirectSince && !indirect) return problem('reference-form',address);
    if (rule.indirectBefore!==undefined && version<rule.indirectBefore && !indirect) return problem('reference-form',address);
    if (member?.direct && indirect) return problem('reference-form',address);
    const forms=active.filter(branch=>!branch.indirect || indirect===(branch.indirect==='required'));
    if (!forms.length) return problem('reference-form',address);
    const literal=isPdfName(value) ? value.value : value;
    if (rule.standardSignatureFilter) {
        const pades={any:[{prefix:'ESIC',levels:[1,2]},{prefix:'ADBE',levels:[8]}],baseVersion:'1.7'};
        if (literal==='ETSI.CAdES.detached') {
            if (!versionAllows(ast.model,version,{...rule,minVersion:2,extension:pades})) return problem('version',address);
        } else if (literal==='adbe.pkcs7.sha1') {
            if (version<1.4) return problem('version',address);
        } else if (literal!=='adbe.pkcs7.detached' && literal!=='adbe.x509.rsa_sha1') return problem('value',address);
    }
    const matched=forms.find(branch=>(!branch.when||matchesPdfFieldCondition(ast.model,parent,version,branch.when))
        && (branch.values===undefined || (typeof literal==='number' || typeof literal==='string' || typeof literal==='boolean') && branch.values.includes(literal))
        && (branch.minimum===undefined || typeof literal==='number' && literal>=branch.minimum)
        && (branch.maximum===undefined || typeof literal==='number' && literal<=branch.maximum)
        && (branch.multipleOf===undefined || typeof literal==='number' && branch.multipleOf>0 && literal%branch.multipleOf===0)
        && (branch.itemCounts===undefined || isList(value) && branch.itemCounts.includes(value.length))
        && (branch.child===undefined || isPdfDict(value) && matchesPdfFieldCondition(ast.model,value.entries,version,branch.child))
        && (branch.minItems===undefined || isList(literal) && literal.length>=branch.minItems));
    if (!matched || member && (!isPdfDict(signature) || !validPdfSignatureMember(signature.entries,String(path[0]),value))) return problem('value',address);
    if (rule.memberLengths && (!isList(container) || !rule.memberLengths.includes(container.length)))
        return problem('member-length',address);
    if (rule.countLike) {
        const expected=locate(ast,rule.countLike);
        if (expected.error || expected.missing || !isList(expected.value) ||
            !isList(value) || value.length!==expected.value.length) return problem('count',address);
    }
    if (rule.forbiddenWhen) {
        const other=locate(ast,rule.forbiddenWhen.address);
        if (other.error) return problem(other.error,rule.forbiddenWhen.address);
        if (!other.missing && isPdfName(other.value) && other.value.value===rule.forbiddenWhen.name)
            return problem('mutually-exclusive',address);
    }
    if (rule.excludes?.some(key=>Object.hasOwn(parent,key) && ast.model.resolve(parent[key])!=null))
        return problem('mutually-exclusive',address);
    if (rule.positiveDimensions && (!isList(value) || value.length!==2 ||
        !value.every(item=>{ const dimension=ast.model.resolve(item); return typeof dimension==='number' && Number.isFinite(dimension) && dimension>0; }))) return problem('dimensions',address);
    if (rule.bounds) {
        const upper='atMost' in rule.bounds;
        const peer='atMost' in rule.bounds?rule.bounds.atMost:rule.bounds.atLeast;
        const bound=ast.model.resolve(parent[peer]);
        if (bound!=null && (typeof bound!=='number' || typeof value!=='number' || !Number.isFinite(bound) || !Number.isFinite(value) ||
            (upper ? value>bound : value<bound))) return problem('bounds',address);
    }
    if (rule.simpleFontWidths) {
        const first=ast.model.resolve(parent.FirstChar),last=ast.model.resolve(parent.LastChar);
        if (typeof first!=='number' || typeof last!=='number' || !Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first<0 || last>255 ||
            first>last || !isList(value) || value.length!==last-first+1 ||
            !value.every(item=>Number.isFinite(ast.model.resolve(item)))) return problem('width-count',address);
    }
    if(rule.members){
        const forEach=(raw:PdfValue | undefined,check:(v:PdfValue | undefined)=>boolean)=>{
            const data=ast.model.resolve(raw);
            return isList(data)&&data.every(entry=>check(ast.model.resolve(entry)));
        };
        if(rule.members==='names'&&!forEach(value,isPdfName))return problem('value',address);
        if(rule.members==='section-arrays'&&!forEach(value,list=>isList(list)&&list.every(raw=>{
            if(!isPdfRef(raw))return false;
            const d=ast.model.resolve(raw);
            if(!isPdfDict(d)||!isPdfRef(d.entries.Parent))return false;
            const type=ast.model.resolve(d.entries.Type);
            return (type==null||isPdfName(type)&&type.value==='DPart')&&
                (owner==='trailer'||refKey(d.entries.Parent)===refKey(owner));
        })))return problem('value',address);
        if(rule.members==='extensions'){
            const list=isList(value)?value:[value];
            if(!list.length||list.some(v=>!validPdfIsoDeclaration(v,version)))return problem('value',address);
        }
    }
    if(rule.fileRole==='collection'&&!validPdfCollectionMember(ast.model,parent,String(path.at(-1)),value,payloads))return problem('value',address);
    if(rule.fileRole==='embedded'&&!validPdfRelatedStreams(ast.model,value))return problem('value',address);
    if(rule.fileRole==='relationship'&&!validPdfAssociation(ast.model,parent,value))return problem('value',address);
    if(rule.assetTree){
        const asset=locate(ast,rule.assetTree);
        if(asset.error||asset.missing||!isPdfRef(raw))return problem('tree',address);
        const records=collectPdfNameTree(ast.model,asset.raw,true);
        if(records.diagnostics?.length || !records.entries.some(entry=>{
            const target=entry.value;
            return isPdfRef(target) && refKey(target)===refKey(raw);
        }))return problem('tree',address);
    }
    if (rule.catalogName) {
        const names=ast.model.resolve(ast.model.catalog.entries.Names);
        if(!isPdfDict(names))return problem('tree',address);
        const lookup=collectPdfNameTree(ast.model,names.entries[rule.catalogName],true);
        if(lookup.diagnostics?.length || lookup.entries.filter(entry=>entry.name===value).length!==1)
            return problem('tree',address);
    }
    if (rule.tree) {
        const tree=rule.tree==='name-tree'?collectPdfNameTree(ast.model,raw,true):collectPdfNumberTree(ast.model,raw);
        if (tree.diagnostics?.length || !tree.nodes.length) return problem('tree',address);
    }
    if (rule.streamLength) {
        const stream=owner==='trailer'?undefined:ast.objectNodes.get(refKey(owner))?.value;
        if (!isPdfStream(stream) || path.length!==1 || path[0]!=='Length') return problem('invalid-path');
        if (value!==stream.data.byteLength) return problem('stream-length',address);
    }
    const usage=rule.memberFamily ? {active:usesPdfMember(rule.memberFamily,String(path.at(-1)),
        key=>ast.model.resolve(parent[key]))} : {};
    const preserveFrom=matched.preserveFrom??rule.preserveFrom;
    const retention=preserveFrom===undefined?{}:{preservationOnly:version>=preserveFrom};
    return {...base,...usage,...retention,origin:address===rule ? 'local' : 'inherited',address:{owner:address.owner,path:address.path},
        source,raw,value,indirect,type:matched.type,...(member ? {member} : {}),...(triggered!==undefined ? {triggered} : {})};
}

export function validatePdfAstFields(ast: FieldSource,rules: readonly PdfFieldRule[],strict=false,previous?:FieldSource) {
    const diagnostics: { code: string; owner: "trailer" | Reference; path: readonly (string | number)[]; }[]=[];
    for (const rule of rules) {
        const result=readPdfAstField(ast,rule);
        let detail='diagnostic' in result?result.diagnostic:undefined;
        if(previous && 'preservationOnly' in result && result.preservationOnly){
            const old=locate(previous,rule);
            if(old.error||old.missing||!isDeepStrictEqual(old.raw,result.raw)||!isDeepStrictEqual(old.value,result.value))
                detail={code:'pdf-field.preservation-only',owner:rule.owner,path:rule.path};
        }
        if (!detail) continue;
        if (strict) throw Object.assign(new Error('Invalid PDF field '+JSON.stringify(detail)),{code:detail.code,detail});
        diagnostics.push(detail);
    }
    return diagnostics;
}

// Catalog keys are few enough to validate eagerly. Resolve through the live
// object map so replacing an indirect value cannot leave a stale diagnosis.
const catalogTypes: Record<string, FieldType[]> = {
    Type:['name'],Version:['name'],Pages:['dictionary'],Extensions:['dictionary'],
    PageLayout:['name'],PageMode:['name'],Lang:['string-text'],Metadata:['stream'],
    OpenAction:['array','dictionary'],NeedsRendering:['boolean'],
    ...Object.fromEntries(['PageLabels','Names','Dests','ViewerPreferences','Outlines','AA','URI','AcroForm',
        'StructTreeRoot','MarkInfo','SpiderInfo','PieceInfo','OCProperties','Perms','Legal','Collection',
        'DSS','DPartRoot'].map(key=>[key,['dictionary']])),
    ...Object.fromEntries(['Threads','OutputIntents','Requirements','AF'].map(key=>[key,['array']])),
};
/** Selection rules for seed values. Reading an algorithm name does not
 * make it available for signing. */
export function pdfDigestPreference(address:PdfFieldAddress):PdfFieldRule {
    return {...address,required:false,minVersion:1.7,alternatives:[
        {type:'name',values:['SHA256','SHA384','SHA512','RIPEMD160']},
        {type:'name',values:['SHA1'],preserveFrom:2},
        {type:'name',values:['SHA3-256','SHA3-384','SHA3-512','SHAKE256'],
            requiresExtension:{prefix:'ISO_',baseVersion:'2.0',levels:[32001]}},
    ]};
}

const requirementNames=['3DMarkup','AcroFormInteract','Action','AttachmentEditing','Attachment','CollectionEditing',
    'Collection','DPartInteract','DigSigMDP','DigSigValidation','DigSig','Encryption','Geospatial2D','Geospatial3D',
    'Markup','Multimedia','Navigation','OCAutoStates','OCInteract','PRC','RichMedia','SeparationSimulation',
    'Transitions','U3D','glTF'];
export function pdfRequirementElement(address:PdfFieldAddress):PdfFieldRule {
    const named=(equals:string):PdfFieldCondition=>({key:'S',equals});
    return {...address,minVersion:1.7,required:false,alternatives:[
        {type:'dictionary',child:named('EnableJavaScripts')},
        {type:'dictionary',child:{all:[{key:'Type',equals:'ReqHandler'},{any:[named('JS'),named('NoOp')]}]}},
        {type:'dictionary',minVersion:2,child:{any:requirementNames.map(named)}},
        {type:'dictionary',child:named('STEP'),requiresExtension:{prefix:'ISO_',baseVersion:'2.0',levels:[24064]}},
    ]};
}

export function pdfEncryptionRequirementRules({owner,path}: PdfFieldAddress): PdfFieldRule[] {
    const rule=(key:string,alternatives:FieldAlternative[],options:Partial<PdfFieldRule>={}):PdfFieldRule=>({
        owner,path:[...path,key],minVersion:2,required:false,alternatives,...options,
    });
    return [
        rule('S',[{type:'name',values:['Encryption']}],{required:true}),
        rule('Type',[{type:'name',values:['Requirement']}]),
        rule('V',[{type:'dictionary'},{type:'name'}]),
        rule('RH',[{type:'array'},{type:'dictionary',child:{key:'S'}}],{defaultValue:[]}),
        rule('Penalty',[{type:'integer',minimum:0,maximum:100}],{defaultValue:100}),
        rule('Encrypt',[{type:'dictionary',child:{key:'Filter'}}]),
    ];
}

function requirementRules(model: PdfDocumentModel,root:Reference,rules:PdfFieldRule[]) {
    const container=model.catalog.entries.Requirements;
    const list=model.resolve(container);
    if (!isList(list)) return;
    const indirect=isPdfRef(container);
    for (const [index,raw] of list.entries()) {
        const node=model.resolve(raw);
        if (!isPdfDict(node)) continue;
        const address=isPdfRef(raw) ? {owner:raw,path:[]} :
            {owner:indirect?container:root,path:indirect?[index]:['Requirements',index]};
        const subtype=model.resolve(node.entries.S);
        if (isPdfName(subtype) && subtype.value==='Encryption') rules.push(...pdfEncryptionRequirementRules(address));
        else rules.push({owner:address.owner,path:[...address.path,'S'],required:true,alternatives:[{type:'name'}]});
    }
}

const catalogIndirect = new Set(['Pages','Metadata','StructTreeRoot','DPartRoot']);
const legacyIndirect = new Set(['Dests','Outlines','Threads']);
export function catalogFieldDiagnostics(ast: FieldSource) {
    const model=ast.model;
    const owner=model.trailer.entries.Root;
    if (!isPdfRef(owner) || model.security.encrypted && model.security.decryption.status!=='authenticated') return [];
    const legacy=Number(effectivePdfVersion(model))<2;
    const rules:PdfFieldRule[]=[];
    for (const [key,types] of Object.entries(catalogTypes)) {
        const required=key==='Type' || key==='Pages';
        if (!required && !owns(model.catalog.entries,key)) continue;
        const indirect=catalogIndirect.has(key) || legacy && legacyIndirect.has(key) ? 'required'
            : key==='Extensions' ? 'forbidden' : undefined;
        rules.push({owner,path:[key],required,alternatives:types.map(type=>({
            type,...(indirect !== undefined && { indirect }),...(key==='Type' ? {values:['Catalog']} : {}),
        }))});
    }
    if (owns(model.catalog.entries,'Requirements')) requirementRules(model,owner,rules);
    const info=model.trailer.entries.Info;
    if (isPdfRef(info)) {
        const dictionary=model.resolve(info);
        if (isPdfDict(dictionary)) {
            for (const key of ['Title','Author','Subject','Keywords','Creator','Producer','CreationDate','ModDate']) {
                if (!owns(dictionary.entries,key)) continue;
                const type=key==='CreationDate' || key==='ModDate' ? 'date' : 'string-text';
                rules.push({owner:info,path:[key],required:false,alternatives:[{type}]});
            }
        }
    }
    return validatePdfAstFields(ast,rules);
}
