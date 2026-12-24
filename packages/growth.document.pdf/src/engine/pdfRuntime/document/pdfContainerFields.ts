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
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { inspectPdfProtectionFields } from './pdfProtectionFields.js';
import { createHash } from 'node:crypto';
import { isPdfDict,isPdfName,isPdfRef,isPdfStream,objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfExtensionDeclarations } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type Source = {objectRef:string; offset:number};
type Finding = Source & {code:string; field:string; reason:string};
type Report = (key:string,reason:string)=>void;
const natural=(v:import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined):v is number=>typeof v==='number'&&Number.isSafeInteger(v)&&v>=0;
const filters=new Set(['ASCIIHexDecode','ASCII85Decode','LZWDecode','FlateDecode','RunLengthDecode','Crypt']);

function filterFields(model:PdfDocumentModel,e:Record<string, import('@mokrew/document/pdf/syntax/pdfValues').PdfValue>,external:boolean,xref:boolean,report:Report) {
    const key=external?'FFilter':'Filter';
    const parms=external?'FDecodeParms':'DecodeParms';
    if (e[key]==null && e[parms]==null) return;
    if (external && e.F==null) report(key,'missing-file');
    if (xref && isPdfRef(e[key])) report(key,'direct');
    if (xref && isPdfRef(e[parms])) report(parms,'direct');
    const raw=model.resolve(e[key]),params=model.resolve(e[parms]);
    const list=Array.isArray(raw)?raw:[raw];
    if (!list.length || list.some(item=>{
        const v=model.resolve(item);
        if (xref && isPdfRef(item) || !isPdfName(v)) return true;
        if (v.value==='BrotliDecode') return !pdfExtensionDeclarations(model).some(ext=>
            ext.prefix==='PDFa' && ext.level===1 && ext.versionMatches && ext.revisionMatches!==false);
        return !filters.has(v.value) || (xref && v.value==='Crypt');
    })) report(key,'filter');
    if (params==null) return;
    if (Array.isArray(raw)) {
        if (!Array.isArray(params) || params.length!==raw.length || params.some(item=>item!==null &&
            ((xref && isPdfRef(item)) || !isPdfDict(model.resolve(item))))) report(parms,'filter-arity');
    } else if (!isPdfDict(params)) report(parms,'type');
}

function extendsProblems(model:PdfDocumentModel,entry:import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined,checked:Set<string>,report:Report) {
    const active=new Set<string>();
    while (entry!=null) {
        if (!isPdfRef(entry)) return report('Extends','indirect');
        const target=objectKey(entry.objectNumber,entry.generationNumber);
        if (checked.has(target)) break;
        if (active.has(target)) return report('Extends','cycle');
        active.add(target);
        const next=model.objects.get(target)?.value;
        if (!isPdfStream(next) || pdfNameValue(model.resolve(next.dict.entries.Type))!=='ObjStm') return report('Extends','object-stream');
        entry=next.dict.entries.Extends;
    }
    for (const id of active) checked.add(id);
}

// Physical structures describe the immutable input revision. An incremental
// save changes its own xref and trailer, leaving older ranges addressable.
export function inspectPdfContainerFields(model:PdfDocumentModel) {
    const findings:Finding[]=[];
    const report=(source:Source):Report=>(field,reason)=>{
        findings.push({...source,field,reason,code:'pdf-container.'+reason});
    };
    const current=model.xref.sections[0];
    if (!current) return findings;
    const version=Number(effectivePdfVersion(model));
    const checked=new Set<string>();
    const addresses=new Set<number>();
    for (const section of model.xref.sections) if (section.kind==='stream') addresses.add(section.startOffset);
    for (const [id,object] of model.objects) {
        if (!isPdfStream(object.value)) continue;
        const e=object.value.dict.entries;
        const xref=pdfNameValue(e.Type)==='XRef';
        if (!xref && pdfNameValue(model.resolve(e.Type))!=='ObjStm') continue;
        const origin=model.objectSources.get(id);
        const offset=origin && 'offset' in origin ? origin.offset : undefined;
        if (offset===undefined || xref && !addresses.has(offset)) continue;
        const fail=report({offset,objectRef:id.replace(' ',':')});
        if (version<1.5) fail('Type','version');
        if (xref && version>=2) {
            for (const k of ['Length','DL']) if (isPdfRef(e[k])) fail(k,'direct');
            for (const k of ['F','FFilter','FDecodeParms']) if (e[k]!=null) fail(k,'version');
        }
        const length=model.resolve(e.Length);
        // /Length counts bytes in the file, before decryption removes padding.
        const data=object.value.source?.dataSpan;
        const stored=data ? data.endOffset-data.startOffset : object.value.data.length;
        if (!natural(length)||length!==stored) fail('Length','byte-count');
        if (e.DL!=null && !natural(model.resolve(e.DL))) fail('DL','value');
        if (e.F!=null) {
            const file=model.resolve(e.F);
            if (!isPdfDict(file) && typeof file!=='string') fail('F','type');
        }
        filterFields(model,e,false,xref,fail);
        filterFields(model,e,true,xref,fail);
        if (!xref) {
            for (const k of ['N','First']) if (!natural(model.resolve(e[k]))) fail(k,'value');
            if (e.Extends!=null) extendsProblems(model,e.Extends,checked,fail);
        } else {
            for (const k of ['DocChecksum','AdditionalStreams']) if (e[k]!=null) fail(k,'classic-only');
        }
    }
    const e=current.trailer.entries;
    const fail=report({objectRef:'trailer',offset:current.startOffset});
    if (!natural(e.Size)||e.Size===0) fail('Size','value');
    else if (!model.xref.revisions[0]?.linearized) {
        for (const entry of model.xref.entries.values()) {
            if (entry.objectNumber>=e.Size) {fail('Size','object-range');break;}
        }
    }
    const root=model.resolve(e.Root);
    if (!isPdfRef(e.Root)) fail('Root','indirect');
    else if ((!isPdfDict(root) || pdfNameValue(model.resolve(root.entries.Type))!=='Catalog') &&
        (!model.security.encrypted || model.security.decryption.status==='authenticated')) fail('Root','catalog');
    if (e.XRefStm!=null && version<1.5) fail('XRefStm','version');
    if (e.XRefStm!=null && !model.xref.sections.some(s=>s.kind==='stream' && s.startOffset===e.XRefStm &&
        s.source.kind==='hybrid-reference' && s.source.tableOffset===current.startOffset)) fail('XRefStm','hybrid-target');
    if (e.Encrypt!=null && version<1.1) fail('Encrypt','version');
    if (e.ID!=null && version<1.1) fail('ID','version');
    for (const key of ['Prev','XRefStm']) {
        if (e[key]!=null && (!natural(e[key]) || e[key]>=model.originalBytes.length)) fail(key,'offset');
    }
    const unlocked=!model.security.encrypted || model.security.decryption.status==='authenticated';
    if (e.Info!=null) {
        if (version<2 && !isPdfRef(e.Info)) fail('Info','indirect');
        if (unlocked && !isPdfDict(model.resolve(e.Info))) fail('Info','type');
    }
    if (unlocked && version>=1.4 && model.catalog.entries.PieceInfo!=null) {
        if (e.Info==null) fail('Info','missing-required');
        else {
            const info=model.resolve(e.Info);
            if (!isPdfDict(info) || info.entries.ModDate==null) fail('Info','missing-modification-date');
        }
    }
    const protection=model.resolve(e.Encrypt);
    if (e.Encrypt!=null) {
        if (!isPdfDict(protection)) fail('Encrypt','type');
        else if (!isPdfName(protection.entries.Filter)) fail('Encrypt','handler');
        if (isPdfDict(protection)) {
            const key=isPdfRef(e.Encrypt)?objectKey(e.Encrypt.objectNumber,e.Encrypt.generationNumber):null;
            const origin=key ? model.objectSources.get(key) : undefined;
            const offset=origin && 'objectSpan' in origin ? origin.objectSpan?.startOffset : undefined;
            const inside=key?report({objectRef:key+' R',offset:offset??current.startOffset}):fail;
            for (const {field,reason} of inspectPdfProtectionFields(model)?.issues??[]) {
                if (field.startsWith('AuthCode')) fail(field,reason);
                else inside('Encrypt/'+field,reason);
            }
        }
    }
    if (e.AuthCode!=null) {
        if (!isPdfDict(e.AuthCode)) fail('AuthCode',isPdfRef(e.AuthCode)?'direct':'type');
        if (version<2 || unlocked && !pdfExtensionDeclarations(model).some(ext=>
            ext.prefix==='ISO_' && ext.level===32004 && ext.versionMatches && ext.revisionMatches===true))
            fail('AuthCode','extension');
        if (!isPdfDict(protection) || typeof protection.entries.V!=='number' || !(protection.entries.V>=5)) fail('AuthCode','encryption-version');
        if (model.security.integrity?.status==='malformed') fail('AuthCode','malformed');
    } else if (isPdfDict(protection) && protection.entries.KDFSalt!=null) fail('AuthCode','missing-required');
    if (e.ID==null) {
        if (version>=2 || e.Encrypt!=null) fail('ID','missing-required');
    } else {
        const ids=model.resolve(e.ID);
        if (e.Encrypt!=null && isPdfRef(e.ID)) fail('ID','direct');
        if (!Array.isArray(ids) || ids.length!==2) fail('ID','identifier-pair');
        else for (const [i,item] of ids.entries()) {
            const bytes=model.resolve(item);
            if (e.Encrypt!=null && isPdfRef(item)) fail('ID/'+i,'direct');
            if (typeof bytes!=='string' || bytes.length<16) fail('ID/'+i,'identifier-bytes');
        }
    }
    if (current.kind==='table' && e.AdditionalStreams!=null) {
        const pairs=e.AdditionalStreams;
        if (!Array.isArray(pairs) || !pairs.length || pairs.length%2!==0 || pairs.some((v,i:number)=>i%2===0 ?
            !isPdfName(v) : !isPdfRef(v) || !isPdfStream(model.resolve(v)))) fail('AdditionalStreams','mime-pairs');
    }
    if (current.kind==='table' && e.DocChecksum!=null) {
        const start=model.originalBytes.indexOf('trailer',current.startOffset,'latin1');
        if (start<0 || !isPdfName(e.DocChecksum) || !/^[a-f\d]{32}$/iu.test(e.DocChecksum.value) ||
            createHash('md5').update(model.originalBytes.subarray(0,start)).digest('hex')!==e.DocChecksum.value.toLowerCase())
            fail('DocChecksum','prefix-checksum');
    }
    return findings;
}
