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
import { isBox } from '@mokrew/contracts/pdf-values';
import type { PdfValue, PdfNameValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfExtensionDeclarations } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { isPdfDict,isPdfName,isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';

type Entry = Record<string,PdfValue>;
type FieldTypes = {integer:number; name:PdfNameValue; string:string; boolean:boolean};
type Problem = {field:string; reason:string};
const name=(value:PdfValue | undefined)=>isPdfName(value)?value.value:undefined;
const bytes=(v:PdfValue | undefined)=>typeof v==='string';
const validBits=(n:number)=>Number.isInteger(n) && n>=40 && n<=128 && n%8===0;
const envelopeArray=(v:PdfValue | undefined)=>Array.isArray(v) && v.length>0 && v.every(entry=>bytes(entry) && entry.length>0);

// Report structural constraints separately from authentication. In particular a
// parsed CMS envelope or a declared MAC is not proof of integrity.
export function inspectPdfProtectionFields(model:PdfDocumentModel) {
    const trailer=model.trailer.entries;
    const dictionary=model.resolve(trailer.Encrypt);
    if (!isPdfDict(dictionary)) return;
    const e:Entry=dictionary.entries;
    const version=Number(effectivePdfVersion(model));
    const issues:Problem[]=[];
    const ignored:string[]=[];
    const deprecated:string[]=[];
    const fail=(field:string,reason:string)=>issues.push({field,reason});
    const expected=<K extends keyof FieldTypes>(path:string,v:PdfValue | undefined,kind:K):v is FieldTypes[K]=>{
        if (v==null) fail(path,'missing-required');
        else if (kind==='integer'?!Number.isSafeInteger(v):kind==='name'?!isPdfName(v):typeof v!==kind) fail(path,'type');
        else return true;
        return false;
    };
    const handler=name(e.Filter);
    const pub=handler!=='Standard';
    const v=e.V,r=e.R;
    const protocol=name(e.SubFilter);
    const locked=model.security.decryption.status!=='authenticated';
    const declarations=pdfExtensionDeclarations(model);
    const hasExtension=(prefix:string,level:number)=>declarations.some(x=>x.prefix===prefix
        && x.level===level && x.versionMatches && (locked || prefix==='ADBE' || x.revisionMatches));
    const mac=trailer.AuthCode!=null;
    const crypt=v===4 || v===5 || v===6;
    if (expected('Filter',e.Filter,'name') && pub && !['Adobe.PubSec','Adobe.PPKLite','AdobePPKLite','Entrust.PPKEF'].includes(handler ?? ''))
        fail('Filter','unknown-handler');
    if (expected('V',v,'integer')) {
        if (v<0 || v>6) fail('V','value');
        else if ((v===2 || v===3) && version<1.4 || v===4 && version<1.5 ||
            v===5 && version<2 && !(version===1.7 && (locked || hasExtension('ADBE',3) || hasExtension('ADBE',8))) ||
            v===6 && (version<2 || (!locked || model.catalog.entries.Extensions) && !hasExtension('ISO_',32003))) fail('V','version');
        if (v===0 || (v<5 && version>=2)) deprecated.push('V');
    }
    if (e.SubFilter!=null && expected('SubFilter',e.SubFilter,'name')) {
        if (!pub) fail('SubFilter','unsupported-context');
        else if (!['adbe.pkcs7.s3','adbe.pkcs7.s4','adbe.pkcs7.s5'].includes(protocol ?? '')) fail('SubFilter','value');
        else if ((protocol==='adbe.pkcs7.s4' && version<1.4) || (protocol==='adbe.pkcs7.s5' && version<1.5))
            fail('SubFilter','version');
    }
    if (e.Length!=null && expected('Length',e.Length,'integer')) {
        if (!validBits(e.Length) && !(typeof v==='number' && v>=5 && e.Length===256)) fail('Length','key-bits');
        if (v!==2 && v!==3) ignored.push('Length');
        if (version>=2) deprecated.push('Length');
    }
    if (e.EncryptMetadata!=null) expected('EncryptMetadata',e.EncryptMetadata,'boolean');
    if (!crypt) for (const k of ['CF','StmF','StrF','EFF','EncryptMetadata']) if (e[k]!=null) ignored.push(k);
    if (pub) {
        if (e.P!=null && expected('P',e.P,'integer') && (e.P<0 || e.P>4095)) fail('P','reserved-bits');
        if (version>=2 && e.P!=null) deprecated.push('P');
        if (protocol==='adbe.pkcs7.s3' || protocol==='adbe.pkcs7.s4') {
            if (!envelopeArray(e.Recipients)) fail('Recipients',e.Recipients==null?'missing-required':'envelopes');
        } else if (e.Recipients!=null && !envelopeArray(e.Recipients)) fail('Recipients','envelopes');
    } else {
        if (expected('R',r,'integer') && !(typeof v==='number' && v<2 && r===2 || (v===2 || v===3) && r===3 ||
            v===4 && r===4 || v===5 && (r===5 || r===6) || v===6 && r===7)) fail('R','revision');
        if (typeof r==='number' && r<=5 && version>=2) deprecated.push('R');
        for (const key of ['O','U','OE','UE','Perms']) {
            const modern=typeof r==='number' && r>=5;
            const primary=key==='O' || key==='U';
            if (!primary && !modern && e[key]==null) continue;
            const required=primary?(modern?48:32):key==='Perms'?16:32;
            const field=e[key];
            if (expected(key,field,'string') && field.length!==required) fail(key,'byte-count');
        }
        if (expected('P',e.P,'integer')) {
            const reserved=mac?0xffffe000:0xfffff000;
            if (e.P < -2147483648 || e.P>4294967295 || (e.P&3)!==0 || (e.P&192)!==192 ||
                version>=2 && (e.P&512)===0 || ((e.P&reserved)>>>0)!==reserved) fail('P','reserved-bits');
        }
    }
    const strings=crypt?name(e.StrF)??'Identity':undefined;
    const streams=crypt?name(e.StmF)??'Identity':undefined;
    const embedded=crypt?name(e.EFF)??streams:undefined;
    const map=isPdfDict(e.CF)?e.CF.entries:{};
    if (e.CF!=null && !isPdfDict(e.CF)) fail('CF','type');
    if (crypt) for (const k of ['StmF','StrF','EFF']) {
        if (e[k]==null || !expected(k,e[k],'name')) continue;
        const selected=name(e[k]);
        if (selected===undefined || selected!=='Identity' && !isPdfDict(map[selected])) fail(k,'unknown-filter');
        if (k==='EFF' && version<1.6 && pub) fail(k,'version');
    }
    const filters=new Map<string,{method:string;event:string;lengthBytes?:number;metadata:boolean}>();
    for (const [key,dict] of Object.entries(map)) {
        const path='CF/'+key;
        if (!isPdfDict(dict)) {fail(path,'type');continue;}
        const entry:Entry=dict.entries;
        if (pub && key==='StdCF') fail(path,'handler');
        if (entry.Type!=null && expected(path+'/Type',entry.Type,'name') && name(entry.Type)!=='CryptFilter')
            fail(path+'/Type','value');
        const event=name(entry.AuthEvent)??'DocOpen';
        if (entry.AuthEvent!=null && expected(path+'/AuthEvent',entry.AuthEvent,'name')) {
            if (event!=='DocOpen' && event!=='EFOpen') fail(path+'/AuthEvent','value');
            else if (event==='EFOpen' && (key==='StdCF' || key===strings || key===streams)) fail(path+'/AuthEvent','document-filter');
        }
        const method=name(entry.CFM)??'None';
        if (entry.CFM!=null && expected(path+'/CFM',entry.CFM,'name')) {
            if (!['None','V2','AESV2','AESV3','AESV4'].includes(method)) fail(path+'/CFM','value');
            else if (method==='AESV2' && version<1.6 || method==='AESV3' && v!==5 || method==='AESV4' && v!==6)
                fail(path+'/CFM','version');
        }
        if (key==='Identity') {
            // The predefined identity filter has no key, even if a file supplies a redundant dictionary.
            if (method!=='None') fail(path+'/CFM','identity');
            ignored.push(path);
        } else if (crypt && (key===streams || key===strings || key===embedded) &&
            (v===4 && !['V2','AESV2'].includes(method) || v===5 && method!=='AESV3' || v===6 && method!=='AESV4'))
            fail(path+'/CFM','method');
        const lengthBits=typeof entry.Length==='number'?entry.Length*(pub?1:8):NaN;
        if ((method!=='None' || entry.Length!=null) && expected(path+'/Length',entry.Length,'integer')) {
            const bits=method==='AESV2'?128:method==='AESV3' || method==='AESV4'?256:undefined;
            if (bits?lengthBits!==bits:!validBits(lengthBits)) fail(path+'/Length',pub?'key-bits':'key-bytes');
        }
        if (pub && key!=='Identity') {
            if (entry.EncryptMetadata!=null) expected(path+'/EncryptMetadata',entry.EncryptMetadata,'boolean');
            if (entry.Recipients==null) fail(path+'/Recipients','missing-required');
            else if (!(envelopeArray(entry.Recipients) || (key!==strings && key!==streams && bytes(entry.Recipients) && entry.Recipients.length>0)))
                fail(path+'/Recipients','envelopes');
        }
        filters.set(key,{method,event,metadata:typeof entry.EncryptMetadata==='boolean'?entry.EncryptMetadata:true,
            ...(entry.Length!=null?{lengthBytes:lengthBits/8}:{})});
    }
    for (const envelope of model.security.publicKeyHandler?.recipientEnvelopes??[]) {
        if (envelope.format!=='CMS EnvelopedData' || !envelope.recipientCount)
            fail((envelope.location==='Encrypt'?'':'CF/'+envelope.location+'/')+'Recipients','cms');
    }
    if (mac || e.KDFSalt!=null) {
        if (version<2 || (!locked || model.catalog.entries.Extensions) && !hasExtension('ISO_',32004)) fail('KDFSalt','extension');
        if (isPdfRef(e.KDFSalt)) fail('KDFSalt','direct');
        else if (expected('KDFSalt',e.KDFSalt,'string') && e.KDFSalt.length!==32) fail('KDFSalt','byte-count');
        if (!mac) fail('AuthCode','missing-required');
        else if (isPdfDict(trailer.AuthCode)) {
            const a=trailer.AuthCode.entries;
            const loc=name(a.MACLocation);
            for (const key of ['MACLocation','ByteRange','MAC']) if (isPdfRef(a[key])) fail('AuthCode/'+key,'direct');
            if (expected('AuthCode/MACLocation',a.MACLocation,'name') && loc!=='Standalone' && loc!=='AttachedToSig')
                fail('AuthCode/MACLocation','value');
            if (loc==='Standalone') {
                const range=a.ByteRange;
                if (!Array.isArray(range)) fail('AuthCode/ByteRange',range==null?'missing-required':'type');
                else if (!isBox(range) || !range.every(n=>Number.isSafeInteger(n) && n>=0)
                    || range[0]!==0 || range[1]<=0 || range[2]<=range[1] || range[2]+range[3] !==model.originalBytes.length)
                    fail('AuthCode/ByteRange','coverage');
                if (expected('AuthCode/MAC',a.MAC,'string') && model.security.integrity?.tokenType!=='CMS AuthenticatedData')
                    fail('AuthCode/MAC','cms');
            } else if (loc==='AttachedToSig') {
                if (!isPdfRef(a.SigObjRef)) fail('AuthCode/SigObjRef',a.SigObjRef==null?'missing-required':'indirect');
                else {
                    const signature=model.resolve(a.SigObjRef);
                    if (!isPdfDict(signature) || !['Sig','DocTimeStamp'].includes(name(signature.entries.Type)??''))
                        fail('AuthCode/SigObjRef','signature');
                }
            }
        }
    }
    return {handler,version,v,r,protocol,strings,streams,embedded,filters:Object.fromEntries(filters),metadata:crypt?e.EncryptMetadata??true:true,
        legacyKeyBits:v===2 || v===3?e.Length??40:undefined,ignored,deprecated,issues};
}
