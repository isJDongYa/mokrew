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
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import * as cryptography from 'node:crypto';
import type { PdfAccessPermission, PdfPasswordProtectionSettings } from '@mokrew/contracts/document-engine';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { countPdfSignatures } from '../editing/pdfSignatureEditingPolicy.js';
import { pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { createPdfDocumentAst } from './pdfDocumentAst.js';
import { materializePdfDocumentAst } from './pdfDocumentCompiler.js';
import { parsePdfDocumentModel } from './pdfDocumentModel.js';
import { writePdfWithFullCrossReference, type PdfHexBytes, type PdfOutputDict, type PdfOutputValue } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import { preparePdfPassword } from './pdfPasswordPreparation.js';
import { buildPdfStandardAes256Entries } from './pdfStandardAes256Security.js';

export const pdfCryptographyOptions = { environmentBonds: { requireById: (id: string) => id === 'mokrew.trait.environment.cryptography' ? cryptography : undefined } };
const bits = { print: 3, content: 4, copy: 5, annotations: 6, form: 9, assembly: 11, printHigh: 12 } as const;
const basePermissionBits = 0xFFFFF0C0 | (1 << 9);
const hex = (data: Buffer): PdfHexBytes => ({ kind: 'hex-bytes', data });

export function pdfPermissionBits(permissions: readonly PdfAccessPermission[]) {
  let value = basePermissionBits;
  for (const permission of permissions) {
    const bit = Object.hasOwn(bits, permission) ? bits[permission] : undefined;
    if (!bit) throw new Error('Unknown PDF permission');
    value |= 1 << (bit - 1);
  }
  if (permissions.includes('printHigh') && !permissions.includes('print')) throw new Error('High quality printing requires printing permission');
  return value;
}

function officeOwnerPassword(owner: string, user: string) {
  const preparedOwner = preparePdfPassword(owner);
  const preparedUser = preparePdfPassword(user);
  try {
    if (!preparedOwner.length || preparedOwner.equals(preparedUser) || preparedOwner.length > 127 || preparedUser.length > 127)
      throw new Error('The owner password must differ from the open password and use no more than 127 UTF-8 bytes.');
  } finally { preparedOwner.fill(0); preparedUser.fill(0) }
}

export type ProtectionSource = Uint8Array | ReturnType<typeof createPdfDocumentAst>;

export function pdfProtectionSource(input: ProtectionSource, currentPassword?: string) {
  const authenticate=(bytes:Uint8Array)=>parsePdfDocumentModel(Buffer.from(bytes),{
    ...pdfCryptographyOptions,...(currentPassword!==undefined?{password:currentPassword}:{}),
  });
  const tree=input instanceof Uint8Array
    ? createPdfDocumentAst(authenticate(input),{repairPageTree:false}) : input;
  if(tree.source.ending?.incompleteAt!==undefined) throw new Error('未完成的 PDF 修订只允许读取。');
  const policy=tree.baseModel.security;
  if (policy.integrity || policy.extensionAlgorithms?.includes('AES-GCM'))
    throw new Error('Changing protection would remove the PDF AES-GCM or document integrity protections.');
  if(countPdfSignatures(tree.baseModel)) throw new Error('Changing encryption would invalidate a digital signature.');
  // Verify the supplied current owner credential against the original security
  // dictionary. Only the selected, immutable AST supplies the output content.
  const credential=!(input instanceof Uint8Array) && tree.baseModel.trailer.entries.Encrypt!==undefined
    ? authenticate(tree.baseModel.originalBytes).security.decryption : tree.baseModel.security.decryption;
  if(tree.baseModel.trailer.entries.Encrypt!==undefined &&
    (credential.status!=='authenticated' || credential.authenticatedAs!=='owner'))
    throw new Error('The PDF owner password is required to change document protection.');
  const source = materializePdfDocumentAst(tree);
  if (source.trailer.entries.Encrypt !== undefined && (!source.security.encrypted || source.security.filter !== 'Standard'
    || source.security.decryption.status !== 'authenticated' || credential.status !== 'authenticated' || credential.authenticatedAs !== 'owner')) throw new Error('The PDF owner password is required to change document protection.');
  if (countPdfSignatures(source)) throw new Error('Changing encryption would invalidate a digital signature.');
  if (!isPdfRef(source.trailer.entries.Root) || source.getPages().length < 1) throw new Error('The PDF does not have a readable document and page tree.');
  return source;
}

function reachableCopyObjects(source: ReturnType<typeof parsePdfDocumentModel>) {
  const { Root, Info, Encrypt } = source.trailer.entries;
  const policyKey = isPdfRef(Encrypt) ? objectKey(Encrypt.objectNumber,Encrypt.generationNumber) : undefined;
  const remaining = [Root,Info];
  const objects = new Map<string,{ ref:PdfRefValue; value:PdfValue }>();
  while (remaining.length) {
    const entry = remaining.pop();
    if (isPdfRef(entry)) {
      const key = objectKey(entry.objectNumber,entry.generationNumber);
      if (objects.has(key)) continue;
      const object = source.objects.get(key);
      if (!object) throw new Error('Unresolved reachable PDF reference ' + key);
      if (key === policyKey || isPdfStream(object.value) && ['XRef','ObjStm'].includes(pdfNameValue(object.value.dict.entries.Type) ?? ''))
        throw new Error('An internal PDF object cannot be carried into the protected copy');
      objects.set(key,{ ref:entry, value:object.value });
      remaining.push(object.value);
    } else if (Array.isArray(entry)) remaining.push(...entry);
    else if (isPdfStream(entry)) remaining.push(entry.dict);
    else if (isPdfDict(entry)) remaining.push(...Object.values(entry.entries));
  }
  return objects;
}

/** Compile a new, independent file from the authenticated AST. Never copy the
 * encrypted file's previous revisions, encryption dictionary or stream bytes. */
export function removePdfPassword(tree: ReturnType<typeof createPdfDocumentAst>, currentPassword: string) {
  const policy=tree.baseModel.security;
  if(!policy.encrypted || policy.filter!=='Standard')throw new Error('当前文件没有可移除的密码保护。');
  if(policy.decryption.status!=='authenticated' || policy.decryption.authenticatedAs!=='owner')
    throw new Error('请使用所有者密码重新打开原 PDF 后移除密码保护。');
  if(!currentPassword)throw new Error('请输入当前所有者密码。');
  const source=pdfProtectionSource(tree,currentPassword);
  const {Root,Info}=source.trailer.entries;
  if (!isPdfRef(Root)) throw new Error('Missing PDF root reference');
  const objects=[...reachableCopyObjects(source).values()];
  for(const {value} of objects){
    if(!isPdfStream(value))continue;
    const {dict}=value;
    const filters=source.resolve(dict.entries.Filter);
    if(dict.entries.F!==undefined || (Array.isArray(filters)?filters:[filters]).some(f=>pdfNameValue(source.resolve(f))==='Crypt'))
      throw new Error('文件包含外部数据或未解析的加密流，无法移除密码保护。');
  }
  let info=Info;
  if(isPdfDict(Info)){
    info=pdfRef(objects.reduce((n,o)=>Math.max(n,o.ref.objectNumber),0)+1);
    objects.push({ref:info,value:Info});
  }
  const id=hex(cryptography.randomBytes(16));
  const bytes=writePdfWithFullCrossReference(objects,{Root,...(isPdfRef(info)?{Info:info}:{}),ID:[id,id]},source.header.version);
  const reopened=parsePdfDocumentModel(bytes,pdfCryptographyOptions);
  if(reopened.security.encrypted || reopened.trailer.entries.Prev!==undefined || reopened.getPages().length!==source.getPages().length)
    throw new Error('无法校验移除密码保护后的副本。');
  return bytes;
}

export function writePdfAes256ProtectedCopy(source: ReturnType<typeof parsePdfDocumentModel>, fileKey: Buffer, encryptMetadata: boolean,
  encryptionDictionary: PdfOutputDict) {
  const { Root, Info } = source.trailer.entries;
  if (!isPdfRef(Root)) throw new Error('Missing PDF root reference');
  const objects=reachableCopyObjects(source);
  const id = cryptography.randomBytes(16);
  const encrypt = (clear: Buffer) => {
    const iv = cryptography.randomBytes(16);
    const cipher = cryptography.createCipheriv('aes-256-cbc',fileKey,iv);
    return Buffer.concat([iv,cipher.update(clear),cipher.final()]);
  };
  const protectDictionary = (dict: ReturnType<typeof pdfDict>): PdfOutputDict => ({
    kind: 'dict',
    entries: Object.fromEntries(Object.entries(dict.entries).map(([key, item]) => [key, protect(item)])),
  });
  const protect = (value: PdfValue): PdfOutputValue => {
    if (typeof value === 'string') return hex(encrypt(Buffer.from(value,'latin1')));
    if (Array.isArray(value)) return value.map(protect);
    if (isPdfStream(value)) {
      const filters = source.resolve(value.dict.entries.Filter);
      if ((Array.isArray(filters) ? filters : [filters]).some(filter => pdfNameValue(source.resolve(filter)) === 'Crypt') || value.dict.entries.F !== undefined)
        throw new Error('This PDF stream has an explicit crypt filter or external source.');
      const dict = protectDictionary(value.dict);
      if (!encryptMetadata && pdfNameValue(value.dict.entries.Type) === 'Metadata') {
        const additional = (Array.isArray(filters) ? filters : [filters]).filter((item): item is PdfValue => Boolean(item));
        const rawParams = source.resolve(value.dict.entries.DecodeParms);
        const params = Array.isArray(rawParams) ? rawParams : additional.length ? [rawParams ?? null] : [];
        dict.entries.Filter = [pdfName('Crypt'), ...additional];
        dict.entries.DecodeParms = [pdfDict({ Type: pdfName('CryptFilterDecodeParms'), Name: pdfName('Identity') }), ...params];
        return {...value,dict,data:value.data};
      }
      return {...value,dict,data:encrypt(value.data)};
    }
    if (isPdfDict(value)) return protectDictionary(value);
    return value;
  };
  const entries = [...objects.values()].map(({ref,value})=>({ref,value:protect(value)}));
  const next = () => pdfRef(entries.reduce((last, entry) => Math.max(last, entry.ref.objectNumber), 0) + 1);
  let info = Info;
  if (isPdfDict(Info)) { info = next(); entries.push({ref:info,value:protect(Info)}); }
  const encryption = next();
  entries.push({ref:encryption,value:encryptionDictionary});
  return writePdfWithFullCrossReference(entries, {Root,...(isPdfRef(info) ? {Info:info} : {}),Encrypt:encryption, ID:[hex(id),hex(id)]});
}

export function protectPdfPassword(input: ProtectionSource, plan: PdfPasswordProtectionSettings) {
  const source = pdfProtectionSource(input, plan.currentPassword);
  officeOwnerPassword(plan.ownerPassword, plan.userPassword);
  const permissions = pdfPermissionBits(plan.permissions);
  const fileKey = cryptography.randomBytes(32);
  try {
    const secrets = buildPdfStandardAes256Entries(fileKey,plan.userPassword,plan.ownerPassword,permissions,plan.encryptMetadata,cryptography);
    const encryption = pdfDict({ Filter:pdfName('Standard'), V:5, R:6, Length:256, EncryptMetadata:plan.encryptMetadata, P:permissions,
      CF:pdfDict({StdCF:pdfDict({CFM:pdfName('AESV3'),Length:32,AuthEvent:pdfName('DocOpen')})}),
      StmF:pdfName('StdCF'), StrF:pdfName('StdCF'), EFF:pdfName('StdCF'),
      ...Object.fromEntries(Object.entries(secrets).map(([name,data])=>[name,hex(data)])) });
    const result = writePdfAes256ProtectedCopy(source, fileKey, plan.encryptMetadata, encryption);
    const checked = parsePdfDocumentModel(result, { ...pdfCryptographyOptions, password:plan.ownerPassword });
    if (checked.security.decryption.status !== 'authenticated' || checked.security.decryption.authenticatedAs !== 'owner' || checked.security.permissions !== permissions
      || checked.getPages().length !== source.getPages().length) throw new Error('The protected PDF failed authentication or page verification');
    return result;
  } finally { fileKey.fill(0) }
}
