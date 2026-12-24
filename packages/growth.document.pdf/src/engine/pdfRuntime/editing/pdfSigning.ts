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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { itemAt } from '@mokrew/contracts/field-values';
import { createHash } from 'node:crypto';
import { ObjectIdentifier, OctetString, Sequence } from 'asn1js';
import { Attribute, ContentInfo, EncapsulatedContentInfo, GeneralName, GeneralNames, IssuerAndSerialNumber,
  IssuerSerial, SignedAndUnsignedAttributes, SignedData, SignerInfo } from 'pkijs';
import type { PdfSigningRequest, PdfSigningTargets } from '@mokrew/contracts/document-engine';
import type { NetworkEnvironment } from '@mokrew/contracts/environment';
import { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { applyPdfDocumentAstMutation, compilePdfDocumentAst, createPdfDocumentAst } from '../document/pdfDocumentAst.js';
import { verifyPdfSignatureCms } from '../document/pdfSignatureCms.js';
import { maxTimestampReply, signatureTimestampOid } from '../document/pdfSignatureTimestamp.js';
import { requestPdfTimestamp } from './pdfTimestampAuthority.js';
import { canAppendPdfDocumentTimestamp } from './pdfDocumentTimestamp.js';
import { pdfSignatureCoverage } from '../document/pdfSignatureCoverage.js';
import { pdfSignatureRefKey } from '../document/pdfSignatureDeclarations.js';
import { type PdfDictValue, isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import { loadPdfSigningMaterial } from './pdfSigningIdentity.js';
import { preparePdfSigningDraft, signatureDictionary } from './pdfSigningDraft.js';
import { pdfSigningPlan, signingPolicyReason, signingTrailerEntries } from './pdfSigningPolicy.js';
import { pdfSigningFilter, pdfSigningSubFilter as cades, requirePdfSigningSeedCertificate, requirePdfSigningSeedRequest } from './pdfSigningSeed.js';
import type { PdfExplicitSigningPolicy } from './pdfSigningSeed.js';
import { checkedStaticSigningRevision, checkedStaticSigningSource, staticQualitySubFilter, staticSigningBuildProperties }
  from './pdfSigningStaticQuality.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type SigningMaterial = Awaited<ReturnType<typeof loadPdfSigningMaterial>>[number];
const dataOid = '1.2.840.113549.1.7.1';
const signedDataOid = '1.2.840.113549.1.7.2';
const signaturePolicyAttribute = '1.2.840.113549.1.9.16.2.15';
const signatureCommitmentAttribute = '1.2.840.113549.1.9.16.2.16';

export async function pdfSigningTargets(source: Uint8Array, signal?: AbortSignal): Promise<PdfSigningTargets> {
  signal?.throwIfAborted();
  const canTimestamp = canAppendPdfDocumentTimestamp(source);
  try {
    const plan = await pdfSigningPlan(source, signal);
    const fields = plan.fields.map(({ id, label, ref, lock, seed }) => ({id,label,
      ...(!lock && !seed && checkedStaticSigningSource(plan.model, ref) && { staticDocumentCheck: true }), ...(seed && {
      seed:{...(seed.reasons && {reasons:seed.reasons}),...(seed.policy !== undefined && {certification:seed.policy}),
        ...(seed.timestamp && {timestampAuthority:seed.timestamp}),
        ...(seed.certificate?.credentialEnrollment && {credentialEnrollment:seed.certificate.credentialEnrollment}),
        ...(seed.signaturePolicy && {signaturePolicy: {
          oid: seed.signaturePolicy.oid,
          confirmation: seed.signaturePolicy.confirmation,
          ...(seed.signaturePolicy.digest.provided && { digest: {
            algorithm: seed.signaturePolicy.digest.algorithm, value: seed.signaturePolicy.digest.value.toString('hex'),
          } }),
          commitments: seed.signaturePolicy.commitments,
          commitmentRequired: !seed.signaturePolicy.unrestrictedCommitments,
        }})},
    })}));
    return {fields,canCertify:plan.canCertify,canTimestamp};
  } catch (error) {
    signal?.throwIfAborted();
    return { fields: [], canCertify: false, canTimestamp, reason: signingPolicyReason(error) };
  }
}

async function detachedCms(material: SigningMaterial, parts: readonly Buffer[], policy: PdfExplicitSigningPolicy | undefined,
  commitment: string | undefined,
  stamp?: (signature: Uint8Array<ArrayBuffer>) => Promise<ContentInfo>): Promise<Buffer> {
  const leaf = material.leaf.native;
  const issuerSerial = new IssuerSerial({
    issuer: new GeneralNames({ names: [new GeneralName({ type: 4, value: leaf.issuer })] }),
    serialNumber: leaf.serialNumber,
  });
  const binding = new Sequence({ value: [new Sequence({ value: [new Sequence({ value: [
    new OctetString({ valueHex: Uint8Array.from(createHash('sha256').update(material.leaf.x509.raw).digest()) }),
    issuerSerial.toSchema(),
  ] })] })] });
  const hash = createHash('sha256');
  for (const part of parts) hash.update(part);
  const attributes = [
    new Attribute({ type: '1.2.840.113549.1.9.3', values: [new ObjectIdentifier({ value: dataOid })] }),
    new Attribute({ type: '1.2.840.113549.1.9.4', values: [new OctetString({ valueHex: Uint8Array.from(hash.digest()) })] }),
    new Attribute({ type: '1.2.840.113549.1.9.16.2.47', values: [binding] }),
  ];
  if (policy) {
    // ETSI EN 319 122-1 §5.2.9.1 represents an unknown policy digest with a zero-hash value.
    const hash = new Sequence({ value: [
      new Sequence({ value: [new ObjectIdentifier({ value: policy.digest.oid })] }),
      new OctetString({ valueHex: Uint8Array.from(policy.digest.value) }),
    ] });
    attributes.push(new Attribute({ type: signaturePolicyAttribute, values: [
      new Sequence({ value: [new ObjectIdentifier({ value: policy.oid }), hash] }),
    ] }));
  }
  if (commitment) attributes.push(new Attribute({ type: signatureCommitmentAttribute, values: [
    new Sequence({ value: [new ObjectIdentifier({ value: commitment })] }),
  ] }));
  // CMS signed attributes are DER SET OF values, ordered by the encoded bytes.
  attributes.sort((a, b) => Buffer.compare(Buffer.from(a.toSchema().toBER(false)), Buffer.from(b.toSchema().toBER(false))));
  const signed = new SignedData({
    version: 1, encapContentInfo: new EncapsulatedContentInfo({ eContentType: dataOid }),
    certificates: material.chain,
    signerInfos: [new SignerInfo({
      version: 1, sid: new IssuerAndSerialNumber({ issuer: leaf.issuer, serialNumber: leaf.serialNumber }),
      signedAttrs: new SignedAndUnsignedAttributes({ type: 0, attributes }),
    })],
  });
  if (!material.privateKey) throw new Error('The selected signing certificate and private key do not match or are unavailable.');
  await signed.sign(material.privateKey, 0, 'SHA-256');
  if (stamp) {
    const signer = itemAt(signed.signerInfos, 0);
    const token = await stamp(new Uint8Array(signer.signature.getValue()));
    signer.unsignedAttrs = new SignedAndUnsignedAttributes({ type: 1, attributes: [
      new Attribute({ type: signatureTimestampOid, values: [token.toSchema()] }),
    ] });
  }
  const signedSchema: unknown = signed.toSchema(true);
  if (!(signedSchema instanceof Sequence)) throw new TypeError('Invalid signed data');
  const envelope: unknown = new ContentInfo({ contentType: signedDataOid, content: signedSchema }).toSchema();
  if (!(envelope instanceof Sequence)) throw new TypeError('Expected a CMS sequence');
  return Buffer.from(envelope.toBER(false));
}

function transform(method: string, details: Record<string, PdfValue>, data?: PdfValue) {
  return pdfDict({
    Type: pdfName('SigRef'), TransformMethod: pdfName(method),
    ...(data ? { Data: data } : {}),
    TransformParams: pdfDict({ Type: pdfName('TransformParams'), V: pdfName('1.2'), ...details }),
  });
}

export async function signPdf(source: Uint8Array, pfx: Uint8Array, password: string, request: PdfSigningRequest,
  signal?: AbortSignal, requestNetwork?: NetworkEnvironment['request']): Promise<Uint8Array> {
  if (request.staticDocumentCheck !== undefined && typeof request.staticDocumentCheck !== 'boolean')
    throw new TypeError('PDF/SigQ 文档检查选项必须为布尔值。');
  const staticQuality = request.staticDocumentCheck === true;
  if (staticQuality && (request.kind !== 'approval' || request.timestampAuthority))
    throw new Error('PDF/SigQ 静态检查仅支持不带时间戳的批准签名。请调整签名设置后重试。');
  if (request.timestampAuthority && !requestNetwork) throw new Error('时间戳服务当前不可用。');
  const plan = await pdfSigningPlan(source, signal);
  const { model, catalogRef, formRef, form, perms } = plan;
  const field = plan.fields.find(candidate => candidate.id === request.fieldId);
  if (!field) throw new Error('The selected PDF signature field is unavailable under the current policy.');
  if (staticQuality && (field.seed || field.lock || !checkedStaticSigningSource(model, field.ref)))
    throw new Error('此文档不符合 mokrew 支持的 PDF/SigQ 1-A 静态子集。可选择 CAdES 格式后重新签署。');
  const certification = request.kind === 'certification';
  const permission = request.permission ?? 2;
  if (certification && (!plan.canCertify || ![1, 2, 3].includes(permission)))
    throw new Error('A certification signature must be the first digital signature and have a valid permission level.');
  if (!certification && request.kind !== 'approval') throw new Error('Choose a PDF approval or certification signature.');
  if (certification && typeof field.lock?.entries.P === 'number' && permission > field.lock.entries.P)
    throw new Error('Choose certification permissions that respect the signature field lock.');
  if (request.reason !== undefined && typeof request.reason !== 'string') throw new Error('The signature reason must be text.');
  requirePdfSigningSeedRequest(field.seed ?? {}, request);
  const [material] = await loadPdfSigningMaterial(pfx, password, request.fingerprint, signal);
  if (!material?.privateKey) throw new Error('The selected signing certificate and private key do not match or are unavailable.');
  if (field.seed) requirePdfSigningSeedCertificate(field.seed,material.identity.fingerprint,material.leaf.native,material.chain);
  signal?.throwIfAborted();

  const subFilter = staticQuality ? staticQualitySubFilter : cades;
  const signatureRef = pdfRef(maxPdfObjectNumber(model) + 1);
  const extraSpace = request.timestampAuthority ? maxTimestampReply : 0;
  const capacity = material.chain.reduce((size, certificate) => size + certificate.toSchema().toBER(false).byteLength, 8192 + extraSpace);
  const references: PdfDictValue[] = [];
  if (certification) references.push(transform('DocMDP', { P: permission }));
  if (field.lock) references.push(transform('FieldMDP', {
    Action: pdfName(field.lock.action), ...(field.lock.action === 'All' ? {} : { Fields: field.lock.names }),
  }, catalogRef));
  const time = 'D:' + new Date().toISOString().slice(0, 19).replace(/\D/gu, '') + 'Z';
  const signature = signatureDictionary({
    Type: pdfName('Sig'), Filter: pdfName(pdfSigningFilter), SubFilter: pdfName(subFilter), M: time,
    Name: material.identity.subject, ...(request.reason ? { Reason: request.reason } : {}),
    ...(references.length ? { Reference: references } : {}),
    ...(staticQuality ? { Prop_Build: staticSigningBuildProperties() } : {}),
  }, capacity);
  const objects = [
    { ref: signatureRef, value: signature },
    { ref: field.ref, value: pdfDict({ ...field.dictionary.entries, V: signatureRef }) },
  ];
  const flags = Number(form.entries.SigFlags ?? 0);
  const declarations = staticQuality ? undefined : plan.signingExtensions;
  const catalog = { ...model.catalog.entries, ...declarations };
  if ((flags | 3) !== flags) {
    const formValue = pdfDict({ ...form.entries, SigFlags: flags | 3 });
    if (formRef) objects.push({ ref: formRef, value: formValue });
    else catalog.AcroForm = formValue;
  }
  if (certification) catalog.Perms = pdfDict({ ...perms?.entries, DocMDP: signatureRef });
  if (certification || declarations || catalog.AcroForm !== model.catalog.entries.AcroForm) {
    objects.push({ ref: catalogRef, value: pdfDict(catalog) });
  }

  const base = createPdfDocumentAst(model, {repairPageTree:false});
  const candidate = applyPdfDocumentAstMutation(base, { objects, trailerEntries: signingTrailerEntries(model) });
  const bytes: Buffer = compilePdfDocumentAst(candidate);
  const signatureKey = pdfSignatureRefKey(signatureRef);
  const draftModel = parsePdfDocumentModel(bytes);
  if (staticQuality && !checkedStaticSigningRevision(draftModel, field.ref, signatureRef))
    throw new Error('The PDF/SigQ signed revision exceeds the checked static PDF profile.');
  const draft = preparePdfSigningDraft(draftModel, signatureKey, capacity);
  const authority = request.timestampAuthority;
  const stamp = authority && requestNetwork
    ? (signature: Uint8Array<ArrayBuffer>) => requestPdfTimestamp(requestNetwork, authority, signature, signal) : undefined;
  draft.write(await detachedCms(material, draft.parts, field.seed?.signaturePolicy, request.signatureCommitment, stamp));
  signal?.throwIfAborted();
  const signed = parsePdfDocumentModel(bytes);
  const nativeSignature = signed.objects.get(signatureKey)?.value;
  const nativeField = signed.resolve(field.ref);
  const permissions = signed.resolve(signed.catalog.entries.Perms);
  const certificationBound = !certification || isPdfDict(permissions) && pdfSignatureRefKey(permissions.entries.DocMDP) === signatureKey;
  const coverage = isPdfDict(nativeSignature) && pdfSignatureCoverage(signed, signatureKey, nativeSignature.entries.ByteRange);
  if (!certificationBound || !coverage || coverage.end !== bytes.length || coverage.laterRevisions !== 0
    || coverage.byteRange.some((value, index) => value !== draft.byteRange[index])
    || !bytes.subarray(0, source.length).equals(Buffer.from(source))
    || staticQuality && !checkedStaticSigningRevision(signed, field.ref, signatureRef)
    || !isPdfDict(nativeField) || pdfSignatureRefKey(nativeField.entries.V) !== signatureKey)
    throw new Error('The native signed PDF revision did not pass structural verification.');
  const verified = await verifyPdfSignatureCms(coverage.contents, draft.parts, subFilter, stamp ? undefined : []);
  signal?.throwIfAborted();
  if (verified.integrity !== 'valid' || verified.certificate?.fingerprint !== material.identity.fingerprint
    || (stamp && verified.timestamp?.status !== 'trusted'))
    throw new Error('The new digital signature did not pass verification.');
  return bytes;
}
