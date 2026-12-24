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
import { certifiedCheckboxes } from '../document/pdfCertifiedFields.js';
import { inspectPdfSignatures } from '../document/pdfSignatureInspection.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { locatePdfSignatures, pdfSignatureRefKey } from '../document/pdfSignatureDeclarations.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';

const allowed = new Set([
    'pdf.addTextAnnotation','pdf.addReplyAnnotation','pdf.addPopupAnnotation','pdf.addFreeTextAnnotation',
    'pdf.addInkAnnotation','pdf.addShapeAnnotation','pdf.addTextMarkupAnnotation','pdf.addStampAnnotation',
    'pdf.addCaretAnnotation','pdf.moveAnnotation','pdf.updateTextAnnotation','pdf.updatePopupAnnotation',
    'pdf.updateFreeTextAnnotation','pdf.updateInkAnnotation','pdf.updateShapeAnnotation',
    'pdf.updateTextMarkupAnnotation','pdf.updateStampAnnotation','pdf.updateCaretAnnotation',
    'pdf.setAnnotationFlags','pdf.setAnnotationState','pdf.updateAnnotationReviewMetadata','pdf.deleteAnnotation',
]);

function entries(model: PdfDocumentModel, key: unknown) {
    const value: unknown = model.resolve(key);
    return isPdfDict(value) ? value.entries : undefined;
}

export async function verifiedPdfEditPolicy(model: PdfDocumentModel, trustAnchors?: readonly string[]) {
    if (model.security.encrypted || model.xref.repairs?.length || model.getPageTree().repairs.length) return false;
    const perms = entries(model,model.catalog.entries.Perms);
    if (!perms?.DocMDP || Object.keys(perms).some(key=>key!=='DocMDP' && key!=='Type')) return false;
    const candidates = locatePdfSignatures(model).filter(candidate=>candidate.value || candidate.field?.value != null);
    if (candidates.length!==1) return false;
    const [certification]=candidates;
    if (!certification?.key || !certification.value || !certification.field?.key) return false;
    const references = model.resolve(certification.value.entries.Reference);
    if (!Array.isArray(references) || references.length!==1) return false;
    const transform = entries(model,references[0]);
    if (!transform || (transform.Type !== undefined && pdfNameValue(model.resolve(transform.Type)) !== 'SigRef')
        || (transform.Data !== undefined && pdfSignatureRefKey(transform.Data) !== pdfSignatureRefKey(model.trailer.entries.Root))) return false;
    const parameters = entries(model, transform.TransformParams);
    const permission = model.resolve(parameters?.P);
    if (pdfNameValue(model.resolve(transform.TransformMethod)) !== 'DocMDP' || !parameters
        || (parameters.Type !== undefined && pdfNameValue(model.resolve(parameters.Type)) !== 'TransformParams')
        || (permission!==2 && permission!==3) || pdfNameValue(model.resolve(parameters.V)) !== '1.2') return false;
    const field = model.objects.get(certification.field.key)?.value;
    if (isPdfDict(field) && field.entries.Lock!==undefined) return false;
    const inspected = await inspectPdfSignatures(model,{...(trustAnchors !== undefined && { trustAnchors }),includeValidationEvidence:false});
    const signed = inspected.entries.filter(row=>row.integrity!=='unsigned');
    if (signed.length!==1) return false;
    const [row]=signed;
    if (!row || !(row.reference===certification.key && row.kind==='certification' && row.permission===permission
        && row.rangeStatus==='covered' && row.integrity==='valid' && row.trust==='trusted'
        && row.attachedToCurrentField===true && !row.trailingUnsignedBytes
        && (row.changeScope?.status==='unchanged' || row.changeScope?.status===(permission===2?'permitted-form-fill':'permitted-annotations')))) return false;
    const fields = permission===2 ? certifiedCheckboxes(model).map(item=>item.name) : [];
    if(permission===2 && !fields.length)return false;
    return Object.freeze({ permission, reference:certification.key, signedRevision:row.revision,
        laterRevisions:row.laterRevisions, byteRange:Object.freeze([...(row.byteRange??[])]),
        strategy:'incremental', preservePrefix:true, fields:Object.freeze(fields) });
}

export function requireCertifiedCommands(policy: {permission:number;fields:readonly string[]},
    commands: readonly {kind: string;fieldName?:string}[]) {
    if (policy.permission===2) {
        if (commands.some(command=>command.kind!=='pdf.setFormFieldValue' || !command.fieldName || !policy.fields.includes(command.fieldName)))
            throw Object.assign(new Error('此 PDF 的认证签名仅支持填写已核验的复选框。禁止修改正文、批注和字段设计。'),
                {code:'PDF_CERTIFICATION_DENIED'});
        return;
    }
    if (commands.some(command=>!allowed.has(command.kind))) {
        throw Object.assign(new Error('此 PDF 的认证签名仅允许修改批注。'),{code:'PDF_CERTIFICATION_DENIED'});
    }
}
