import { inspectPdfSignatures } from '../document/pdfSignatureInspection.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { locatePdfSignatures, pdfSignatureRefKey } from '../document/pdfSignatureDeclarations.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
import { isPdfDict } from '../syntax/pdfValues.js';

const allowed = new Set([
    'pdf.addTextAnnotation','pdf.addReplyAnnotation','pdf.addPopupAnnotation','pdf.addFreeTextAnnotation',
    'pdf.addInkAnnotation','pdf.addShapeAnnotation','pdf.addTextMarkupAnnotation','pdf.addStampAnnotation',
    'pdf.addCaretAnnotation','pdf.moveAnnotation','pdf.updateTextAnnotation','pdf.updatePopupAnnotation',
    'pdf.updateFreeTextAnnotation','pdf.updateInkAnnotation','pdf.updateShapeAnnotation',
    'pdf.updateTextMarkupAnnotation','pdf.updateStampAnnotation','pdf.updateCaretAnnotation',
    'pdf.setAnnotationFlags','pdf.setAnnotationState','pdf.updateAnnotationReviewMetadata','pdf.deleteAnnotation',
]);
type Dict = { entries: Record<string, unknown> };

function entries(model: PdfDocumentModel, key: unknown): Dict['entries'] | undefined {
    const value: unknown = model.resolve(key);
    return isPdfDict(value) ? (value as Dict).entries : undefined;
}

export async function permitsNativeCertifiedAnnotations(model: PdfDocumentModel, trustAnchors?: readonly string[]) {
    if (model.security.encrypted || model.xref.repairs?.length || model.getPageTree().repairs.length) return false;
    const perms = entries(model,model.catalog.entries.Perms);
    if (!perms?.DocMDP || Object.keys(perms).some(key=>key!=='DocMDP' && key!=='Type')) return false;
    const candidates = locatePdfSignatures(model).filter(candidate=>candidate.value || candidate.field?.value != null);
    if (candidates.length!==1) return false;
    const [certification]=candidates;
    if (!certification?.key || !certification.value || !certification.field?.key) return false;
    const references: unknown = model.resolve(certification.value.entries.Reference);
    if (!Array.isArray(references) || references.length!==1) return false;
    const transform = entries(model,references[0]);
    if (!transform || (transform.Type !== undefined && pdfNameValue(model.resolve(transform.Type)) !== 'SigRef')
        || (transform.Data !== undefined && pdfSignatureRefKey(transform.Data) !== pdfSignatureRefKey(model.trailer.entries.Root))) return false;
    const parameters = entries(model, transform.TransformParams);
    if (pdfNameValue(model.resolve(transform.TransformMethod)) !== 'DocMDP' || !parameters
        || (parameters.Type !== undefined && pdfNameValue(model.resolve(parameters.Type)) !== 'TransformParams')
        || model.resolve(parameters.P) !== 3 || pdfNameValue(model.resolve(parameters.V)) !== '1.2') return false;
    const field = model.objects.get(certification.field.key)?.value;
    if (isPdfDict(field) && (field as Dict).entries.Lock!==undefined) return false;
    const inspected = await inspectPdfSignatures(model,{trustAnchors,includeValidationEvidence:false});
    const signed = inspected.entries.filter(row=>row.integrity!=='unsigned');
    if (signed.length!==1) return false;
    const [row]=signed;
    return row!.reference===certification.key && row!.kind==='certification' && row!.permission===3
        && row!.rangeStatus==='covered' && row!.integrity==='valid' && row!.trust==='trusted'
        && row!.attachedToCurrentField===true && !row!.trailingUnsignedBytes
        && (row!.changeScope?.status==='unchanged' || row!.changeScope?.status==='permitted-annotations');
}

export function requireCertifiedAnnotationCommands(commands: readonly {kind: string}[]) {
    if (commands.some(command=>!allowed.has(command.kind))) {
        throw new Error('此 PDF 的认证签名仅允许修改批注。');
    }
}
