import type { PdfEditParameters } from '../pdfTypes.js';
import { withPdfAnnotationTimestamps } from './pdfAnnotationReviewEditing.js';
import { withPdfAttachmentTimestamp } from './pdfAttachmentEditing.js';

export function preparePdfDocumentOperation<T extends PdfEditParameters>(command: T, clock: { now(): Date } | undefined) {
    return withPdfAttachmentTimestamp(withPdfAnnotationTimestamps(command, clock), clock);
}

export function preparePdfDocumentCommand(command: PdfEditParameters, { clock, model, validate, advanceModel }: Record<string, any>) {
    const complete = (command: PdfEditParameters) => preparePdfDocumentOperation(command, clock);
    if (command?.kind !== 'document.batch') {
        const normalized = complete(command);
        validate(model, normalized);
        return normalized;
    }
    if (!Array.isArray(command.commands) || command.commands.length === 0) {
        throw new RangeError('PDF document batch commands must not be empty');
    }
    if (command.commands.length > 1_000) {
        throw new RangeError('PDF document batch cannot contain more than 1,000 commands');
    }
    let stagedModel = model;
    const commands = command.commands.map((nested) => {
        if (nested?.kind === 'document.batch') {
            throw new TypeError('Nested PDF document batches are not supported');
        }
        const normalized = complete(nested);
        validate(stagedModel, normalized);
        stagedModel = advanceModel(stagedModel, normalized);
        return normalized;
    });
    return { kind: 'document.batch', commands };
}

export function freezePdfDocumentCommand(command: PdfEditParameters) {
    if (command.kind === 'document.batch') {
        return Object.freeze({
            kind: command.kind,
            commands: Object.freeze(command.commands.map(freezePdfDocumentCommand)),
        });
    }
    if (command.kind === 'pdf.writeContentsPage' || command.target?.formText || command.watermarkGlyphs) {
        return Object.freeze(structuredClone(command));
    }
    if (command.kind === 'pdf.setStructureTableHeaders') {
        return Object.freeze({ ...command, headerIds:Object.freeze([...command.headerIds]) });
    }
    if (command.kind === 'pdf.setStructureOrder') {
        return Object.freeze({ ...command, order:Object.freeze([...command.order]) });
    }
    if (command.kind === 'pdf.setDocumentPartRanges') {
        return Object.freeze({ ...command, ranges: Object.freeze(command.ranges.map((range: any) => Object.freeze({ ...range }))) });
    }
    if (command.kind === 'pdf.setCatalogMetadata') {
        return Object.freeze({ ...command, ...(command.xmp ? { xmp: Object.freeze({ ...command.xmp }) } : {}) });
    }
    if (command.kind === 'pdf.setMetadata') {
        return Object.freeze({ ...command, values: Object.freeze({ ...command.values }) });
    }
    if (command.kind === 'pdf.setProcessScreenOrigin') {
        return Object.freeze({ ...command, origin: Object.freeze([...command.origin]) });
    }
    if (command.kind === 'pdf.setLegacyProcessCurve') {
        return Object.freeze({ ...command, endpoints: Object.freeze([...command.endpoints]) });
    }
    if (command.kind === 'pdf.setAttachmentCollectionValues' || command.kind === 'pdf.setCollectionFolderValues') {
        return Object.freeze({ ...command, values: Object.freeze(command.values.map((value: any) => Object.freeze({ ...value }))) });
    }
    if (command.kind && ['pdf.writeOcrTextLayer', 'pdf.writeOcrEditableBlocks', 'pdf.editOcrBlock'].includes(command.kind)) {
        const pages = command.pages?.map((page: Record<string, any>) => Object.freeze({ ...page, ...(page.region ? { region: Object.freeze([...page.region]) } : {}),
            runs: Object.freeze(page.runs.map((run: Record<string, any>) => Object.freeze({ ...run, rect: Object.freeze([...run.rect]),
                ...(run.background ? { background: Object.freeze([...run.background]) } : {}),
                ...(run.color ? { color: Object.freeze([...run.color]) } : {}) }))) }));
        const glyphs = command.glyphs && Object.fromEntries(Object.entries(command.glyphs).map(([char, glyph]) =>
            [char, Object.freeze({ width: (glyph as { width: number }).width, path: Object.freeze((glyph as { path: any }).path.map((segment: any) => Object.freeze([...segment]))) })]));
        return Object.freeze({ ...command, ...(pages ? { pages: Object.freeze(pages) } : {}), ...(glyphs ? { glyphs: Object.freeze(glyphs) } : {}) });
    }
    if (command.kind === 'pdf.resetForm') {
        return Object.freeze({
            ...command,
            ...(command.fieldNames ? { fieldNames: Object.freeze([...command.fieldNames]) } : {}),
        });
    }
    return Object.freeze({
        ...command,
        ...(Array.isArray(command.printPageRange) ? { printPageRange:Object.freeze([...command.printPageRange]) } : {}),
        ...(Array.isArray(command.enforce) ? { enforce:Object.freeze([...command.enforce]) } : {}),
        ...(Array.isArray(command.pageTransform) ? { pageTransform:Object.freeze([...command.pageTransform]) } : {}),
        ...(Array.isArray(command.color) ? { color: Object.freeze([...command.color]) } : {}),
        ...(Array.isArray(command.fillColor) ? { fillColor: Object.freeze([...command.fillColor]) } : {}),
        ...(Array.isArray(command.strokeColor) ? { strokeColor: Object.freeze([...command.strokeColor]) } : {}),
        ...(Array.isArray(command.quadPoints) ? { quadPoints: Object.freeze([...command.quadPoints]) } : {}),
        ...(Array.isArray(command.mediaBox) ? { mediaBox: Object.freeze([...command.mediaBox]) } : {}),
        ...(Array.isArray(command.cropBox) ? { cropBox: Object.freeze([...command.cropBox]) } : {}),
        ...(Array.isArray(command.bleedBox) ? { bleedBox: Object.freeze([...command.bleedBox]) } : {}),
        ...(Array.isArray(command.trimBox) ? { trimBox: Object.freeze([...command.trimBox]) } : {}),
        ...(Array.isArray(command.artBox) ? { artBox: Object.freeze([...command.artBox]) } : {}),
        ...(Array.isArray(command.value) ? { value: Object.freeze([...command.value]) } : {}),
        ...(Array.isArray(command.defaultValue) ? { defaultValue: Object.freeze([...command.defaultValue]) } : {}),
        ...(Array.isArray(command.options) ? { options: Object.freeze([...command.options]) } : {}),
        ...(Array.isArray(command.fieldNames) ? { fieldNames: Object.freeze([...command.fieldNames]) } : {}),
        ...(Array.isArray(command.fieldIds) ? { fieldIds: Object.freeze([...command.fieldIds]) } : {}),
        ...(Array.isArray(command.annotationIds) ? { annotationIds: Object.freeze([...command.annotationIds]) } : {}),
        ...(Array.isArray(command.lineEndings) ? { lineEndings: Object.freeze([...command.lineEndings]) } : {}),
        ...(command.calibration ? { calibration: Object.freeze({ ...command.calibration }) } : {}),
        ...(command.kind === 'pdf.replaceTextWithFont' ? { replacement: Object.freeze({ ...command.replacement }) } : {}),
        ...(command.kind === 'pdf.reflowTextBlock' ? { layout: Object.freeze({ ...command.layout,
            ...(Array.isArray(command.layout?.paragraphs)?{paragraphs:Object.freeze(command.layout.paragraphs.map((entry: any)=>
                entry && typeof entry==='object' && !Array.isArray(entry)?Object.freeze({...entry}):entry))}:{}) }) } : {}),
        ...(command.kind === 'pdf.setTextStyle' ? { style: Object.freeze({ ...command.style, ...(Array.isArray(command.style.color)
            ? { color: Object.freeze([...command.style.color]) } : {}) }) } : {}),
        ...(Array.isArray(command.pageNumbers) ? { pageNumbers: Object.freeze([...command.pageNumbers]) } : {}),
        ...(command.target ? { target: Object.freeze({ ...command.target }) } : {}),
    });
}
